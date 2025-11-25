from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Optional

from PyQt5 import QtCore, QtWidgets

from models.template import ExcelColumnMapping, FieldConfig, InvoiceTemplate
from services.excel_writer import ExcelWriter
from services.pdf_parser import InvoiceParser, PdfParseError


TEMPLATE_DIR = Path("templates")
TEMPLATE_PATH = TEMPLATE_DIR / "invoice_template.json"


class MainWindow(QtWidgets.QMainWindow):
    """主界面，负责模版配置与批量识别。"""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("智能发票识别与数据导出工具")
        self.resize(1280, 820)
        TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
        self._template, self._current_template_path = self._load_or_default_template()
        self._sample_pdf: Optional[Path] = None
        self._batch_directory: Optional[Path] = None
        self._batch_template_path: Optional[Path] = self._current_template_path
        self._batch_output_path: Optional[Path] = None

        self._init_ui()
        self._sync_field_table()
        self._populate_mapping_table()
        self._refresh_mapping_field_options()
        self._refresh_template_combo()

    def _init_ui(self) -> None:
        """初始化界面布局。"""

        central_widget = QtWidgets.QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QtWidgets.QVBoxLayout()
        central_widget.setLayout(main_layout)
        title = QtWidgets.QLabel("智能发票识别与数据导出工具")
        title.setStyleSheet("font-size:24px;font-weight:bold;")
        main_layout.addWidget(title)

        self._apply_global_styles()

        self.tab_widget = QtWidgets.QTabWidget()
        main_layout.addWidget(self.tab_widget, stretch=1)

        self.step1_tab = QtWidgets.QWidget()
        self.step2_tab = QtWidgets.QWidget()
        self.step3_tab = QtWidgets.QWidget()
        self.tab_widget.addTab(self.step1_tab, "1. 模版设置与映射")
        self.tab_widget.addTab(self.step2_tab, "2. 批量识别与导出")
        self.tab_widget.addTab(self.step3_tab, "3. 文件重命名")

        self._build_step1_ui()
        self._build_step2_ui()
        self._build_step3_ui()

    # -------- Step 1: Template configuration --------
    def _build_step1_ui(self) -> None:
        layout = QtWidgets.QVBoxLayout()
        layout.setSpacing(16)
        self.step1_tab.setLayout(layout)

        layout.addWidget(self._build_template_card())

        splitter = QtWidgets.QSplitter(QtCore.Qt.Horizontal)
        layout.addWidget(splitter, stretch=1)

        left_panel = QtWidgets.QWidget()
        left_layout = QtWidgets.QVBoxLayout()
        left_layout.setSpacing(12)
        left_panel.setLayout(left_layout)
        splitter.addWidget(left_panel)

        left_layout.addWidget(self._build_field_config_card())

        right_panel = QtWidgets.QWidget()
        right_layout = QtWidgets.QVBoxLayout()
        right_layout.setSpacing(12)
        right_panel.setLayout(right_layout)
        splitter.addWidget(right_panel)

        right_layout.addWidget(self._build_mapping_card())
        right_layout.addWidget(self._build_mapping_preview_card())

        # 原始识别字段和 PDF 原文内容不再显示，仅保留分列预览
        layout.addWidget(self._build_split_columns_card())
        layout.addWidget(self._build_line_items_card())

    def _build_template_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("识别模版发票并设置 Excel 字段映射")
        form = QtWidgets.QGridLayout()
        form.setVerticalSpacing(10)
        card.setLayout(form)

        form.addWidget(QtWidgets.QLabel("模版名称"), 0, 0)
        self.template_name_edit = QtWidgets.QLineEdit(self._template.template_name)
        form.addWidget(self.template_name_edit, 0, 1)
        self.template_name_combo = QtWidgets.QComboBox()
        self.template_name_combo.currentIndexChanged.connect(self._on_template_name_combo_changed)  # type: ignore[arg-type]
        form.addWidget(self.template_name_combo, 0, 2)

        form.addWidget(QtWidgets.QLabel("选择 PDF 模版发票 (.pdf)"), 1, 0)
        self.sample_pdf_line = QtWidgets.QLineEdit(str(self._sample_pdf) if self._sample_pdf else "")
        self.sample_pdf_line.setPlaceholderText("请选择PDF文件")
        self.sample_pdf_line.setReadOnly(True)
        form.addWidget(self.sample_pdf_line, 1, 1)
        select_btn = QtWidgets.QPushButton("选择文件")
        select_btn.clicked.connect(self._on_select_pdf)  # type: ignore[arg-type]
        self._apply_secondary_button(select_btn)
        form.addWidget(select_btn, 1, 2)

        self.step1_status_label = QtWidgets.QLabel("状态：尚未识别")
        self.step1_status_label.setStyleSheet("color:#ff8800;")
        form.addWidget(self.step1_status_label, 2, 0)

        btn_layout = QtWidgets.QHBoxLayout()
        btn_layout.setSpacing(24)
        parse_btn = QtWidgets.QPushButton("开始识别示例 (pdfplumber)")
        parse_btn.clicked.connect(self._on_parse_sample)  # type: ignore[arg-type]
        self._apply_primary_button(parse_btn)
        save_btn = QtWidgets.QPushButton("保存模版与映射配置")
        save_btn.clicked.connect(self._on_save_template)  # type: ignore[arg-type]
        self._apply_primary_button(save_btn)
        btn_layout.addWidget(parse_btn)
        btn_layout.addWidget(save_btn)
        form.addLayout(btn_layout, 2, 1, 1, 2)

        self._refresh_template_name_combo()
        return card

    def _build_field_config_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("PDF 字段识别配置 (pdfplumber)")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)
        self.fields_table = QtWidgets.QTableWidget()
        self.fields_table.setColumnCount(8)
        self.fields_table.setHorizontalHeaderLabels(
            ["字段名称", "定位标签", "正则表达式", "行号", "列起", "列止", "明细字段", "操作"],
        )
        self.fields_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        self.fields_table.setColumnWidth(7, 80)
        self.fields_table.setColumnWidth(3, 70)
        self.fields_table.setColumnWidth(4, 70)
        self.fields_table.setColumnWidth(5, 70)
        layout.addWidget(self.fields_table)

        btn_layout = QtWidgets.QHBoxLayout()
        add_btn = QtWidgets.QPushButton("新增字段")
        add_btn.clicked.connect(self._on_add_field)  # type: ignore[arg-type]
        self._apply_secondary_button(add_btn)
        btn_layout.addWidget(add_btn)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)
        return card

    def _build_raw_result_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("原始识别字段 (JSON)")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)
        self.raw_result_text = QtWidgets.QPlainTextEdit()
        self.raw_result_text.setReadOnly(True)
        self.raw_result_text.setPlaceholderText("识别结果将在此展示...")
        layout.addWidget(self.raw_result_text)
        self.raw_result_table = QtWidgets.QTableWidget()
        self.raw_result_table.setColumnCount(2)
        self.raw_result_table.setHorizontalHeaderLabels(["字段", "值"])
        self.raw_result_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        layout.addWidget(self.raw_result_table)
        return card

    def _build_mapping_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("目标 Excel 字段映射 (pandas)")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)

        self.mapping_table = QtWidgets.QTableWidget()
        self.mapping_table.setColumnCount(4)
        self.mapping_table.setHorizontalHeaderLabels(["Excel 列名", "来源字段", "固定值", "操作"])
        self.mapping_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        self.mapping_table.setColumnWidth(3, 80)
        layout.addWidget(self.mapping_table)

        add_btn = QtWidgets.QPushButton("添加新映射")
        add_btn.clicked.connect(self._on_add_mapping)  # type: ignore[arg-type]
        self._apply_secondary_button(add_btn)
        layout.addWidget(add_btn, alignment=QtCore.Qt.AlignLeft)
        return card

    def _build_mapping_preview_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("映射预览 (Excel 输出)")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)
        self.mapping_preview_table = QtWidgets.QTableWidget()
        self.mapping_preview_table.setColumnCount(2)
        self.mapping_preview_table.setHorizontalHeaderLabels(["Excel 列", "值"])
        self.mapping_preview_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        layout.addWidget(self.mapping_preview_table)
        return card

    def _build_full_text_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("PDF 原文内容")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)
        self.full_text_edit = QtWidgets.QPlainTextEdit()
        self.full_text_edit.setReadOnly(True)
        self.full_text_edit.setPlaceholderText("点击“开始识别示例”后展示带行号的发票原文...")
        layout.addWidget(self.full_text_edit)
        return card

    def _build_split_columns_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("分列预览（按冒号/空格）")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)
        self.split_columns_table = QtWidgets.QTableWidget()
        self.split_columns_table.setColumnCount(1)
        self.split_columns_table.setHorizontalHeaderLabels(["行号"])
        self.split_columns_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        layout.addWidget(self.split_columns_table)
        return card

    def _build_line_items_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("明细循环配置")
        form = QtWidgets.QGridLayout()
        form.setVerticalSpacing(10)
        card.setLayout(form)
        form.addWidget(QtWidgets.QLabel("起始标记（列1）"), 0, 0)
        self.line_items_start_edit = QtWidgets.QLineEdit("")
        form.addWidget(self.line_items_start_edit, 0, 1)
        form.addWidget(QtWidgets.QLabel("终止标记（列1）"), 1, 0)
        self.line_items_end_edit = QtWidgets.QLineEdit("")
        form.addWidget(self.line_items_end_edit, 1, 1)
        return card

    def _build_step3_ui(self) -> None:
        layout = QtWidgets.QVBoxLayout()
        layout.setSpacing(16)
        self.step3_tab.setLayout(layout)
        layout.addWidget(self._build_rename_settings_card())
        layout.addWidget(self._build_rename_preview_card())
        layout.addWidget(self._build_rename_actions_card())

    def _build_rename_settings_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("重命名设置")
        form = QtWidgets.QGridLayout()
        form.setVerticalSpacing(10)
        card.setLayout(form)
        form.addWidget(QtWidgets.QLabel("选择样例 PDF"), 0, 0)
        self.rename_sample_line = QtWidgets.QLineEdit("")
        self.rename_sample_line.setReadOnly(True)
        self.rename_sample_line.setPlaceholderText("请选择PDF文件")
        form.addWidget(self.rename_sample_line, 0, 1)
        btn = QtWidgets.QPushButton("选择文件")
        self._apply_secondary_button(btn)
        btn.clicked.connect(self._on_select_rename_sample_pdf)  # type: ignore[arg-type]
        form.addWidget(btn, 0, 2)
        self.rename_rules_table = QtWidgets.QTableWidget()
        self.rename_rules_table.setColumnCount(6)
        self.rename_rules_table.setHorizontalHeaderLabels(["行号", "列起", "列止", "前缀", "后缀", "操作"])
        self.rename_rules_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        form.addWidget(self.rename_rules_table, 1, 0, 1, 3)
        add_btn = QtWidgets.QPushButton("新增设置")
        self._apply_secondary_button(add_btn)
        add_btn.clicked.connect(self._on_add_rename_rule)  # type: ignore[arg-type]
        form.addWidget(add_btn, 2, 0)
        return card

    def _build_rename_preview_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("分列预览（按冒号/空格）")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)
        self.rename_split_table = QtWidgets.QTableWidget()
        self.rename_split_table.setColumnCount(1)
        self.rename_split_table.setHorizontalHeaderLabels(["行号"])
        self.rename_split_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        layout.addWidget(self.rename_split_table)
        preview_row = QtWidgets.QHBoxLayout()
        self.rename_preview_label = QtWidgets.QLabel("预览重命名：")
        preview_btn = QtWidgets.QPushButton("预览")
        self._apply_secondary_button(preview_btn)
        preview_btn.clicked.connect(self._on_rename_preview_clicked)  # type: ignore[arg-type]
        preview_row.addWidget(self.rename_preview_label)
        preview_row.addStretch()
        preview_row.addWidget(preview_btn)
        layout.addLayout(preview_row)
        return card

    def _build_rename_actions_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("执行重命名")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)
        path_layout = QtWidgets.QGridLayout()
        path_layout.setVerticalSpacing(10)
        self.rename_folder_line = QtWidgets.QLineEdit("")
        self.rename_folder_line.setReadOnly(True)
        path_layout.addWidget(QtWidgets.QLabel("选择文件夹"), 0, 0)
        path_layout.addWidget(self.rename_folder_line, 0, 1)
        choose_btn = QtWidgets.QPushButton("选择文件夹")
        self._apply_secondary_button(choose_btn)
        choose_btn.clicked.connect(self._on_select_rename_folder)  # type: ignore[arg-type]
        path_layout.addWidget(choose_btn, 0, 2)
        layout.addLayout(path_layout)
        self.rename_progress = QtWidgets.QProgressBar()
        self.rename_progress.setValue(0)
        layout.addWidget(self.rename_progress)
        self.rename_status_text = QtWidgets.QPlainTextEdit()
        self.rename_status_text.setReadOnly(True)
        self.rename_status_text.setPlaceholderText("等待配置...")
        layout.addWidget(self.rename_status_text)
        start_btn = QtWidgets.QPushButton("开始重命名")
        self._apply_primary_button(start_btn)
        start_btn.clicked.connect(self._on_start_rename)  # type: ignore[arg-type]
        layout.addWidget(start_btn)
        return card

    def _on_select_rename_sample_pdf(self) -> None:
        file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "选择样例 PDF",
            "",
            "PDF 文件 (*.pdf)",
        )
        if not file_path:
            return
        self.rename_sample_path = Path(file_path)
        self.rename_sample_line.setText(str(self.rename_sample_path))
        try:
            full_text = InvoiceParser.extract_text(self.rename_sample_path)
            self._fill_rename_split_preview(full_text)
            preview = self._build_new_name_from_text(full_text)
            self.rename_preview_label.setText(f"预览重命名：{preview}")
        except PdfParseError as exc:
            QtWidgets.QMessageBox.warning(self, "提示", f"读取 PDF 失败：{exc}")

    def _fill_rename_split_preview(self, raw_text: str) -> None:
        rows = InvoiceParser.split_content_to_columns(raw_text)
        max_cols = max((len(r) for r in rows), default=0)
        headers = ["行号"] + [f"列{idx}" for idx in range(1, max_cols + 1)]
        self.rename_split_table.setColumnCount(1 + max_cols)
        self.rename_split_table.setHorizontalHeaderLabels(headers)
        self.rename_split_table.setRowCount(len(rows))
        for i, cols in enumerate(rows):
            self.rename_split_table.setItem(i, 0, QtWidgets.QTableWidgetItem(str(i + 1)))
            for j in range(max_cols):
                val = cols[j] if j < len(cols) else ""
                self.rename_split_table.setItem(i, 1 + j, QtWidgets.QTableWidgetItem(val))

    def _on_select_rename_folder(self) -> None:
        directory = QtWidgets.QFileDialog.getExistingDirectory(self, "选择文件夹")
        if not directory:
            return
        self.rename_folder = Path(directory)
        self.rename_folder_line.setText(directory)

    def _append_rename_status(self, message: str) -> None:
        self.rename_status_text.appendPlainText(message)
        self.rename_status_text.verticalScrollBar().setValue(
            self.rename_status_text.verticalScrollBar().maximum(),
        )

    def _parse_int_or_none(self, widget: QtWidgets.QLineEdit) -> int | None:
        text = widget.text().strip()
        if not text:
            return None
        try:
            v = int(text)
        except ValueError:
            return None
        if v <= 0:
            return None
        return v

    def _build_new_name_from_text(self, full_text: str) -> str:
        rows = InvoiceParser.split_content_to_columns(full_text)
        rules = self._read_rename_rules()
        parts: list[str] = []
        for line_no, cs, ce, prefix, suffix in rules:
            seg = ""
            if 1 <= line_no <= len(rows):
                cols = rows[line_no - 1]
                if cols:
                    s = max((cs or 1) - 1, 0)
                    e = ce if ce is not None else s + 1
                    e = min(e, len(cols))
                    seg = " ".join(c.strip() for c in cols[s:e]).strip()
            candidate = f"{prefix}{seg}{suffix}".strip()
            if candidate:
                parts.append(candidate)
        name = " ".join(parts).strip()
        name = re.sub(r"[\\/:*?\"<>|]+", "_", name)
        if not name:
            name = "未命名"
        return name

    def _on_start_rename(self) -> None:
        if not hasattr(self, "rename_folder") or not self.rename_folder.exists():
            QtWidgets.QMessageBox.warning(self, "提示", "请先选择有效的文件夹。")
            return
        files = sorted([p for p in self.rename_folder.iterdir() if p.is_file()])
        if not files:
            QtWidgets.QMessageBox.information(self, "提示", "文件夹中未找到文件。")
            return
        self.rename_status_text.clear()
        self.rename_progress.setValue(0)
        total = len(files)
        for idx, path in enumerate(files, start=1):
            try:
                if path.suffix.lower() == ".pdf":
                    full_text = InvoiceParser.extract_text(path)
                    base = self._build_new_name_from_text(full_text)
                    new_name = f"{base}{path.suffix}"
                else:
                    new_name = f"{path.stem}{path.suffix}"
                target = path.with_name(new_name)
                if target.exists():
                    stem = target.stem + "_1"
                    target = target.with_name(stem + target.suffix)
                path.rename(target)
                self._append_rename_status(f"[成功] {path.name} -> {target.name}")
            except Exception as exc:
                self._append_rename_status(f"[失败] {path.name} -> {exc}")
            self.rename_progress.setValue(int(idx / total * 100))
            QtWidgets.QApplication.processEvents()

    # -------- Step 2: Batch processing UI --------
    def _build_step2_ui(self) -> None:
        layout = QtWidgets.QVBoxLayout()
        layout.setSpacing(16)
        self.step2_tab.setLayout(layout)

        layout.addWidget(self._build_template_select_card())
        layout.addWidget(self._build_batch_path_card())
        layout.addWidget(self._build_batch_action_card())
        layout.addStretch()

    def _build_template_select_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("批量处理发票并生成 Excel")
        form = QtWidgets.QGridLayout()
        form.setVerticalSpacing(10)
        card.setLayout(form)

        form.addWidget(QtWidgets.QLabel("选择要应用的模版配置文件 (.json)"), 0, 0)
        self.template_combo = QtWidgets.QComboBox()
        self.template_combo.currentIndexChanged.connect(self._on_template_combo_changed)  # type: ignore[arg-type]
        form.addWidget(self.template_combo, 0, 1)
        refresh_btn = QtWidgets.QPushButton("刷新列表")
        refresh_btn.clicked.connect(self._refresh_template_combo)  # type: ignore[arg-type]
        self._apply_secondary_button(refresh_btn)
        form.addWidget(refresh_btn, 0, 2)

        self.template_path_display = QtWidgets.QLineEdit("")
        self.template_path_display.setReadOnly(True)
        form.addWidget(self.template_path_display, 1, 0, 1, 2)
        browse_btn = QtWidgets.QPushButton("浏览文件")
        browse_btn.clicked.connect(self._on_browse_template_file)  # type: ignore[arg-type]
        self._apply_secondary_button(browse_btn)
        form.addWidget(browse_btn, 1, 2)

        self.template_file_label = QtWidgets.QLabel("当前配置：未选择")
        self.template_file_label.setStyleSheet("color:#475467;font-weight:bold;")
        form.addWidget(self.template_file_label, 2, 0, 1, 2)
        self.delete_template_btn = QtWidgets.QPushButton("删除模板")
        self._apply_text_button(self.delete_template_btn)
        self.delete_template_btn.clicked.connect(self._on_delete_current_template)  # type: ignore[arg-type]
        form.addWidget(self.delete_template_btn, 2, 2)
        return card

    def _build_batch_path_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("选择发票目录与 Excel 输出位置")
        form = QtWidgets.QGridLayout()
        form.setVerticalSpacing(10)
        card.setLayout(form)

        form.addWidget(QtWidgets.QLabel("选择包含发票的文件夹 (.pdf, .jpg 等)"), 0, 0)
        self.batch_folder_line = QtWidgets.QLineEdit("")
        self.batch_folder_line.setReadOnly(True)
        form.addWidget(self.batch_folder_line, 0, 1)
        folder_btn = QtWidgets.QPushButton("选择文件夹")
        folder_btn.clicked.connect(self._on_select_batch_directory)  # type: ignore[arg-type]
        self._apply_secondary_button(folder_btn)
        form.addWidget(folder_btn, 0, 2)

        form.addWidget(QtWidgets.QLabel("选择 Excel 输出路径及文件名"), 1, 0)
        self.output_path_line = QtWidgets.QLineEdit("")
        self.output_path_line.setReadOnly(True)
        form.addWidget(self.output_path_line, 1, 1)
        output_btn = QtWidgets.QPushButton("保存位置")
        output_btn.clicked.connect(self._on_select_output_path)  # type: ignore[arg-type]
        self._apply_secondary_button(output_btn)
        form.addWidget(output_btn, 1, 2)
        return card

    def _build_batch_action_card(self) -> QtWidgets.QGroupBox:
        card = QtWidgets.QGroupBox("状态与进度")
        layout = QtWidgets.QVBoxLayout()
        card.setLayout(layout)

        self.batch_progress = QtWidgets.QProgressBar()
        self.batch_progress.setValue(0)
        layout.addWidget(self.batch_progress)

        self.batch_status_text = QtWidgets.QPlainTextEdit()
        self.batch_status_text.setReadOnly(True)
        self.batch_status_text.setPlaceholderText("等待用户配置...")
        layout.addWidget(self.batch_status_text)

        start_btn = QtWidgets.QPushButton("开始批量识别并导出 Excel")
        self._apply_primary_button(start_btn)
        start_btn.clicked.connect(self._on_start_batch_process)  # type: ignore[arg-type]
        layout.addWidget(start_btn)
        return card

    # -------- Template data helpers --------
    def _load_or_default_template(self) -> tuple[InvoiceTemplate, Optional[Path]]:
        """读取已有模版，否则按默认字段创建。"""

        candidate_path: Optional[Path] = None
        if TEMPLATE_PATH.exists():
            candidate_path = TEMPLATE_PATH
        else:
            existing_files = sorted(TEMPLATE_DIR.glob("*.json"))
            if existing_files:
                candidate_path = existing_files[0]
        if candidate_path:
            try:
                return InvoiceTemplate.load_from_file(candidate_path), candidate_path
            except (FileNotFoundError, ValueError):
                pass
        default_fields = [
            FieldConfig(name="invoice_number", label="发票号码", regex=r"发票号码[:：]\s*(\w+)"),
            FieldConfig(
                name="invoice_date",
                label="开票日期",
                regex=r"开票日期[:：]\s*([\d\-年月日]+)",
            ),
            FieldConfig(name="seller_name", label="销售方", regex=r"销售方[:：]\s*(.+)"),
            FieldConfig(name="buyer_name", label="购货方", regex=r"购货方[:：]\s*(.+)"),
            FieldConfig(
                name="total_amount",
                label="价税合计",
                regex=r"价税合计[:：]\s*([\d\.,]+)",
            ),
        ]
        default_mappings = [
            ExcelColumnMapping(column_name="发票号码", source_field="invoice_number"),
            ExcelColumnMapping(column_name="开票日期", source_field="invoice_date"),
            ExcelColumnMapping(column_name="销售方名称", source_field="seller_name"),
            ExcelColumnMapping(column_name="购货方名称", source_field="buyer_name"),
            ExcelColumnMapping(column_name="价税合计", source_field="total_amount"),
        ]
        return InvoiceTemplate(
            template_name="默认模版",
            fields=default_fields,
            mappings=default_mappings,
        ), None

    def _sync_field_table(self) -> None:
        """将模版字段同步到表格。"""

        self.fields_table.setRowCount(0)
        for field in self._template.fields:
            self._add_field_row(field)

    def _populate_mapping_table(self) -> None:
        """加载映射配置到表格。"""

        self.mapping_table.setRowCount(0)
        if not self._template.mappings:
            self._add_mapping_row()
            return
        for mapping in self._template.mappings:
            self._add_mapping_row(mapping)

    def _refresh_template_combo(self) -> None:
        """刷新批量处理模版下拉框。"""

        paths = sorted(TEMPLATE_DIR.glob("*.json"))
        self.template_combo.blockSignals(True)
        self.template_combo.clear()
        for path in paths:
            self.template_combo.addItem(path.name, path)
        self.template_combo.blockSignals(False)
        if self._batch_template_path:
            self._select_template_in_combo(self._batch_template_path)
        elif paths:
            self._select_template_in_combo(paths[0])

    def _select_template_in_combo(self, target: Path) -> None:
        """在下拉框中选中指定模版。"""

        for index in range(self.template_combo.count()):
            stored_path = self.template_combo.itemData(index)
            if isinstance(stored_path, Path) and stored_path == target:
                self.template_combo.setCurrentIndex(index)
                self._batch_template_path = target
                self._update_selected_template_display(target)
                return
        self._update_selected_template_display(target)

    # -------- UI interactions --------
    def _on_add_field(self) -> None:
        """新增一行字段配置。"""

        self._add_field_row()

    def _add_field_row(self, field: FieldConfig | None = None) -> None:
        """内部工具：新增字段行并注入删除按钮。"""

        row = self.fields_table.rowCount()
        self.fields_table.insertRow(row)
        if field:
            name_value = field.name
        else:
            existing: set[str] = set()
            for r in range(self.fields_table.rowCount()):
                item = self.fields_table.item(r, 0)
                if item:
                    text = item.text().strip()
                    if text:
                        existing.add(text)
            n = 1
            while True:
                candidate = f"field_{n}"
                if candidate not in existing:
                    name_value = candidate
                    break
                n += 1
        self.fields_table.setItem(row, 0, QtWidgets.QTableWidgetItem(name_value))
        self.fields_table.setItem(
            row,
            1,
            QtWidgets.QTableWidgetItem(field.label if field else ""),
        )
        self.fields_table.setItem(
            row,
            2,
            QtWidgets.QTableWidgetItem(field.regex if field and field.regex else ""),
        )
        self.fields_table.setItem(
            row,
            3,
            QtWidgets.QTableWidgetItem(str(field.line_number) if field and field.line_number else ""),
        )
        self.fields_table.setItem(
            row,
            4,
            QtWidgets.QTableWidgetItem(str(field.column_start) if field and field.column_start else ""),
        )
        self.fields_table.setItem(
            row,
            5,
            QtWidgets.QTableWidgetItem(str(field.column_end) if field and field.column_end else ""),
        )
        detail_checkbox = QtWidgets.QCheckBox("是")
        detail_checkbox.setChecked(bool(field.is_detail_field) if field else False)
        self.fields_table.setCellWidget(row, 6, detail_checkbox)
        delete_btn = QtWidgets.QPushButton("删除")
        self._apply_text_button(delete_btn)
        delete_btn.clicked.connect(self._on_delete_field_row)  # type: ignore[arg-type]
        self.fields_table.setCellWidget(row, 7, delete_btn)

    def _on_delete_field_row(self) -> None:
        """删除字段配置行。"""

        sender = self.sender()
        if not isinstance(sender, QtWidgets.QPushButton):
            return
        for row in range(self.fields_table.rowCount()):
            if self.fields_table.cellWidget(row, 7) is sender or self.fields_table.cellWidget(row, 6) is sender:
                self.fields_table.removeRow(row)
                break

    def _on_add_mapping(self) -> None:
        """新增 Excel 映射行。"""

        self._add_mapping_row()

    def _add_mapping_row(self, mapping: ExcelColumnMapping | None = None) -> None:
        """内部方法：插入映射行。"""

        row = self.mapping_table.rowCount()
        self.mapping_table.insertRow(row)

        column_edit = QtWidgets.QLineEdit(mapping.column_name if mapping else "")
        self.mapping_table.setCellWidget(row, 0, column_edit)

        combo = QtWidgets.QComboBox()
        combo.addItem("未绑定", "")
        for field in self._template.fields:
            display = field.label or field.name
            combo.addItem(display, field.name)
        for idx in range(1, 21):
            combo.addItem(f"明细列{idx}", f"__detail_col_{idx}")
        if mapping and mapping.source_field:
            idx = combo.findData(mapping.source_field)
            if idx >= 0:
                combo.setCurrentIndex(idx)
        self.mapping_table.setCellWidget(row, 1, combo)

        constant_edit = QtWidgets.QLineEdit(mapping.constant_value if mapping and mapping.constant_value else "")
        self.mapping_table.setCellWidget(row, 2, constant_edit)

        delete_btn = QtWidgets.QPushButton("删除")
        self._apply_text_button(delete_btn)
        delete_btn.clicked.connect(self._on_delete_mapping_row)  # type: ignore[arg-type]
        self.mapping_table.setCellWidget(row, 3, delete_btn)

    def _on_delete_mapping_row(self) -> None:
        """删除选中的映射行。"""

        sender = self.sender()
        if not isinstance(sender, QtWidgets.QPushButton):
            return
        for row in range(self.mapping_table.rowCount()):
            if self.mapping_table.cellWidget(row, 3) is sender:
                self.mapping_table.removeRow(row)
                break

    def _on_select_pdf(self) -> None:
        """选择模版 PDF 文件。"""

        file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "选择模版 PDF",
            "",
            "PDF 文件 (*.pdf)",
        )
        if not file_path:
            return
        self._sample_pdf = Path(file_path)
        self.sample_pdf_line.setText(str(self._sample_pdf))
        self.step1_status_label.setText("状态：已选择模版，待识别")
        self.step1_status_label.setStyleSheet("color:#ffaa00;")
        try:
            full_text = InvoiceParser.extract_text(self._sample_pdf)
            self._fill_split_columns_preview(full_text)
        except PdfParseError as exc:
            QtWidgets.QMessageBox.warning(self, "提示", f"读取 PDF 失败：{exc}")

    def _on_parse_sample(self) -> None:
        """识别示例 PDF 并展示原始字段与映射结果。"""

        if not self._sample_pdf:
            QtWidgets.QMessageBox.warning(self, "提示", "请选择PDF文件")
            return
        if not self._sample_pdf.exists():
            QtWidgets.QMessageBox.warning(self, "提示", "模版 PDF 文件不存在。")
            return
        try:
            self._update_template_from_ui()
        except ValueError:
            return
        try:
            parser = InvoiceParser(self._template)
            raw_result = parser.parse_pdf(self._sample_pdf)
        except (PdfParseError, FileNotFoundError) as exc:
            QtWidgets.QMessageBox.critical(self, "识别失败", str(exc))
            self.step1_status_label.setText(f"状态：识别失败 - {exc}")
            self.step1_status_label.setStyleSheet("color:#ff4444;")
            return
        mapped = self._template.map_to_excel_row(raw_result)
        self._fill_mapping_preview(mapped)
        full_text = InvoiceParser.extract_text(self._sample_pdf)
        self._fill_split_columns_preview(full_text)
        self.step1_status_label.setText("状态：识别成功，已生成映射预览")
        self.step1_status_label.setStyleSheet("color:#0f9d58;")

    def _fill_raw_result_widgets(self, raw_result: dict[str, str]) -> None:
        """展示识别出的所有原始字段。"""

        self.raw_result_text.setPlainText(
            json.dumps(raw_result, ensure_ascii=False, indent=2),
        )
        self.raw_result_table.setRowCount(len(raw_result))
        for row, (key, value) in enumerate(raw_result.items()):
            self.raw_result_table.setItem(row, 0, QtWidgets.QTableWidgetItem(key))
            self.raw_result_table.setItem(row, 1, QtWidgets.QTableWidgetItem(value))

    def _fill_mapping_preview(self, mapped: dict[str, str]) -> None:
        """将映射结果写入预览表格。"""

        self.mapping_preview_table.setRowCount(len(mapped))
        for row, (column, value) in enumerate(mapped.items()):
            self.mapping_preview_table.setItem(row, 0, QtWidgets.QTableWidgetItem(column))
            self.mapping_preview_table.setItem(row, 1, QtWidgets.QTableWidgetItem(value))

    def _set_full_text(self, raw_text: str) -> None:
        """展示带行号的原文，辅助定位行列。"""

        formatted = self._format_full_text(raw_text)
        self.full_text_edit.setPlainText(formatted)

    def _fill_split_columns_preview(self, raw_text: str) -> None:
        """按冒号或空格分列展示每行内容。"""

        rows = InvoiceParser.split_content_to_columns(raw_text)
        max_cols = max((len(r) for r in rows), default=0)
        col_headers = ["行号"] + [f"列{idx}" for idx in range(1, max_cols + 1)]
        self.split_columns_table.setColumnCount(1 + max_cols)
        self.split_columns_table.setHorizontalHeaderLabels(col_headers)
        self.split_columns_table.setRowCount(len(rows))
        for i, cols in enumerate(rows):
            self.split_columns_table.setItem(i, 0, QtWidgets.QTableWidgetItem(str(i + 1)))
            for j in range(max_cols):
                val = cols[j] if j < len(cols) else ""
                self.split_columns_table.setItem(i, 1 + j, QtWidgets.QTableWidgetItem(val))

    @staticmethod
    def _format_full_text(raw_text: str) -> str:
        """为 PDF 原文添加行号，方便用户参考。"""

        lines = raw_text.splitlines()
        return "\n".join(f"{index + 1:04d} | {line}" for index, line in enumerate(lines))

    def _on_save_template(self) -> None:
        """保存模版与映射配置。"""

        try:
            self._update_template_from_ui()
        except ValueError:
            return
        if not self._template.template_name:
            QtWidgets.QMessageBox.warning(self, "提示", "请填写模版名称。")
            return
        target_path = self._build_template_path(self._template.template_name)
        self._template.save_to_file(target_path)
        self._current_template_path = target_path
        self._batch_template_path = target_path
        self._refresh_template_combo()
        QtWidgets.QMessageBox.information(self, "成功", f"模版已保存到 {target_path}")

    def _on_template_combo_changed(self, index: int) -> None:
        """批量处理模版选择变化。"""

        if index < 0:
            self._update_selected_template_display(None)
            return
        data = self.template_combo.itemData(index)
        if isinstance(data, Path):
            self._batch_template_path = data
            self._update_selected_template_display(data)

    def _refresh_template_name_combo(self) -> None:
        paths = sorted(TEMPLATE_DIR.glob("*.json"))
        self.template_name_combo.blockSignals(True)
        self.template_name_combo.clear()
        self.template_name_combo.addItem("选择历史模版", "")
        for p in paths:
            self.template_name_combo.addItem(p.stem, p)
        self.template_name_combo.blockSignals(False)

    def _on_template_name_combo_changed(self, index: int) -> None:
        data = self.template_name_combo.itemData(index)
        if not isinstance(data, Path):
            return
        try:
            tmpl = InvoiceTemplate.load_from_file(data)
        except (FileNotFoundError, ValueError) as exc:
            QtWidgets.QMessageBox.warning(self, "提示", f"模版加载失败：{exc}")
            return
        self._template = tmpl
        self._current_template_path = data
        self.template_name_edit.setText(tmpl.template_name)
        self._sample_pdf = tmpl.sample_pdf if tmpl.sample_pdf else None
        self.sample_pdf_line.setText(str(self._sample_pdf) if self._sample_pdf else "")
        self._sync_field_table()
        self._populate_mapping_table()
        self._refresh_mapping_field_options()

    def _on_browse_template_file(self) -> None:
        """浏览选择外部模版文件。"""

        file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "选择模版 JSON",
            str(TEMPLATE_DIR),
            "JSON 文件 (*.json)",
        )
        if not file_path:
            return
        self._batch_template_path = Path(file_path)
        self._update_selected_template_display(self._batch_template_path)
        self._select_template_in_combo(Path(file_path))

    def _on_delete_current_template(self) -> None:
        if not self._batch_template_path or not self._batch_template_path.exists():
            QtWidgets.QMessageBox.information(self, "提示", "当前未选择有效模版，无法删除。")
            return
        reply = QtWidgets.QMessageBox.question(
            self,
            "确认删除",
            f"是否删除当前模版文件：{self._batch_template_path.name}？",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
            QtWidgets.QMessageBox.No,
        )
        if reply != QtWidgets.QMessageBox.Yes:
            return
        try:
            self._batch_template_path.unlink()
        except Exception as exc:
            QtWidgets.QMessageBox.critical(self, "错误", f"删除失败：{exc}")
            return
        self._batch_template_path = None
        self.template_file_label.setText("当前配置：未选择")
        self.template_path_display.clear()
        self._refresh_template_combo()
        try:
            self._refresh_template_name_combo()
        except Exception:
            pass
        QtWidgets.QMessageBox.information(self, "成功", "模版文件已删除。")

    def _on_select_batch_directory(self) -> None:
        """选择批量发票文件夹。"""

        directory = QtWidgets.QFileDialog.getExistingDirectory(self, "选择发票目录")
        if not directory:
            return
        self._batch_directory = Path(directory)
        self.batch_folder_line.setText(directory)

    def _on_select_output_path(self) -> None:
        """选择 Excel 输出路径。"""

        save_path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self,
            "保存 Excel",
            "识别结果.xlsx",
            "Excel 文件 (*.xlsx)",
        )
        if not save_path:
            return
        self._batch_output_path = Path(save_path)
        self.output_path_line.setText(save_path)

    def _append_batch_status(self, message: str) -> None:
        """向批量处理状态框追加信息。"""

        self.batch_status_text.appendPlainText(message)
        self.batch_status_text.verticalScrollBar().setValue(
            self.batch_status_text.verticalScrollBar().maximum(),
        )

    def _on_start_batch_process(self) -> None:
        """执行批量识别并导出 Excel。"""

        if not self._batch_template_path or not self._batch_template_path.exists():
            QtWidgets.QMessageBox.warning(self, "提示", "请先选择有效的模版配置。")
            return
        if not self._batch_directory or not self._batch_directory.exists():
            QtWidgets.QMessageBox.warning(self, "提示", "请先选择有效的发票目录。")
            return
        if not self._batch_output_path:
            QtWidgets.QMessageBox.warning(self, "提示", "请先设置 Excel 输出路径。")
            return
        try:
            template = InvoiceTemplate.load_from_file(self._batch_template_path)
        except (FileNotFoundError, ValueError) as exc:
            QtWidgets.QMessageBox.critical(self, "错误", f"模版加载失败：{exc}")
            return
        parser = InvoiceParser(template)
        pdf_files = sorted(self._batch_directory.glob("*.pdf"))
        if not pdf_files:
            QtWidgets.QMessageBox.information(self, "提示", "目录中未找到 PDF 文件。")
            return
        self.batch_status_text.clear()
        mapped_rows: list[dict[str, str]] = []
        failures: list[tuple[str, str]] = []
        total = len(pdf_files)
        self.batch_progress.setValue(0)
        for index, pdf_path in enumerate(pdf_files, start=1):
            try:
                raw, line_items = parser.parse_pdf_with_line_items(pdf_path)
                full_text = InvoiceParser.extract_text(pdf_path)
                lines = full_text.splitlines()
                mapped_rows.extend(template.map_to_excel_rows(raw, line_items, lines))
                self._append_batch_status(f"[成功] {pdf_path.name}")
            except (PdfParseError, FileNotFoundError) as exc:
                self._append_batch_status(f"[失败] {pdf_path.name} -> {exc}")
                failures.append((pdf_path.name, str(exc)))
            progress = int(index / total * 100)
            self.batch_progress.setValue(progress)
            QtWidgets.QApplication.processEvents()
        if not mapped_rows:
            self._append_batch_status("未成功解析任何发票。")
            QtWidgets.QMessageBox.warning(self, "提示", "未成功解析任何发票。")
            return
        if failures:
            preview = "\n".join(f"{name}: {msg}" for name, msg in failures[:5])
            QtWidgets.QMessageBox.warning(
                self,
                "部分文件解析失败",
                f"失败数量：{len(failures)}\n{preview}",
            )
        try:
            writer = ExcelWriter(self._batch_output_path)
            writer.write(template.excel_headers(), mapped_rows)
            self._append_batch_status(f"Excel 已保存：{self._batch_output_path}")
            self.batch_progress.setValue(100)
        except Exception as exc:
            QtWidgets.QMessageBox.critical(self, "错误", f"写入 Excel 失败：{exc}")
            self._append_batch_status(f"写入 Excel 失败：{exc}")

    # -------- 数据同步工具 --------
    def _update_template_from_ui(self) -> None:
        """同步 UI 数据到模版对象。"""

        self._template.template_name = self.template_name_edit.text().strip()
        if self._sample_pdf:
            self._template.sample_pdf = self._sample_pdf
        try:
            fields = self._read_fields_from_table()
        except ValueError as exc:
            QtWidgets.QMessageBox.warning(self, "字段配置错误", str(exc))
            raise
        self._template.fields = fields
        self._template.mappings = self._read_mappings_from_table()
        self._template.line_items_start_label = self.line_items_start_edit.text().strip() or None
        self._template.line_items_end_label = self.line_items_end_edit.text().strip() or None
        self._refresh_mapping_field_options()

    def _update_selected_template_display(self, path: Path | None) -> None:
        """更新批量模版显示，包含名称与完整路径。"""

        if path is None:
            self.template_path_display.clear()
            self.template_file_label.setText("当前配置：未选择")
            return
        self.template_path_display.setText(str(path))
        self.template_file_label.setText(f"当前配置：{path.name}")

    @staticmethod
    def _build_template_path(template_name: str) -> Path:
        name = template_name.strip()
        if not name:
            name = "模板"
        name = name.replace("/", "_").replace("\\", "_")
        filename = f"{name}.json"
        return TEMPLATE_DIR / filename

    def _read_fields_from_table(self) -> list[FieldConfig]:
        """从表格读取字段配置。"""

        fields: list[FieldConfig] = []
        for row in range(self.fields_table.rowCount()):
            name_item = self.fields_table.item(row, 0)
            if not name_item:
                continue
            name = name_item.text().strip()
            if not name:
                continue
            label_item = self.fields_table.item(row, 1)
            label = label_item.text().strip() if label_item else ""
            regex_item = self.fields_table.item(row, 2)
            regex_text = regex_item.text().strip() if regex_item else ""
            regex_value = regex_text or None
            try:
                line_number = self._parse_optional_int(self.fields_table.item(row, 3), "行号")
                column_start = self._parse_optional_int(self.fields_table.item(row, 4), "列起")
                column_end = self._parse_optional_int(self.fields_table.item(row, 5), "列止")
            except ValueError as exc:
                raise ValueError(f"第 {row + 1} 行：{exc}") from exc
            if not regex_value and line_number is None:
                continue
            detail_flag = False
            cell_widget = self.fields_table.cellWidget(row, 6)
            if isinstance(cell_widget, QtWidgets.QCheckBox):
                detail_flag = cell_widget.isChecked()
            try:
                fields.append(
                    FieldConfig(
                        name=name,
                        label=label,
                        regex=regex_value,
                        line_number=line_number,
                        column_start=column_start,
                        column_end=column_end,
                        is_detail_field=detail_flag,
                    )
                )
            except ValueError as exc:
                raise ValueError(f"第 {row + 1} 行：{exc}") from exc
        return fields

    def _read_mappings_from_table(self) -> list[ExcelColumnMapping]:
        """从表格读取映射配置。"""

        mappings: list[ExcelColumnMapping] = []
        for row in range(self.mapping_table.rowCount()):
            column_widget = self.mapping_table.cellWidget(row, 0)
            combo_widget = self.mapping_table.cellWidget(row, 1)
            constant_widget = self.mapping_table.cellWidget(row, 2)
            if not isinstance(column_widget, QtWidgets.QLineEdit):
                continue
            column_name = column_widget.text().strip()
            if not column_name:
                continue
            source_field = ""
            if isinstance(combo_widget, QtWidgets.QComboBox):
                source_field = combo_widget.currentData() or ""
            constant_value = ""
            if isinstance(constant_widget, QtWidgets.QLineEdit):
                constant_value = constant_widget.text().strip()
            if not source_field and not constant_value:
                continue
            mappings.append(
                ExcelColumnMapping(
                    column_name=column_name,
                    source_field=source_field or None,
                    constant_value=constant_value or None,
                )
            )
        return mappings

    def _refresh_mapping_field_options(self) -> None:
        """字段变化时刷新映射下拉框。"""

        options = [(field.label or field.name, field.name) for field in self._template.fields]
        detail_options = [(f"明细列{idx}", f"__detail_col_{idx}") for idx in range(1, 21)]
        for row in range(self.mapping_table.rowCount()):
            combo_widget = self.mapping_table.cellWidget(row, 1)
            if not isinstance(combo_widget, QtWidgets.QComboBox):
                continue
            current_data = combo_widget.currentData()
            combo_widget.blockSignals(True)
            combo_widget.clear()
            combo_widget.addItem("未绑定", "")
            for label, value in options:
                combo_widget.addItem(label, value)
            for label, value in detail_options:
                combo_widget.addItem(label, value)
            index = combo_widget.findData(current_data)
            combo_widget.setCurrentIndex(index if index >= 0 else 0)
            combo_widget.blockSignals(False)

    @staticmethod
    def _parse_optional_int(
        item: QtWidgets.QTableWidgetItem | None,
        label: str,
    ) -> int | None:
        """解析可选整数字段。"""

        if item is None:
            return None
        text = item.text().strip()
        if not text:
            return None
        try:
            value = int(text)
        except ValueError as exc:
            raise ValueError(f"{label} 必须为整数") from exc
        if value <= 0:
            raise ValueError(f"{label} 必须为正整数")
        return value

    def _apply_global_styles(self) -> None:
        """配置统一 UI 主题，让按钮更具互动性。"""

        self.setStyleSheet(
            """
            QWidget {
                font-size: 14px;
            }
            QGroupBox {
                font-weight: bold;
                border: 1px solid #e4e4e7;
                border-radius: 10px;
                margin-top: 12px;
                padding: 12px;
                background-color: #ffffff;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                padding: 0 6px;
                color: #475467;
            }
            QLineEdit, QPlainTextEdit, QTableWidget {
                background-color: #f8fafc;
                border: 1px solid #e2e8f0;
                border-radius: 6px;
            }
            QTabBar::tab:selected {
                font-weight: bold;
                color: #2563eb;
            }
            """
        )

    def _apply_primary_button(self, button: QtWidgets.QPushButton) -> None:
        """高亮主按钮，强调主要操作。"""

        button.setCursor(QtCore.Qt.PointingHandCursor)
        button.setStyleSheet(
            """
            QPushButton {
                background-color: #2563eb;
                color: #ffffff;
                border: none;
                border-radius: 8px;
                padding: 10px 18px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #1d4ed8;
            }
            QPushButton:pressed {
                background-color: #1e40af;
            }
            """
        )

    def _apply_secondary_button(self, button: QtWidgets.QPushButton) -> None:
        """次要按钮样式，保持良好交互感。"""

        button.setCursor(QtCore.Qt.PointingHandCursor)
        button.setStyleSheet(
            """
            QPushButton {
                background-color: #e0f2fe;
                color: #0369a1;
                border: 1px solid #bae6fd;
                border-radius: 8px;
                padding: 8px 16px;
            }
            QPushButton:hover {
                background-color: #bae6fd;
            }
            QPushButton:pressed {
                background-color: #7dd3fc;
            }
            """
        )

    def _apply_text_button(self, button: QtWidgets.QPushButton) -> None:
        """文本按钮用于删除等操作。"""

        button.setCursor(QtCore.Qt.PointingHandCursor)
        button.setStyleSheet(
            """
            QPushButton {
                background-color: transparent;
                color: #dc2626;
                border: none;
                font-weight: bold;
            }
            QPushButton:hover {
                color: #b91c1c;
            }
            QPushButton:pressed {
                color: #991b1b;
            }
            """
        )

    def _on_add_rename_rule(self) -> None:
        row = self.rename_rules_table.rowCount()
        self.rename_rules_table.insertRow(row)
        for col in range(5):
            self.rename_rules_table.setItem(row, col, QtWidgets.QTableWidgetItem(""))
        del_btn = QtWidgets.QPushButton("删除")
        self._apply_text_button(del_btn)
        del_btn.clicked.connect(self._on_delete_rename_rule)  # type: ignore[arg-type]
        self.rename_rules_table.setCellWidget(row, 5, del_btn)

    def _on_delete_rename_rule(self) -> None:
        sender = self.sender()
        if not isinstance(sender, QtWidgets.QPushButton):
            return
        for row in range(self.rename_rules_table.rowCount()):
            if self.rename_rules_table.cellWidget(row, 5) is sender:
                self.rename_rules_table.removeRow(row)
                break

    def _read_rename_rules(self) -> list[tuple[int, int | None, int | None, str, str]]:
        rules: list[tuple[int, int | None, int | None, str, str]] = []
        for r in range(self.rename_rules_table.rowCount()):
            def get(rw: int, c: int) -> str:
                item = self.rename_rules_table.item(rw, c)
                return item.text().strip() if item else ""
            line_txt = get(r, 0)
            if not line_txt:
                continue
            try:
                line_no = int(line_txt)
            except ValueError:
                continue
            if line_no <= 0:
                continue
            col_start = get(r, 1)
            col_end = get(r, 2)
            prefix = get(r, 3)
            suffix = get(r, 4)
            cs = None
            ce = None
            try:
                cs = int(col_start) if col_start else None
            except ValueError:
                cs = None
            try:
                ce = int(col_end) if col_end else None
            except ValueError:
                ce = None
            rules.append((line_no, cs, ce, prefix, suffix))
        return rules

    def _on_rename_preview_clicked(self) -> None:
        if not hasattr(self, "rename_sample_path") or not self.rename_sample_path.exists():
            QtWidgets.QMessageBox.warning(self, "提示", "请先选择样例 PDF")
            return
        try:
            self.rename_rules_table.clearFocus()
            QtWidgets.QApplication.processEvents()
            full_text = InvoiceParser.extract_text(self.rename_sample_path)
            self._fill_rename_split_preview(full_text)
        except PdfParseError as exc:
            QtWidgets.QMessageBox.warning(self, "提示", f"读取 PDF 失败：{exc}")
            return
        preview = self._build_new_name_from_text(full_text)
        self.rename_preview_label.setText(f"预览重命名：{preview}")
