# 智能发票识别与数据导出工具

一个基于 PyQt5 的桌面应用，支持从可抽取文字的发票 PDF 中识别关键信息，并批量导出为 Excel 文件。通过可视化的“模版配置 + 映射”流程，用户无需编程即可完成字段抽取与表头映射。

---

## 功能特性
- 模版驱动识别：为不同版式的发票配置独立识别模版（JSON）。
- 双识别策略：支持“正则表达式匹配”与“按行号/列范围截取”。
- 映射到 Excel：以所配的映射为准生成 Excel 列与行数据。
- 批量处理：选择发票目录，进度条与成功/失败日志实时显示。
- 可视化预览：识别样例 PDF 后实时查看原始字段与映射预览。

---

## 运行环境
- 操作系统：macOS、Windows、Linux
- Python：3.9+（建议 3.10/3.11）
- 依赖：`PyQt5`、`pdfplumber`、`pandas`、`pydantic`

---

## 快速开始

### 1. 克隆与安装依赖
```bash
# 可选：创建并启用虚拟环境
python3 -m venv .venv
source .venv/bin/activate  # Windows 使用 .venv\Scripts\activate

# 安装依赖
pip install -r requirements.txt
```

### 2. 启动应用
```bash
python main.py
```

---

## 使用说明

### 步骤一：模版设置与映射
1. 选择一张样例发票 PDF（必须可抽取文字，扫描件暂不支持）。
2. 在“PDF 字段识别配置”表格中新增/编辑字段：
   - 字段名称：英文标识（如 `invoice_number`）。
   - 定位标签：用于描述或辅助定位（非必填）。
   - 正则表达式：如 `发票号码[:：]\s*(\w+)`，默认取第 1 组。
   - 行号/列起/列止：按行截取时使用（行列均从 1 开始，列止含当前位）。
3. 在“目标 Excel 字段映射”中为每个 Excel 列选择来源字段或填写固定值。
4. 点击“开始识别示例”，查看“原始识别字段 (JSON)”与“映射预览 (Excel 输出)”。
5. 调整到满意后，点击“保存模版与映射配置”，生成一个 `.json` 模版文件保存在 `templates/` 目录。

### 步骤二：批量识别与导出
1. 在“批量处理发票并生成 Excel”卡片选择要应用的模版（或浏览外部模版）。
2. 选择包含发票的文件夹（仅处理 `.pdf` 文件）。
3. 选择 Excel 输出路径与文件名（如 `识别结果.xlsx`）。
4. 点击“开始批量识别并导出 Excel”，查看进度条与状态日志。

---

## 配置文件（模版）格式

模版文件为 JSON，包含字段配置与 Excel 映射。示例：
```json
{
  "template_name": "默认模版名称",
  "sample_pdf": "C:/path/to/sample.pdf",
  "fields": [
    {
      "name": "invoice_number",
      "label": "发票号码",
      "regex": "发票号码[:：]\\s*(\\w+)",
      "group_index": 1
    },
    {
      "name": "invoice_date",
      "label": "开票日期",
      "regex": "开票日期[:：]\\s*([\\d\\-年月日]+)",
      "group_index": 1
    }
  ],
  "mappings": [
    {
      "column_name": "发票号码",
      "source_field": "invoice_number",
      "constant_value": null
    },
    {
      "column_name": "开票日期",
      "source_field": "invoice_date",
      "constant_value": null
    }
  ]
}
```

字段 (`fields`) 说明：
- `name`：字段英文名，作为数据字典的键与映射来源。
- `label`：人类可读标签（用于界面显示或辅助理解）。
- `regex`：可选，正则表达式；当匹配失败且未配置 `line_number` 会报错。
- `group_index`：正则捕获组序号，默认 `1`。
- `line_number`：可选，原文行号（从 `1` 开始）。
- `column_start`/`column_end`：可选，按行截取的列范围（从 `1` 开始，列止含当前位）。

映射 (`mappings`) 说明：
- `column_name`：Excel 目标列名。
- `source_field`：来源字段名称（与 `fields.name` 对应）。
- `constant_value`：固定值（与 `source_field` 二选一，至少填写一个）。

---

## 模块与接口说明（开发者）

> 代码位置以 `file_path:line_number` 标注，可在 IDE 中快速定位。

- `src/models/template.py`
  - `FieldConfig`（字段配置）`src/models/template.py:10-53`
    - 字段：`name`、`label`、`regex`、`group_index`、`line_number`、`column_start`、`column_end`
    - 校验：至少有 `regex` 或 `line_number`；列范围需配行号；`column_end >= column_start`
  - `ExcelColumnMapping`（列映射）`src/models/template.py:56-71`
    - 字段：`column_name`、`source_field`、`constant_value`
    - 校验：必须设置 `source_field` 或 `constant_value` 至少一个
  - `InvoiceTemplate`（模版）
    - `serialize() -> str`：序列化为 JSON 字符串 `src/models/template.py:84-89`
    - `load_from_file(path) -> InvoiceTemplate`：从文件加载并校验 `src/models/template.py:90-101`
    - `save_to_file(path) -> None`：保存到文件 `src/models/template.py:102-107`
    - `excel_headers() -> list[str]`：返回导出表头 `src/models/template.py:113-119`
    - `map_to_excel_row(data) -> dict[str, str]`：按映射生成行 `src/models/template.py:120-133`

- `src/services/pdf_parser.py`
  - `PdfParseError`：解析异常类型 `src/services/pdf_parser.py:11-13`
  - `InvoiceParser(template)`：解析器 `src/services/pdf_parser.py:15-20`
    - `parse_pdf(pdf_path) -> dict[str, str]`：解析单份 PDF 并返回字段字典 `src/services/pdf_parser.py:21-29`
    - `extract_text(pdf_path) -> str`：抽取全文（多页拼接）`src/services/pdf_parser.py:31-42`
    - 内部匹配：
      - `_match_fields(content, lines) -> dict[str, str]` `src/services/pdf_parser.py:43-49`
      - `_match_single_field(content, lines, field) -> str`：先正则，失败则行列 `src/services/pdf_parser.py:51-74`
      - `_extract_by_line(lines, field) -> str`：按行号/列范围截取 `src/services/pdf_parser.py:75-93`

- `src/services/excel_writer.py`
  - `ExcelWriter(output_path)`：写出 Excel `src/services/excel_writer.py:9-14`
    - `write(headers, rows) -> Path`：将 `rows` 写入 `output_path` `src/services/excel_writer.py:15-21`

- `src/ui/main_window.py`
  - 两步流程与所有交互（按钮、表格、预览、进度）
  - 样例识别入口：`_on_parse_sample()` `src/ui/main_window.py:501-529`
  - 批量处理入口：`_on_start_batch_process()` `src/ui/main_window.py:636-679`

---

## 目录结构
```
.
├── main.py
├── requirements.txt
├── src/
│   ├── models/
│   │   └── template.py
│   ├── services/
│   │   ├── excel_writer.py
│   │   └── pdf_parser.py
│   └── ui/
│       └── main_window.py
└── templates/
    ├── invoice_template.json
    └── _.json
```

---

## 常见问题（FAQ）
- PDF 无法抽取文字：本工具依赖文字抽取，扫描件或仅包含图片的 PDF 将无法识别。需要 OCR 方案（如 `pytesseract` + `pdf2image`），当前未集成。
- PDF 加密/损坏：会抛出解析异常（`PdfParseError`），请先解除加密或更换文件。
- 正则未匹配到：请调整正则或改用“行号/列范围”方式。
- 映射列为空：来源字段不存在或为空时，导出为空字符串；可用 `constant_value` 设置固定值。
- 多页 PDF：会按页拼接文本后再识别，行号以拼接后的整体文本计算。

---

## 开发与调试建议（Trae IDE）
- 使用代码跳转与内联行号定位到文档中标注的 `file_path:line_number`。
- 集成终端：运行 `pip install -r requirements.txt` 与 `python main.py` 进行快速验证。
- 断点与日志：界面操作集中在 `src/ui/main_window.py`，可在按钮回调处下断点。

---

## 许可与致谢
- 依赖开源库：`PyQt5`、`pdfplumber`、`pandas`、`pydantic`。
- 许可：未指定许可时默认内部使用；如需开源分发请补充许可证文件。

---

## 变更记录
- v0.1：创建项目与初始功能；新增 README 文档。

