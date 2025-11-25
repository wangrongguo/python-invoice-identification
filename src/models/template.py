from __future__ import annotations

import json
from pathlib import Path
from typing import Iterable

from pydantic import BaseModel, Field, ValidationError, model_validator


class FieldConfig(BaseModel):
    """描述单个发票字段抽取配置。"""

    name: str = Field(description="字段英文名称，用于生成 Excel 列名")
    label: str = Field(description="用于定位字段的关键字或标识文本")
    regex: str | None = Field(default=None, description="匹配目标值的正则表达式")
    group_index: int = Field(default=1, ge=0, description="捕获组序号，默认为 1")
    line_number: int | None = Field(
        default=None,
        ge=1,
        description="原文行号（从 1 开始），用于按行取值",
    )
    column_start: int | None = Field(
        default=None,
        ge=1,
        description="按行取值时的起始列（从 1 开始）",
    )
    column_end: int | None = Field(
        default=None,
        ge=1,
        description="按行取值时的结束列（从 1 开始，含当前列）",
    )
    is_detail_field: bool = Field(
        default=False,
        description="是否为明细字段（随明细循环，按行递增同列范围取值）",
    )

    @model_validator(mode="after")
    def _validate_strategy(self) -> "FieldConfig":
        """确保字段至少配置正则或行号。"""

        if not self.regex and self.line_number is None:
            msg = "字段必须配置正则或行号"
            raise ValueError(msg)
        if self.column_start is not None and self.line_number is None:
            msg = "设置列范围时必须指定行号"
            raise ValueError(msg)
        if self.column_end is not None and self.column_start is None:
            msg = "列终止值依赖列起始值"
            raise ValueError(msg)
        if (
            self.column_start is not None
            and self.column_end is not None
            and self.column_end < self.column_start
        ):
            msg = "列终止值必须大于等于列起始值"
            raise ValueError(msg)
        if self.is_detail_field and self.line_number is None:
            msg = "明细字段必须设置首行的行号"
            raise ValueError(msg)
        return self


class ExcelColumnMapping(BaseModel):
    """描述 Excel 列与识别字段之间的映射关系。"""

    column_name: str = Field(description="目标 Excel 列名")
    source_field: str | None = Field(default=None, description="来源字段名称")
    constant_value: str | None = Field(default=None, description="固定值填充")
    
    detail_column_index: int | None = Field(default=None, ge=1, description="当为明细行时取第几列的值")

    @model_validator(mode="after")
    def _validate_source_or_constant(self) -> "ExcelColumnMapping":
        """确保至少设置来源字段或固定值。"""

        if not self.source_field and not self.constant_value:
            msg = "Excel 列映射必须指定来源字段或固定值"
            raise ValueError(msg)
        return self


class InvoiceTemplate(BaseModel):
    """发票识别模版配置。"""

    template_name: str = Field(description="模版名称")
    sample_pdf: Path | None = Field(default=None, description="模版示例 PDF 路径")
    fields: list[FieldConfig] = Field(default_factory=list, description="字段配置列表")
    mappings: list[ExcelColumnMapping] = Field(
        default_factory=list,
        description="目标 Excel 列映射配置",
    )
    line_items_start_label: str | None = Field(default=None, description="明细起始标记，来自分列后的第1列")
    line_items_end_label: str | None = Field(default=None, description="明细终止标记，来自分列后的第1列")

    def serialize(self) -> str:
        """返回 JSON 字符串表示，便于落盘。"""

        json_ready = self.model_dump(mode="json")
        return json.dumps(json_ready, indent=2, ensure_ascii=False)

    @staticmethod
    def load_from_file(path: Path) -> "InvoiceTemplate":
        """从 JSON 文件恢复模版。"""

        try:
            content = path.read_text(encoding="utf-8")
            return InvoiceTemplate.model_validate_json(content)
        except FileNotFoundError as exc:
            raise FileNotFoundError(f"模版文件不存在：{path}") from exc
        except ValidationError as exc:
            raise ValueError(f"模版文件格式错误：{exc}") from exc

    def save_to_file(self, path: Path) -> None:
        """将模版保存为 JSON 文件。"""

        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(self.serialize(), encoding="utf-8")

    def field_names(self) -> Iterable[str]:
        """返回所有字段名称，便于构造 Excel 表头。"""

        return (field.name for field in self.fields)

    def excel_headers(self) -> list[str]:
        """返回 Excel 输出列顺序。"""

        if not self.mappings:
            return list(self.field_names())
        return [mapping.column_name for mapping in self.mappings]

    def map_to_excel_row(self, data: dict[str, str]) -> dict[str, str]:
        """根据映射生成 Excel 行数据。"""

        if not self.mappings:
            return {field.name: data.get(field.name, "") for field in self.fields}
        row: dict[str, str] = {}
        for mapping in self.mappings:
            if mapping.source_field and mapping.source_field in data:
                row[mapping.column_name] = data[mapping.source_field]
            elif mapping.constant_value is not None:
                row[mapping.column_name] = mapping.constant_value
            else:
                row[mapping.column_name] = ""
        return row

    def map_to_excel_rows(
        self,
        data: dict[str, str],
        line_items: list[list[str]] | None,
        content_lines: list[str] | None = None,
    ) -> list[dict[str, str]]:
        if not line_items:
            return [self.map_to_excel_row(data)]
        rows: list[dict[str, str]] = []
        for segs in line_items:
            r: dict[str, str] = {}
            for mapping in self.mappings:
                if mapping.detail_column_index is not None:
                    idx = mapping.detail_column_index - 1
                    r[mapping.column_name] = segs[idx].strip() if 0 <= idx < len(segs) else ""
                elif mapping.source_field and mapping.source_field.startswith("__detail_col_"):
                    try:
                        idx = int(mapping.source_field.replace("__detail_col_", "")) - 1
                    except ValueError:
                        idx = -1
                    r[mapping.column_name] = segs[idx].strip() if 0 <= idx < len(segs) else ""
                elif mapping.source_field:
                    # 若来源是普通字段名，尝试支持明细字段按行递增取值
                    fld = next((f for f in self.fields if f.name == mapping.source_field), None)
                    if fld and fld.is_detail_field and content_lines is not None and fld.line_number is not None:
                        # 当前明细行的索引
                        detail_index = len(rows)
                        actual_line = fld.line_number + detail_index
                        line_idx = actual_line - 1
                        if 0 <= line_idx < len(content_lines):
                            line_text = content_lines[line_idx]
                            if fld.column_start is None:
                                r[mapping.column_name] = line_text.strip()
                            else:
                                # 按列范围截取（与解析器一致的规则）
                                import re as _re
                                # 优先尝试冒号分列，否则按空白分列
                                colon_index = -1
                                for ch in (":", "："):
                                    idx = line_text.find(ch)
                                    if idx != -1:
                                        colon_index = idx if colon_index == -1 else min(colon_index, idx)
                                if colon_index != -1:
                                    left = line_text[:colon_index].strip()
                                    right = line_text[colon_index + 1 :].strip()
                                    segments = [left, right] if left or right else []
                                else:
                                    segments = [p for p in _re.split(r"[\t \u3000]+", line_text.strip()) if p]
                                if not segments:
                                    r[mapping.column_name] = ""
                                else:
                                    start_seg = max((fld.column_start or 1) - 1, 0)
                                    if start_seg >= len(segments):
                                        r[mapping.column_name] = ""
                                    elif fld.column_end is None:
                                        r[mapping.column_name] = segments[start_seg].strip()
                                    else:
                                        end_seg = min(fld.column_end, len(segments))
                                        if end_seg <= (fld.column_start or 1):
                                            r[mapping.column_name] = segments[start_seg].strip()
                                        else:
                                            r[mapping.column_name] = " ".join(s.strip() for s in segments[start_seg:end_seg]).strip()
                        else:
                            r[mapping.column_name] = ""
                    else:
                        r[mapping.column_name] = data.get(mapping.source_field, "")
                elif mapping.constant_value is not None:
                    r[mapping.column_name] = mapping.constant_value
                else:
                    r[mapping.column_name] = ""
            rows.append(r)
        return rows

