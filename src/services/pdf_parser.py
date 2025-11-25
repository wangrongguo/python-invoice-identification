from __future__ import annotations

import re
from pathlib import Path

import pdfplumber

from models.template import FieldConfig, InvoiceTemplate


class PdfParseError(RuntimeError):
    """PDF 解析异常。"""


class InvoiceParser:
    """基于 pdfplumber 的发票解析器。"""

    def __init__(self, template: InvoiceTemplate):
        self._template = template

    def parse_pdf(self, pdf_path: Path) -> dict[str, str]:
        """解析单份 PDF 返回字段值字典。"""

        if not pdf_path.exists():
            raise FileNotFoundError(f"PDF 文件不存在：{pdf_path}")
        content = self.extract_text(pdf_path)
        lines = content.splitlines()
        return self._match_fields(content, lines)

    def parse_pdf_with_line_items(self, pdf_path: Path) -> tuple[dict[str, str], list[list[str]] | None]:
        if not pdf_path.exists():
            raise FileNotFoundError(f"PDF 文件不存在：{pdf_path}")
        content = self.extract_text(pdf_path)
        lines = content.splitlines()
        li = None
        detail_start_line_1based = None
        if self._template.line_items_start_label and self._template.line_items_end_label:
            li = self._extract_line_items(content, self._template.line_items_start_label, self._template.line_items_end_label)
            rows = InvoiceParser.split_content_to_columns(content)
            for i, cols in enumerate(rows):
                if cols and cols[0].strip() == self._template.line_items_start_label.strip():
                    detail_start_line_1based = i + 2
                    break
        base: dict[str, str] = {}
        for field in self._template.fields:
            regex_error: PdfParseError | None = None
            if field.regex:
                try:
                    pattern = re.compile(field.regex, re.MULTILINE)
                    match = pattern.search(content)
                    if match is None:
                        raise PdfParseError(f"未匹配到字段：{field.name}")
                    base[field.name] = match.group(field.group_index).strip()
                    continue
                except IndexError as exc:
                    raise PdfParseError(f"正则捕获组序号无效：{field.name}") from exc
                except PdfParseError as exc:
                    regex_error = exc
                    if field.line_number is None:
                        raise
            if field.line_number is not None:
                adjusted_ln = field.line_number
                if (
                    not field.is_detail_field
                    and li is not None
                    and len(li) > 1
                    and detail_start_line_1based is not None
                    and adjusted_ln > detail_start_line_1based
                ):
                    adjusted_ln = adjusted_ln + (len(li) - 1)
                data_field = FieldConfig(**field.model_dump())
                data_field.line_number = adjusted_ln
                base[field.name] = InvoiceParser._extract_by_line(lines, data_field)
                continue
            if regex_error:
                raise regex_error
            raise PdfParseError(f"字段未配置有效的抽取方式：{field.name}")
        return base, li

    @staticmethod
    def extract_text(pdf_path: Path) -> str:
        """抽取 PDF 文本内容。"""

        try:
            with pdfplumber.open(pdf_path) as pdf:
                pages_text = [page.extract_text() or "" for page in pdf.pages]
        except pdfplumber.pdf.PDFSyntaxError as exc:
            raise PdfParseError(f"PDF 语法错误：{exc}") from exc
        except pdfplumber.utils.PDFPasswordError as exc:
            raise PdfParseError("PDF 受密码保护，无法解析") from exc
        return "\n".join(pages_text)

    @staticmethod
    def split_line_to_columns(line: str) -> list[str]:
        """将单行文本按分隔规则分列。

        分隔规则：
        1. 若存在中英文冒号（":" 或 "："），在首次出现处一分为二，返回两列；
        2. 否则按空白（ASCII 空格、制表符、中文全角空格 \u3000）连续分隔为多列；
        3. 去除各列首尾空白，过滤空列。
        """

        if not line:
            return []
        colon_index = -1
        for ch in (":", "："):
            idx = line.find(ch)
            if idx != -1:
                colon_index = idx if colon_index == -1 else min(colon_index, idx)
        if colon_index != -1:
            left = line[:colon_index].strip()
            right = line[colon_index + 1 :].strip()
            return [left, right] if left or right else []
        parts = re.split(r"[\t \u3000]+", line.strip())
        return [p for p in parts if p]

    @staticmethod
    def split_content_to_columns(content: str) -> list[list[str]]:
        """对整份文本逐行分列，返回每行的列列表。"""

        lines = content.splitlines()
        return [InvoiceParser.split_line_to_columns(line) for line in lines]

    @staticmethod
    def _extract_line_items(content: str, start_label: str, end_label: str) -> list[list[str]]:
        rows = InvoiceParser.split_content_to_columns(content)
        start_idx = None
        end_idx = None
        for i, cols in enumerate(rows):
            if cols and cols[0].strip() == start_label.strip():
                start_idx = i + 1
                break
        if start_idx is None:
            return []
        for j in range(start_idx, len(rows)):
            cols = rows[j]
            if cols and cols[0].strip() == end_label.strip():
                end_idx = j
                break
        if end_idx is None:
            end_idx = len(rows)
        result: list[list[str]] = []
        for k in range(start_idx, end_idx):
            cols = rows[k]
            if cols:
                result.append(cols)
        return result

    def _match_fields(self, content: str, lines: list[str]) -> dict[str, str]:
        """根据模版配置匹配字段。"""

        results: dict[str, str] = {}
        for field in self._template.fields:
            results[field.name] = self._match_single_field(content, lines, field)
        return results

    @staticmethod
    def _match_single_field(content: str, lines: list[str], field: FieldConfig) -> str:
        """先尝试正则匹配，若失败则按行列定位。"""

        regex_error: PdfParseError | None = None
        if field.regex:
            try:
                pattern = re.compile(field.regex, re.MULTILINE)
                match = pattern.search(content)
                if match is None:
                    raise PdfParseError(f"未匹配到字段：{field.name}")
                return match.group(field.group_index).strip()
            except IndexError as exc:
                raise PdfParseError(f"正则捕获组序号无效：{field.name}") from exc
            except PdfParseError as exc:
                regex_error = exc
                if field.line_number is None:
                    raise
        if field.line_number is not None:
            return InvoiceParser._extract_by_line(lines, field)
        if regex_error:
            raise regex_error
        raise PdfParseError(f"字段未配置有效的抽取方式：{field.name}")

    @staticmethod
    def _extract_by_line(lines: list[str], field: FieldConfig) -> str:
        """根据行号和列范围抽取文本（列按分列规则计算）。"""

        assert field.line_number is not None
        index = field.line_number - 1
        if index < 0 or index >= len(lines):
            raise PdfParseError(
                f"字段 {field.name} 行号超出范围：{field.line_number}",
            )
        line_text = lines[index]
        if field.column_start is None:
            return line_text.strip()
        segments = InvoiceParser.split_line_to_columns(line_text)
        if not segments:
            return ""
        start_seg = max(field.column_start - 1, 0)
        if start_seg >= len(segments):
            return ""
        if field.column_end is None:
            return segments[start_seg].strip()
        end_seg = min(field.column_end, len(segments))
        if end_seg <= field.column_start:
            return segments[start_seg].strip()
        return " ".join(s.strip() for s in segments[start_seg:end_seg]).strip()

