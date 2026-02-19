from __future__ import annotations

from datetime import datetime
from decimal import Decimal
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def _normalize_value(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, Decimal):
        return format(value, "f")
    return str(value)


def extract_docx_to_lines(path: str) -> list[str]:
    document = Document(path)
    lines: list[str] = []

    for paragraph in document.paragraphs:
        text = paragraph.text.replace("\r", "").replace("\n", " ")
        lines.append(text)

    for table_index, table in enumerate(document.tables, start=1):
        lines.append(f"[[TABLE]] {table_index}")
        for row in table.rows:
            row_values = [
                cell.text.replace("\r", "").replace("\n", " ").strip()
                for cell in row.cells
            ]
            lines.append(" | ".join(row_values))

    return lines


def extract_xlsx_to_lines(path: str) -> list[str]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    lines: list[str] = []

    for sheet in workbook.worksheets:
        lines.append(f"[[SHEET]] {sheet.title}")
        for row_index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
            values = [_normalize_value(value) for value in row]
            while values and values[-1] == "":
                values.pop()
            if values:
                lines.append(f"R{row_index}\t" + "\t".join(values))

    workbook.close()
    return lines


def extract_xlsx_cells(path: str) -> dict[str, dict[str, str]]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheets: dict[str, dict[str, str]] = {}

    for sheet in workbook.worksheets:
        cells: dict[str, str] = {}
        for row_index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
            for col_index, value in enumerate(row, start=1):
                normalized = _normalize_value(value)
                if normalized == "":
                    continue
                coordinate = f"{get_column_letter(col_index)}{row_index}"
                cells[coordinate] = normalized
        sheets[sheet.title] = cells

    workbook.close()
    return sheets


def ensure_file_exists(path: str) -> None:
    if not Path(path).exists():
        raise FileNotFoundError(f"File not found: {path}")
