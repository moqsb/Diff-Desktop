from __future__ import annotations

import re
from pathlib import Path

from diff_match_patch import diff_match_patch
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from core.adaptive_diff import segment_row_count
from core.line_accessor import MappedLineAccessor
from core.models import ComparisonResult, DiffSegment

INLINE_DIFF_CHAR_LIMIT = 5000


def _to_excel_column_name(index: int) -> str:
    n = max(0, index) + 1
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def _format_bytes(num_bytes: int) -> str:
    units = ["B", "KB", "MB", "GB", "TB"]
    value = float(max(0, num_bytes))
    for unit in units:
        if value < 1024 or unit == units[-1]:
            return f"{value:.2f} {unit}"
        value /= 1024
    return f"{num_bytes} B"


def _rich_text_single(text: str, font: InlineFont) -> CellRichText | str:
    if not text:
        return text
    rich = CellRichText()
    rich.append(TextBlock(font, text))
    return rich


def _inline_diff_rich_values(
    left_text: str,
    right_text: str,
    dmp: diff_match_patch,
    normal_font: InlineFont,
    deleted_font: InlineFont,
    inserted_font: InlineFont,
) -> tuple[CellRichText | str, CellRichText | str]:
    if not left_text and not right_text:
        return left_text, right_text
    if not left_text:
        return left_text, _rich_text_single(right_text, inserted_font)
    if not right_text:
        return _rich_text_single(left_text, deleted_font), right_text
    if len(left_text) + len(right_text) > INLINE_DIFF_CHAR_LIMIT:
        return left_text, right_text

    diffs = dmp.diff_main(left_text, right_text, checklines=False)
    dmp.diff_cleanupSemanticLossless(diffs)

    left_rich = CellRichText()
    right_rich = CellRichText()
    has_highlight = False

    for op, text in diffs:
        if not text:
            continue
        if op == -1:
            left_rich.append(TextBlock(deleted_font, text))
            has_highlight = True
        elif op == 1:
            right_rich.append(TextBlock(inserted_font, text))
            has_highlight = True
        else:
            left_rich.append(TextBlock(normal_font, text))
            right_rich.append(TextBlock(normal_font, text))

    if not has_highlight:
        return left_text, right_text
    return left_rich, right_rich


def _format_excel_rendered_line(text: str, max_visible_cells: int = 16) -> str:
    raw = str(text or "").rstrip("\r\n")
    if not raw:
        return ""

    if raw.startswith("[[SHEET]]"):
        name = raw.replace("[[SHEET]]", "", 1).strip()
        return f"Sheet: {name or '-'}"

    match = re.match(r"^R(\d+)(?:\t(.*))?$", raw)
    if not match:
        return raw

    row_number = match.group(1)
    body = match.group(2) or ""
    values = body.split("\t") if body else []
    if not values:
        return f"Row {row_number}: (empty)"

    first_non_empty = 0
    while first_non_empty < len(values) and values[first_non_empty] == "":
        first_non_empty += 1

    if first_non_empty >= len(values):
        return f"Row {row_number}: (empty)"

    rendered_cells: list[str] = []
    hidden_non_empty = 0
    for idx in range(first_non_empty, len(values)):
        value = values[idx]
        if value == "":
            continue
        if len(rendered_cells) < max_visible_cells:
            rendered_cells.append(f"{_to_excel_column_name(idx)}={value}")
        else:
            hidden_non_empty += 1

    if not rendered_cells:
        return f"Row {row_number}: (empty)"

    start_hint = ""
    if first_non_empty > 0:
        start_hint = f"Start at {_to_excel_column_name(first_non_empty)} | "

    suffix = f" | +{hidden_non_empty} more cells" if hidden_non_empty else ""
    return f"Row {row_number} | {start_hint}{' | '.join(rendered_cells)}{suffix}"


def _segment_row_values(
    segment: DiffSegment,
    offset: int,
    left_accessor: MappedLineAccessor | None,
    right_accessor: MappedLineAccessor | None,
) -> tuple[str, str, str, str, str]:
    if segment.collapsed:
        if segment.status in {"equal", "equal_block"}:
            text = segment.description or f"{segment.left_len} identical lines collapsed"
            left_no = str(segment.left_start + 1) if segment.left_len else ""
            right_no = str(segment.right_start + 1) if segment.right_len else ""
            return "equal", left_no, text, right_no, text

        text = segment.description or f"Changed block: {segment.left_len} vs {segment.right_len} lines"
        left_no = str(segment.left_start + 1) if segment.left_len else ""
        right_no = str(segment.right_start + 1) if segment.right_len else ""
        return "changed", left_no, text, right_no, text

    if left_accessor is None and right_accessor is None:
        left_no = str(segment.left_start + 1) if segment.left_len else ""
        right_no = str(segment.right_start + 1) if segment.right_len else ""
        left_text = str(segment.metadata.get("left_text", ""))
        right_text = str(segment.metadata.get("right_text", ""))
        status = segment.status if segment.status in {"inserted", "deleted", "changed"} else "changed"
        return status, left_no, left_text, right_no, right_text

    if segment.status in {"equal", "equal_block"}:
        left_idx = segment.left_start + offset
        right_idx = segment.right_start + offset
        left_text = left_accessor.get_line(left_idx) if left_accessor else ""
        right_text = right_accessor.get_line(right_idx) if right_accessor else ""
        return "equal", str(left_idx + 1), left_text, str(right_idx + 1), right_text

    if segment.status == "inserted":
        right_idx = segment.right_start + offset
        right_text = right_accessor.get_line(right_idx) if right_accessor else ""
        return "inserted", "", "", str(right_idx + 1), right_text

    if segment.status == "deleted":
        left_idx = segment.left_start + offset
        left_text = left_accessor.get_line(left_idx) if left_accessor else ""
        return "deleted", str(left_idx + 1), left_text, "", ""

    left_idx = segment.left_start + offset if offset < segment.left_len else None
    right_idx = segment.right_start + offset if offset < segment.right_len else None

    if left_idx is None:
        right_text = right_accessor.get_line(right_idx) if right_accessor else ""
        return "inserted", "", "", str(right_idx + 1), right_text
    if right_idx is None:
        left_text = left_accessor.get_line(left_idx) if left_accessor else ""
        return "deleted", str(left_idx + 1), left_text, "", ""

    left_text = left_accessor.get_line(left_idx) if left_accessor else ""
    right_text = right_accessor.get_line(right_idx) if right_accessor else ""
    return "changed", str(left_idx + 1), left_text, str(right_idx + 1), right_text


def export_diff_to_excel(result: ComparisonResult, output_path: str, max_rows: int = 300000) -> str:
    destination = Path(output_path)

    left_accessor = MappedLineAccessor(result.left_index) if result.left_index and not result.left_index.is_binary else None
    right_accessor = MappedLineAccessor(result.right_index) if result.right_index and not result.right_index.is_binary else None
    dmp = diff_match_patch()
    dmp.Diff_Timeout = 0.15

    wb = Workbook()
    ws = wb.active
    ws.title = "Diff Report"

    thin = Side(style="thin", color="D5DEEA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(fill_type="solid", fgColor="E8F1FC")
    status_fill = {
        "equal": PatternFill(fill_type="solid", fgColor="FFFFFF"),
        "inserted": PatternFill(fill_type="solid", fgColor="F0FDF4"),
        "deleted": PatternFill(fill_type="solid", fgColor="FEF2F2"),
        "changed": PatternFill(fill_type="solid", fgColor="FFFBEB"),
    }

    title_font = Font(name="Calibri", size=16, bold=True, color="0D2A4A")
    label_font = Font(name="Calibri", size=10, bold=True, color="526581")
    value_font = Font(name="Calibri", size=11, bold=True, color="1F334D")
    head_font = Font(name="Calibri", size=11, bold=True, color="20354F")
    mono_font = Font(name="Consolas", size=10, color="0F223D")
    status_font = Font(name="Calibri", size=10, bold=True, color="374151")
    inline_normal = InlineFont(rFont="Consolas", sz=10, color="FF0F223D")
    inline_deleted = InlineFont(rFont="Consolas", sz=10, color="FF9C1C1C", strike=True)
    inline_inserted = InlineFont(rFont="Consolas", sz=10, color="FF166534", b=True)

    ws.merge_cells("A1:E1")
    ws["A1"] = "Diff Report"
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("A2:E2")
    ws["A2"] = f"{Path(result.left_path).name}  vs  {Path(result.right_path).name}"
    ws["A2"].font = Font(name="Calibri", size=11, bold=True, color="24415F")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")

    ws["A4"] = "Inserted"
    ws["B4"] = result.summary.inserted
    ws["C4"] = "Deleted"
    ws["D4"] = result.summary.deleted
    ws["E4"] = f"Changed: {result.summary.changed}"

    ws["A5"] = "Unchanged"
    ws["B5"] = result.summary.unchanged
    ws["C5"] = "Duration"
    ws["D5"] = f"{result.stats.duration_ms:.2f} ms"
    ws["E5"] = f"{_format_bytes(result.stats.left_size_bytes)} vs {_format_bytes(result.stats.right_size_bytes)}"

    for row in (4, 5):
        for col in range(1, 6):
            cell = ws.cell(row=row, column=col)
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center")
            if row == 4 and col in (1, 3):
                cell.font = label_font
            elif row == 5 and col in (1, 3):
                cell.font = label_font
            else:
                cell.font = value_font

    header_row = 7
    headers = ["STATUS", "L#", "LEFT", "R#", "RIGHT"]
    for col, title in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col, value=title)
        cell.font = head_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A8"
    ws.auto_filter.ref = f"A{header_row}:E{header_row}"

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 110
    ws.column_dimensions["D"].width = 8
    ws.column_dimensions["E"].width = 110

    row_cursor = 8
    written = 0

    try:
        for segment in result.segments:
            count = segment_row_count(segment)
            for offset in range(count):
                if written >= max_rows:
                    ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=5)
                    cell = ws.cell(row=row_cursor, column=1, value="Output truncated for safety. Increase max_rows to export everything.")
                    cell.font = Font(name="Calibri", size=10, bold=True, color="92400E")
                    cell.fill = PatternFill(fill_type="solid", fgColor="FFFBEB")
                    cell.border = border
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    row_cursor += 1
                    break

                status, left_no, left_text, right_no, right_text = _segment_row_values(
                    segment,
                    offset,
                    left_accessor,
                    right_accessor,
                )
                status = status if status in status_fill else "changed"

                if result.comparison_kind == "excel" and result.display_mode == "rendered":
                    left_text = _format_excel_rendered_line(left_text)
                    right_text = _format_excel_rendered_line(right_text)

                values = [status.upper(), left_no, left_text, right_no, right_text]
                ws.append(values)

                for col in range(1, 6):
                    cell = ws.cell(row=row_cursor, column=col)
                    cell.border = border
                    cell.fill = status_fill[status]

                    if col == 1:
                        cell.font = status_font
                        cell.alignment = Alignment(horizontal="center", vertical="top")
                    elif col in (2, 4):
                        cell.font = Font(name="Calibri", size=10, color="5F7390")
                        cell.alignment = Alignment(horizontal="right", vertical="top")
                    else:
                        cell.font = mono_font
                        cell.number_format = "@"
                        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

                left_value: CellRichText | str = left_text
                right_value: CellRichText | str = right_text
                if status == "changed":
                    left_value, right_value = _inline_diff_rich_values(
                        left_text,
                        right_text,
                        dmp,
                        normal_font=inline_normal,
                        deleted_font=inline_deleted,
                        inserted_font=inline_inserted,
                    )
                elif status == "deleted":
                    left_value = _rich_text_single(left_text, inline_deleted)
                elif status == "inserted":
                    right_value = _rich_text_single(right_text, inline_inserted)

                ws.cell(row=row_cursor, column=3).value = left_value
                ws.cell(row=row_cursor, column=5).value = right_value

                row_cursor += 1
                written += 1

            if written >= max_rows:
                break
    finally:
        if left_accessor:
            left_accessor.close()
        if right_accessor:
            right_accessor.close()

    wb.save(destination)
    return str(destination)
