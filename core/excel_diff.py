from __future__ import annotations

import csv
import hashlib
import tempfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Callable, Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .errors import ComparisonCancelled
from .models import CellChange, SheetSummary

ProgressFn = Callable[[str, int, int], None]
CancelFn = Callable[[], bool]


@dataclass
class _SheetScan:
    checksum: str
    cells: dict[str, str]
    rows: set[int]
    cols: set[int]


@dataclass
class ExcelDiffOutput:
    preview_changes: list[CellChange]
    sheet_summaries: list[SheetSummary]
    all_changes_csv: str


def _normalize_value(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, Decimal):
        return format(value, "f")
    return str(value)


def _scan_sheet(path: str, sheet_name: str, is_cancelled: Optional[CancelFn]) -> _SheetScan:
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook[sheet_name]
    except KeyError:
        workbook.close()
        return _SheetScan(checksum="", cells={}, rows=set(), cols=set())

    hasher = hashlib.blake2b(digest_size=16)
    cells: dict[str, str] = {}
    rows: set[int] = set()
    cols: set[int] = set()

    for row_index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
        if is_cancelled and is_cancelled():
            workbook.close()
            raise ComparisonCancelled("Excel diff cancelled")

        for col_index, value in enumerate(row, start=1):
            normalized = _normalize_value(value)
            if normalized == "":
                continue

            cell = f"{get_column_letter(col_index)}{row_index}"
            cells[cell] = normalized
            rows.add(row_index)
            cols.add(col_index)

            hasher.update(cell.encode("utf-8", errors="ignore"))
            hasher.update(b"=")
            hasher.update(normalized.encode("utf-8", errors="replace"))
            hasher.update(b"\n")

    workbook.close()
    return _SheetScan(checksum=hasher.hexdigest(), cells=cells, rows=rows, cols=cols)


def compare_excel_workbooks(
    left_path: str,
    right_path: str,
    max_changes_in_memory: int = 200000,
    on_progress: Optional[ProgressFn] = None,
    is_cancelled: Optional[CancelFn] = None,
) -> ExcelDiffOutput:
    left_wb = load_workbook(left_path, data_only=True, read_only=True)
    right_wb = load_workbook(right_path, data_only=True, read_only=True)

    left_sheet_names = set(left_wb.sheetnames)
    right_sheet_names = set(right_wb.sheetnames)
    all_sheet_names = sorted(left_sheet_names | right_sheet_names)

    left_wb.close()
    right_wb.close()

    scans_left: dict[str, _SheetScan] = {}
    scans_right: dict[str, _SheetScan] = {}

    workers = min(4, max(1, len(all_sheet_names)))
    with ThreadPoolExecutor(max_workers=workers) as executor:
        futures = {}
        for sheet_name in all_sheet_names:
            if sheet_name in left_sheet_names:
                futures[executor.submit(_scan_sheet, left_path, sheet_name, is_cancelled)] = ("left", sheet_name)
            if sheet_name in right_sheet_names:
                futures[executor.submit(_scan_sheet, right_path, sheet_name, is_cancelled)] = ("right", sheet_name)

        completed = 0
        for future in futures:
            side, sheet_name = futures[future]
            scan = future.result()
            if side == "left":
                scans_left[sheet_name] = scan
            else:
                scans_right[sheet_name] = scan

            completed += 1
            if on_progress:
                on_progress("diffing", completed, max(1, len(futures)))

    preview_changes: list[CellChange] = []
    sheet_summaries: list[SheetSummary] = []

    tmp_csv = tempfile.NamedTemporaryFile(
        prefix="excel_diff_",
        suffix=".csv",
        delete=False,
        mode="w",
        newline="",
        encoding="utf-8",
    )
    tmp_csv_path = tmp_csv.name
    with tmp_csv:
        writer = csv.writer(tmp_csv)
        writer.writerow(["sheet", "cell", "old_value", "new_value", "change_type"])

        for sheet_name in all_sheet_names:
            if is_cancelled and is_cancelled():
                raise ComparisonCancelled("Excel diff cancelled")

            left_scan = scans_left.get(sheet_name)
            right_scan = scans_right.get(sheet_name)

            if left_scan is None:
                # Entire sheet added
                inserted_cells = len(right_scan.cells) if right_scan else 0
                summary = SheetSummary(
                    sheet=sheet_name,
                    checksum_left="",
                    checksum_right=(right_scan.checksum if right_scan else ""),
                    inserted_cells=inserted_cells,
                    deleted_cells=0,
                    changed_cells=0,
                    inserted_rows=len(right_scan.rows) if right_scan else 0,
                    deleted_rows=0,
                    inserted_cols=len(right_scan.cols) if right_scan else 0,
                    deleted_cols=0,
                    skipped_as_identical=False,
                )
                sheet_summaries.append(summary)
                if right_scan:
                    for cell, value in right_scan.cells.items():
                        writer.writerow([sheet_name, cell, "", value, "inserted"])
                        if len(preview_changes) < max_changes_in_memory:
                            preview_changes.append(
                                CellChange(sheet=sheet_name, cell=cell, old_value="", new_value=value, change_type="inserted")
                            )
                continue

            if right_scan is None:
                # Entire sheet removed
                deleted_cells = len(left_scan.cells)
                summary = SheetSummary(
                    sheet=sheet_name,
                    checksum_left=left_scan.checksum,
                    checksum_right="",
                    inserted_cells=0,
                    deleted_cells=deleted_cells,
                    changed_cells=0,
                    inserted_rows=0,
                    deleted_rows=len(left_scan.rows),
                    inserted_cols=0,
                    deleted_cols=len(left_scan.cols),
                    skipped_as_identical=False,
                )
                sheet_summaries.append(summary)
                for cell, value in left_scan.cells.items():
                    writer.writerow([sheet_name, cell, value, "", "deleted"])
                    if len(preview_changes) < max_changes_in_memory:
                        preview_changes.append(
                            CellChange(sheet=sheet_name, cell=cell, old_value=value, new_value="", change_type="deleted")
                        )
                continue

            if left_scan.checksum == right_scan.checksum:
                sheet_summaries.append(
                    SheetSummary(
                        sheet=sheet_name,
                        checksum_left=left_scan.checksum,
                        checksum_right=right_scan.checksum,
                        inserted_cells=0,
                        deleted_cells=0,
                        changed_cells=0,
                        inserted_rows=0,
                        deleted_rows=0,
                        inserted_cols=0,
                        deleted_cols=0,
                        skipped_as_identical=True,
                    )
                )
                continue

            inserted_cells = 0
            deleted_cells = 0
            changed_cells = 0

            all_cells = sorted(set(left_scan.cells) | set(right_scan.cells))
            for cell in all_cells:
                old_value = left_scan.cells.get(cell, "")
                new_value = right_scan.cells.get(cell, "")
                if old_value == new_value:
                    continue

                if old_value == "":
                    change_type = "inserted"
                    inserted_cells += 1
                elif new_value == "":
                    change_type = "deleted"
                    deleted_cells += 1
                else:
                    change_type = "changed"
                    changed_cells += 1

                writer.writerow([sheet_name, cell, old_value, new_value, change_type])
                if len(preview_changes) < max_changes_in_memory:
                    preview_changes.append(
                        CellChange(
                            sheet=sheet_name,
                            cell=cell,
                            old_value=old_value,
                            new_value=new_value,
                            change_type=change_type,
                        )
                    )

            inserted_rows = len(right_scan.rows - left_scan.rows)
            deleted_rows = len(left_scan.rows - right_scan.rows)
            inserted_cols = len(right_scan.cols - left_scan.cols)
            deleted_cols = len(left_scan.cols - right_scan.cols)

            sheet_summaries.append(
                SheetSummary(
                    sheet=sheet_name,
                    checksum_left=left_scan.checksum,
                    checksum_right=right_scan.checksum,
                    inserted_cells=inserted_cells,
                    deleted_cells=deleted_cells,
                    changed_cells=changed_cells,
                    inserted_rows=inserted_rows,
                    deleted_rows=deleted_rows,
                    inserted_cols=inserted_cols,
                    deleted_cols=deleted_cols,
                    skipped_as_identical=False,
                )
            )

    return ExcelDiffOutput(
        preview_changes=preview_changes,
        sheet_summaries=sheet_summaries,
        all_changes_csv=tmp_csv_path,
    )


def extract_xlsx_to_text_file(
    xlsx_path: str,
    output_path: str,
    on_progress: Optional[ProgressFn] = None,
    is_cancelled: Optional[CancelFn] = None,
) -> None:
    workbook = load_workbook(xlsx_path, data_only=True, read_only=True)
    sheets = workbook.sheetnames

    with open(output_path, "w", encoding="utf-8") as fh:
        for sheet_index, sheet_name in enumerate(sheets, start=1):
            if is_cancelled and is_cancelled():
                workbook.close()
                raise ComparisonCancelled("Excel rendered extraction cancelled")

            sheet = workbook[sheet_name]
            fh.write(f"[[SHEET]] {sheet.title}\n")

            for row_index, row in enumerate(sheet.iter_rows(values_only=True), start=1):
                values = [_normalize_value(value) for value in row]
                while values and values[-1] == "":
                    values.pop()
                if values:
                    fh.write(f"R{row_index}\t" + "\t".join(values) + "\n")

            if on_progress:
                on_progress("indexing", sheet_index, len(sheets))

    workbook.close()
