from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import Optional

from core.models import CellChange

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
_CHANGE_TYPE_AR = {
    "inserted": "مضاف",
    "deleted": "محذوف",
    "changed": "متغير",
    "updated": "متغير",
    "modified": "متغير",
    "added": "مضاف",
    "removed": "محذوف",
}


def _column_letters_to_index(column_letters: str) -> int:
    value = 0
    for char in column_letters.upper():
        if not ("A" <= char <= "Z"):
            return 0
        value = value * 26 + (ord(char) - ord("A") + 1)
    return value


def _parse_cell_ref(cell_ref: str) -> tuple[int, str, int]:
    match = _CELL_REF_RE.match((cell_ref or "").strip())
    if not match:
        return 0, "", 0
    column_letters = match.group(1).upper()
    row_number = int(match.group(2))
    column_index = _column_letters_to_index(column_letters)
    return row_number, column_letters, column_index


def _normalize_csv_value(value: object) -> str:
    text = "" if value is None else str(value)
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x00", "")
    stripped = text.lstrip()
    if stripped.startswith(("=", "+", "@", "\t")):
        return "'" + text
    return text


def _iter_source_changes(source_csv_path: str) -> list[CellChange]:
    rows: list[CellChange] = []
    with Path(source_csv_path).open("r", newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            rows.append(
                CellChange(
                    sheet=str(row.get("sheet", "")),
                    cell=str(row.get("cell", "")),
                    old_value=str(row.get("old_value", "")),
                    new_value=str(row.get("new_value", "")),
                    change_type=str(row.get("change_type", "")),
                )
            )
    return rows


def _normalize_change_type(change_type: str) -> str:
    raw = str(change_type or "").strip()
    if not raw:
        return "changed"
    lowered = raw.lower()
    if lowered in _CHANGE_TYPE_AR:
        if lowered == "added":
            return "inserted"
        if lowered == "removed":
            return "deleted"
        if lowered in {"updated", "modified"}:
            return "changed"
        return lowered
    return lowered


def _change_type_ar(change_type: str) -> str:
    return _CHANGE_TYPE_AR.get(change_type, "متغير")


def _short_text(value: str, limit: int = 120) -> str:
    if len(value) <= limit:
        return value
    return value[: limit - 1] + "…"


def _build_change_summary(
    sheet: str,
    cell: str,
    change_type: str,
    old_value: str,
    new_value: str,
) -> str:
    if change_type == "inserted":
        return f"{sheet}!{cell}: inserted '{_short_text(new_value)}'"
    if change_type == "deleted":
        return f"{sheet}!{cell}: deleted '{_short_text(old_value)}'"
    return f"{sheet}!{cell}: '{_short_text(old_value)}' -> '{_short_text(new_value)}'"


def export_excel_changes_to_csv(
    changes: list[CellChange],
    output_path: str,
    source_csv_path: Optional[str] = None,
) -> str:
    destination = Path(output_path)

    source_rows: list[CellChange]
    if source_csv_path and Path(source_csv_path).exists():
        source_rows = _iter_source_changes(source_csv_path)
    else:
        source_rows = list(changes)

    prepared_rows: list[tuple[tuple[str, int, int, str], list[object]]] = []
    for change in source_rows:
        row_number, column_letter, column_index = _parse_cell_ref(change.cell)
        normalized_type = _normalize_change_type(change.change_type)
        old_value = str(change.old_value or "")
        new_value = str(change.new_value or "")
        old_len = len(old_value)
        new_len = len(new_value)
        summary = _build_change_summary(
            sheet=str(change.sheet or ""),
            cell=str(change.cell or ""),
            change_type=normalized_type,
            old_value=old_value,
            new_value=new_value,
        )

        sort_key = (
            str(change.sheet or "").casefold(),
            row_number if row_number > 0 else 10**9,
            column_index if column_index > 0 else 10**9,
            str(change.cell or "").casefold(),
        )
        prepared_rows.append(
            (
                sort_key,
                [
                    _normalize_csv_value(change.sheet),
                    _normalize_csv_value(change.cell),
                    row_number,
                    column_letter,
                    column_index,
                    _normalize_csv_value(normalized_type),
                    _normalize_csv_value(old_value),
                    _normalize_csv_value(new_value),
                    _normalize_csv_value(_change_type_ar(normalized_type)),
                    old_len,
                    new_len,
                    new_len - old_len,
                    "yes" if old_value != new_value else "no",
                    _normalize_csv_value(summary),
                ],
            )
        )

    prepared_rows.sort(key=lambda item: item[0])

    with destination.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh, quoting=csv.QUOTE_MINIMAL)
        writer.writerow(
            [
                "sheet",
                "cell",
                "row_number",
                "column_letter",
                "column_index",
                "change_type",
                "old_value",
                "new_value",
                "change_type_ar",
                "old_length",
                "new_length",
                "char_delta",
                "value_changed",
                "change_summary",
            ]
        )
        for _, row in prepared_rows:
            writer.writerow(row)
    return str(destination)
