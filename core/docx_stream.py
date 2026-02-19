from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Callable, Optional
from zipfile import ZipFile

from .errors import ComparisonCancelled

ProgressFn = Callable[[str, int, int], None]
CancelFn = Callable[[], bool]

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _paragraph_record(paragraph_elem: ET.Element) -> str:
    style = ""
    heading = ""
    has_bold = False
    has_italic = False
    text_parts: list[str] = []

    ppr = paragraph_elem.find(f"{W_NS}pPr")
    if ppr is not None:
        pstyle = ppr.find(f"{W_NS}pStyle")
        if pstyle is not None:
            style = pstyle.attrib.get(f"{W_NS}val", "")
            if style.lower().startswith("heading"):
                heading = style

    for run in paragraph_elem.findall(f"{W_NS}r"):
        rpr = run.find(f"{W_NS}rPr")
        if rpr is not None:
            if rpr.find(f"{W_NS}b") is not None:
                has_bold = True
            if rpr.find(f"{W_NS}i") is not None:
                has_italic = True

        for text_node in run.findall(f"{W_NS}t"):
            if text_node.text:
                text_parts.append(text_node.text)

    text = "".join(text_parts).replace("\r", "").replace("\n", " ")
    return f"P|heading={heading}|style={style}|bold={int(has_bold)}|italic={int(has_italic)}|text={text}"


def _table_row_record(row_elem: ET.Element, table_idx: int, row_idx: int) -> str:
    cells: list[str] = []
    for cell in row_elem.findall(f"{W_NS}tc"):
        texts = [t.text or "" for t in cell.findall(f".//{W_NS}t")]
        value = " ".join(part.strip() for part in texts if part).strip()
        cells.append(value)
    return f"T|table={table_idx}|row={row_idx}|cells={' | '.join(cells)}"


def extract_docx_to_text_file(
    docx_path: str,
    output_path: str,
    on_progress: Optional[ProgressFn] = None,
    is_cancelled: Optional[CancelFn] = None,
) -> dict[str, int]:
    docx = Path(docx_path)
    out = Path(output_path)

    paragraph_count = 0
    table_rows = 0
    heading_count = 0

    with ZipFile(docx, "r") as archive:
        info = archive.getinfo("word/document.xml")
        total = info.file_size

        with archive.open("word/document.xml", "r") as xml_stream, out.open("w", encoding="utf-8") as fh:
            context = ET.iterparse(xml_stream, events=("start", "end"))

            stack: list[str] = []
            table_index = 0
            table_row_index = 0

            for event, elem in context:
                if is_cancelled and is_cancelled():
                    raise ComparisonCancelled("DOCX extraction cancelled")

                if event == "start":
                    stack.append(elem.tag)
                    if elem.tag == f"{W_NS}tbl":
                        table_index += 1
                        table_row_index = 0
                    continue

                # end event
                clear_elem = False
                if elem.tag == f"{W_NS}p" and f"{W_NS}tbl" not in stack[:-1]:
                    record = _paragraph_record(elem)
                    fh.write(record + "\n")
                    paragraph_count += 1
                    if "|heading=" in record and "|heading=|" not in record:
                        heading_count += 1
                    clear_elem = True
                elif elem.tag == f"{W_NS}tr":
                    table_row_index += 1
                    record = _table_row_record(elem, table_index, table_row_index)
                    fh.write(record + "\n")
                    table_rows += 1
                    clear_elem = True

                if stack:
                    stack.pop()
                if clear_elem or elem.tag in {f"{W_NS}tbl", f"{W_NS}body"}:
                    elem.clear()

                if on_progress:
                    try:
                        pos = xml_stream.tell()
                    except Exception:
                        pos = total
                    on_progress("indexing", int(min(pos, total)), int(total))

    return {
        "paragraphs": paragraph_count,
        "table_rows": table_rows,
        "headings": heading_count,
    }
