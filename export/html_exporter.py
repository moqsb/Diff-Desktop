from __future__ import annotations

import html
from pathlib import Path

from diff_match_patch import diff_match_patch

from core.adaptive_diff import segment_row_count
from core.line_accessor import MappedLineAccessor
from core.models import ComparisonResult, DiffSegment

INLINE_DIFF_CHAR_LIMIT = 5000


def _format_bytes(num_bytes: int) -> str:
    units = ["B", "KB", "MB", "GB", "TB"]
    value = float(max(0, num_bytes))
    for unit in units:
        if value < 1024 or unit == units[-1]:
            return f"{value:.2f} {unit}"
        value /= 1024
    return f"{num_bytes} B"


def _row_style(status: str) -> str:
    return f"row-{status}" if status in {"inserted", "deleted", "changed"} else "row-equal"


def _inline_diff_markup(left_text: str, right_text: str, dmp: diff_match_patch) -> tuple[str, str]:
    if not left_text or not right_text:
        return html.escape(left_text), html.escape(right_text)

    if len(left_text) + len(right_text) > INLINE_DIFF_CHAR_LIMIT:
        return html.escape(left_text), html.escape(right_text)

    diffs = dmp.diff_main(left_text, right_text, checklines=False)
    dmp.diff_cleanupSemanticLossless(diffs)

    left_parts: list[str] = []
    right_parts: list[str] = []

    for op, text in diffs:
        escaped = html.escape(text)
        if op == -1:
            left_parts.append(f'<span class="token-del-inline">{escaped}</span>')
        elif op == 1:
            right_parts.append(f'<span class="token-ins-inline">{escaped}</span>')
        else:
            left_parts.append(escaped)
            right_parts.append(escaped)

    return "".join(left_parts), "".join(right_parts)


def _segment_row_text(
    segment: DiffSegment,
    offset: int,
    left_accessor: MappedLineAccessor | None,
    right_accessor: MappedLineAccessor | None,
    dmp: diff_match_patch,
) -> tuple[str, str, str, str, str]:
    if segment.collapsed:
        if segment.status in {"equal", "equal_block"}:
            text = segment.description or f"{segment.left_len} identical lines collapsed"
            left_no = str(segment.left_start + 1) if segment.left_len else ""
            right_no = str(segment.right_start + 1) if segment.right_len else ""
            return left_no, html.escape(text), right_no, html.escape(text), "equal"

        text = segment.description or f"Changed block: {segment.left_len} vs {segment.right_len} lines"
        left_no = str(segment.left_start + 1) if segment.left_len else ""
        right_no = str(segment.right_start + 1) if segment.right_len else ""
        return left_no, html.escape(text), right_no, html.escape(text), "changed"

    if left_accessor is None and right_accessor is None:
        left_no = str(segment.left_start + 1) if segment.left_len else ""
        right_no = str(segment.right_start + 1) if segment.right_len else ""
        left_raw = str(segment.metadata.get("left_text", ""))
        right_raw = str(segment.metadata.get("right_text", ""))
        left_text = html.escape(left_raw)
        right_text = html.escape(right_raw)
        status = segment.status if segment.status in {"inserted", "deleted", "changed"} else "changed"
        if status == "changed":
            left_text, right_text = _inline_diff_markup(left_raw, right_raw, dmp)
        return left_no, left_text, right_no, right_text, status

    if segment.status in {"equal", "equal_block"}:
        left_idx = segment.left_start + offset
        right_idx = segment.right_start + offset
        left_text = html.escape(left_accessor.get_line(left_idx) if left_accessor else "")
        right_text = html.escape(right_accessor.get_line(right_idx) if right_accessor else "")
        return str(left_idx + 1), left_text, str(right_idx + 1), right_text, "equal"

    if segment.status == "inserted":
        right_idx = segment.right_start + offset
        right_text = html.escape(right_accessor.get_line(right_idx) if right_accessor else "")
        return "", "", str(right_idx + 1), f'<span class="token-ins">{right_text}</span>', "inserted"

    if segment.status == "deleted":
        left_idx = segment.left_start + offset
        left_text = html.escape(left_accessor.get_line(left_idx) if left_accessor else "")
        return str(left_idx + 1), f'<span class="token-del">{left_text}</span>', "", "", "deleted"

    left_idx = segment.left_start + offset if offset < segment.left_len else None
    right_idx = segment.right_start + offset if offset < segment.right_len else None

    if left_idx is None:
        right_text = html.escape(right_accessor.get_line(right_idx) if right_accessor else "")
        return "", "", str(right_idx + 1), f'<span class="token-ins">{right_text}</span>', "inserted"
    if right_idx is None:
        left_text = html.escape(left_accessor.get_line(left_idx) if left_accessor else "")
        return str(left_idx + 1), f'<span class="token-del">{left_text}</span>', "", "", "deleted"

    left_raw = left_accessor.get_line(left_idx) if left_accessor else ""
    right_raw = right_accessor.get_line(right_idx) if right_accessor else ""
    left_text, right_text = _inline_diff_markup(left_raw, right_raw, dmp)
    return str(left_idx + 1), left_text, str(right_idx + 1), right_text, "changed"


def export_diff_to_html(result: ComparisonResult, output_path: str, max_rows: int = 300000) -> str:
    destination = Path(output_path)
    left_name = Path(result.left_path).name or result.left_path
    right_name = Path(result.right_path).name or result.right_path

    left_accessor = MappedLineAccessor(result.left_index) if result.left_index and not result.left_index.is_binary else None
    right_accessor = MappedLineAccessor(result.right_index) if result.right_index and not result.right_index.is_binary else None
    dmp = diff_match_patch()
    dmp.Diff_Timeout = 0.15

    try:
        with destination.open("w", encoding="utf-8") as fh:
            fh.write(
                """<!doctype html>
<html>
<head>
  <meta charset=\"utf-8\" />
  <title>Diff Report</title>
  <style>
    :root {
      --bg: #f4f7fb;
      --panel: #ffffff;
      --line: #d3deec;
      --ink: #10243f;
      --soft: #5d6f87;
      --ins-bg: #dcfce7;
      --ins-ink: #166534;
      --del-bg: #fee2e2;
      --del-ink: #991b1b;
      --chg-bg: #fef3c7;
      --chg-ink: #92400e;
      --eq-bg: #f8fafc;
      --eq-ink: #334155;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 18px;
      background:
        radial-gradient(900px 420px at 0% -20%, #dbeafe 0%, rgba(219, 234, 254, 0) 60%),
        radial-gradient(850px 420px at 100% -30%, #dcfce7 0%, rgba(220, 252, 231, 0) 58%),
        var(--bg);
      color: var(--ink);
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Helvetica Neue", sans-serif;
    }
    .frame {
      max-width: 1800px;
      margin: 0 auto;
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 14px;
      box-shadow: 0 8px 28px rgba(16, 36, 63, 0.08);
      overflow: hidden;
    }
    .hero {
      padding: 16px 18px;
      border-bottom: 1px solid var(--line);
      background: linear-gradient(140deg, #ffffff 0%, #f7fbff 100%);
    }
    .title {
      font-size: 28px;
      line-height: 1.1;
      margin: 0;
      font-weight: 800;
      letter-spacing: 0.01em;
    }
    .subtitle {
      margin-top: 6px;
      color: var(--soft);
      font-size: 13px;
    }
    .file-strip {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
      margin-top: 10px;
      font-size: 13px;
      color: #24415f;
      font-weight: 700;
    }
    .arrow {
      color: #5f7390;
      font-weight: 600;
    }
    .chip {
      border: 1px solid #b7c8de;
      background: #f7fafc;
      border-radius: 999px;
      padding: 3px 10px;
      font-size: 12px;
      color: #26415e;
      font-weight: 700;
    }
    .summary-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(160px, 1fr));
      gap: 8px;
      padding: 12px 18px;
      border-bottom: 1px solid var(--line);
      background: #fbfdff;
    }
    .card {
      border: 1px solid var(--line);
      border-radius: 10px;
      padding: 8px 10px;
      background: #ffffff;
    }
    .label {
      font-size: 10px;
      text-transform: uppercase;
      letter-spacing: 0.06em;
      color: var(--soft);
      font-weight: 800;
    }
    .value {
      margin-top: 3px;
      font-size: 13px;
      color: #1c324d;
      font-weight: 700;
    }
    .table-wrap {
      overflow: auto;
      max-height: 78vh;
      border-top: 1px solid var(--line);
    }
    .table-hscroll {
      height: 14px;
      overflow-x: auto;
      overflow-y: hidden;
      border-top: 1px solid var(--line);
      background: #f7fbff;
      cursor: ew-resize;
    }
    .table-hscroll-inner {
      height: 1px;
      min-width: 100%;
    }
    table {
      width: 100%;
      min-width: 1080px;
      border-collapse: collapse;
      table-layout: fixed;
      font-family: "SF Mono", Menlo, Consolas, monospace;
      font-size: 12px;
      line-height: 1.45;
    }
    thead th {
      position: sticky;
      top: 0;
      z-index: 2;
      border-bottom: 1px solid var(--line);
      background: #f7fbff;
      color: #20354f;
      text-align: left;
      padding: 8px 6px;
    }
    td {
      border-bottom: 1px solid #edf3f8;
      padding: 5px 6px;
      vertical-align: top;
      overflow: hidden;
    }
    .status-col { width: 86px; }
    .line-col { width: 70px; color: #5f7390; }
    .code-col { width: calc((100% - 226px) / 2); }
    .status-cell { white-space: nowrap; }
    .line-cell {
      white-space: nowrap;
      color: #5f7390;
      text-align: right;
      font-variant-numeric: tabular-nums;
    }
    .code-cell { padding: 0; }
    .status-pill {
      display: inline-block;
      border-radius: 999px;
      padding: 2px 8px;
      font-size: 10px;
      font-weight: 800;
      letter-spacing: 0.02em;
      border: 1px solid transparent;
      text-transform: uppercase;
    }
    .status-equal { background: var(--eq-bg); color: var(--eq-ink); border-color: #dbe3ef; }
    .status-inserted { background: var(--ins-bg); color: var(--ins-ink); border-color: #86efac; }
    .status-deleted { background: var(--del-bg); color: var(--del-ink); border-color: #fca5a5; }
    .status-changed { background: var(--chg-bg); color: var(--chg-ink); border-color: #fcd34d; }
    tr.row-inserted { background: #f0fdf4; }
    tr.row-deleted { background: #fef2f2; }
    tr.row-changed { background: #fffbeb; }
    pre {
      margin: 0;
      white-space: pre-wrap;
      word-break: break-word;
      overflow-wrap: anywhere;
      max-width: 100%;
      line-height: 1.45;
      padding: 5px 6px;
    }
    .token-ins { background: #bbf7d0; color: #14532d; }
    .token-del { background: #fecaca; color: #7f1d1d; text-decoration: line-through; }
    .token-ins-inline { background: #86efac; color: #14532d; }
    .token-del-inline { background: #fca5a5; color: #7f1d1d; text-decoration: line-through; }
    .truncated {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      color: #92400e;
      background: #fffbeb;
      border: 1px solid #fcd34d;
      border-radius: 8px;
      padding: 8px;
      margin: 8px;
      display: inline-block;
    }
  </style>
</head>
<body>
"""
            )
            fh.write('<div class="frame">\n')
            fh.write('<div class="hero">\n')
            fh.write("<h1 class=\"title\">Diff Report</h1>\n")
            fh.write(
                f"<div class=\"subtitle\">Mode: {html.escape(result.comparison_kind)} ({html.escape(result.display_mode)})</div>\n"
            )
            fh.write(
                "".join(
                    [
                        '<div class="file-strip">',
                        f"<span class=\"chip\">{html.escape(left_name)}</span>",
                        '<span class="arrow">vs</span>',
                        f"<span class=\"chip\">{html.escape(right_name)}</span>",
                        "</div>\n",
                    ]
                )
            )
            fh.write("</div>\n")
            fh.write('<div class="summary-grid">\n')
            fh.write(f'<div class="card"><div class="label">Inserted</div><div class="value">{result.summary.inserted}</div></div>\n')
            fh.write(f'<div class="card"><div class="label">Deleted</div><div class="value">{result.summary.deleted}</div></div>\n')
            fh.write(f'<div class="card"><div class="label">Changed</div><div class="value">{result.summary.changed}</div></div>\n')
            fh.write(f'<div class="card"><div class="label">Unchanged</div><div class="value">{result.summary.unchanged}</div></div>\n')
            fh.write(f'<div class="card"><div class="label">Duration</div><div class="value">{result.stats.duration_ms:.2f} ms</div></div>\n')
            fh.write(
                f'<div class="card"><div class="label">Input Size</div><div class="value">{_format_bytes(result.stats.left_size_bytes)} vs {_format_bytes(result.stats.right_size_bytes)}</div></div>\n'
            )
            fh.write(f'<div class="card"><div class="label">Profile</div><div class="value">{html.escape(result.stats.profile_used)}</div></div>\n')
            fh.write(
                f'<div class="card"><div class="label">Cache</div><div class="value">{result.stats.cache_hits} hit / {result.stats.cache_misses} miss</div></div>\n'
            )
            fh.write("</div>\n")

            fh.write('<div class="table-wrap" id="table-wrap">\n')
            fh.write(
                "".join(
                    [
                        '<table id="report-table"><thead><tr>',
                        '<th class="status-col">Status</th>',
                        '<th class="line-col">L#</th>',
                        '<th class="code-col">Left</th>',
                        '<th class="line-col">R#</th>',
                        '<th class="code-col">Right</th>',
                        "</tr></thead><tbody>\n",
                    ]
                )
            )

            written = 0
            for segment in result.segments:
                count = segment_row_count(segment)
                for offset in range(count):
                    if written >= max_rows:
                        fh.write('<tr><td colspan="5"><span class="truncated">Output truncated for safety. Increase max_rows to export everything.</span></td></tr>\n')
                        break

                    left_no, left_text, right_no, right_text, status = _segment_row_text(
                        segment,
                        offset,
                        left_accessor,
                        right_accessor,
                        dmp,
                    )
                    status_label = status if status in {"equal", "inserted", "deleted", "changed"} else "changed"
                    fh.write(
                        "".join(
                            [
                                f'<tr class="{_row_style(status)}">',
                                f'<td class="status-cell"><span class="status-pill status-{status_label}">{status_label}</span></td>',
                                f'<td class="line-cell">{left_no}</td>',
                                f'<td class="code-cell"><pre>{left_text}</pre></td>',
                                f'<td class="line-cell">{right_no}</td>',
                                f'<td class="code-cell"><pre>{right_text}</pre></td>',
                                "</tr>\n",
                            ]
                        )
                    )
                    written += 1

                if written >= max_rows:
                    break

            fh.write("</tbody></table>\n")
            fh.write("</div>\n")
            fh.write('<div class="table-hscroll" id="table-hscroll"><div class="table-hscroll-inner" id="table-hscroll-inner"></div></div>\n')
            fh.write("</div>\n")
            fh.write(
                """<script>
(() => {
  const wrap = document.getElementById('table-wrap');
  const table = document.getElementById('report-table');
  const hscroll = document.getElementById('table-hscroll');
  const inner = document.getElementById('table-hscroll-inner');
  if (!wrap || !table || !hscroll || !inner) return;

  let syncingFromWrap = false;
  let syncingFromBar = false;

  const refresh = () => {
    const width = Math.max(table.scrollWidth, wrap.clientWidth);
    inner.style.width = `${width}px`;
    if (!syncingFromBar) {
      syncingFromWrap = true;
      hscroll.scrollLeft = wrap.scrollLeft;
      syncingFromWrap = false;
    }
  };

  wrap.addEventListener('scroll', () => {
    if (syncingFromBar) return;
    syncingFromWrap = true;
    hscroll.scrollLeft = wrap.scrollLeft;
    syncingFromWrap = false;
  });

  hscroll.addEventListener('scroll', () => {
    if (syncingFromWrap) return;
    syncingFromBar = true;
    wrap.scrollLeft = hscroll.scrollLeft;
    syncingFromBar = false;
  });

  window.addEventListener('resize', refresh);
  refresh();
})();
</script>
"""
            )
            fh.write("</body></html>\n")
    finally:
        if left_accessor:
            left_accessor.close()
        if right_accessor:
            right_accessor.close()

    return str(destination)
