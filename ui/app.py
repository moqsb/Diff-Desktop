from __future__ import annotations

import asyncio
import html as html_lib
import json
import os
import socket
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

import webview
from fastapi import HTTPException
from nicegui import app, ui

from core import deserialize_result
from core.models import DiffOptions
from export import export_diff_to_excel, export_diff_to_html, export_excel_changes_to_csv
from ui.state import ResultStore
from workers import WorkerManager

EXECUTOR = ThreadPoolExecutor(max_workers=max(4, (os.cpu_count() or 4)))
RESULT_STORE = ResultStore()
WORKER_MANAGER = WorkerManager()
# Shared handoff so the client can detect the most recent completed compare session.
LATEST_SESSION: dict[str, str] = {"id": ""}
DIALOG_STATE: dict[str, str] = {"last_dir": os.path.expanduser("~")}


def _dialog_directory() -> str:
    directory = str(DIALOG_STATE.get("last_dir", "")).strip()
    return directory if directory and os.path.isdir(directory) else ""


def _remember_dialog_path(path: str) -> None:
    if not path:
        return
    directory = os.path.dirname(os.path.abspath(path))
    if directory and os.path.isdir(directory):
        DIALOG_STATE["last_dir"] = directory


def _native_file_types(filetypes: list[tuple[str, str]]) -> tuple[str, ...]:
    # pywebview expects "Label(*.ext;*.ext2)" without a space before "(".
    return tuple(f"{label}({pattern})" for label, pattern in filetypes)


def _format_bytes(num_bytes: int) -> str:
    units = ["B", "KB", "MB", "GB", "TB"]
    value = float(max(0, num_bytes))
    for unit in units:
        if value < 1024 or unit == units[-1]:
            return f"{value:.2f} {unit}"
        value /= 1024
    return f"{num_bytes} B"


def _fallback_open_file_dialog() -> str:
    if sys.platform == "darwin":
        script = [
            "osascript",
            "-e",
            "activate",
            "-e",
            'set theFile to choose file with prompt "Select file"',
            "-e",
            "POSIX path of theFile",
        ]
        completed = subprocess.run(script, capture_output=True, text=True, check=False)
        if completed.returncode == 0:
            return completed.stdout.strip()
        return ""

    if sys.platform.startswith("win"):
        command = (
            "Add-Type -AssemblyName System.Windows.Forms; "
            "$dialog = New-Object System.Windows.Forms.OpenFileDialog; "
            "$dialog.Filter = 'Supported files|*.txt;*.log;*.docx;*.xlsx;*.csv;*.json;*.xml;*.md|All files|*.*'; "
            "$dialog.Multiselect = $false; "
            "if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { "
            "Write-Output $dialog.FileName }"
        )
        completed = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", command],
            capture_output=True,
            text=True,
            check=False,
        )
        if completed.returncode == 0:
            return completed.stdout.strip()
        return ""

    return ""


def _fallback_save_file_dialog(default_extension: str) -> str:
    if sys.platform == "darwin":
        script = [
            "osascript",
            "-e",
            "activate",
            "-e",
            'set theFile to choose file name with prompt "Export"',
            "-e",
            "POSIX path of theFile",
        ]
        completed = subprocess.run(script, capture_output=True, text=True, check=False)
        if completed.returncode == 0:
            path = completed.stdout.strip()
            if default_extension and not os.path.splitext(path)[1]:
                path += default_extension
            return path
        return ""

    if sys.platform.startswith("win"):
        ext = default_extension.lstrip(".")
        command = (
            "Add-Type -AssemblyName System.Windows.Forms; "
            "$dialog = New-Object System.Windows.Forms.SaveFileDialog; "
            f"$dialog.DefaultExt = '{ext}'; "
            "$dialog.AddExtension = $true; "
            "$dialog.Filter = 'All files|*.*'; "
            "if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { "
            "Write-Output $dialog.FileName }"
        )
        completed = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", command],
            capture_output=True,
            text=True,
            check=False,
        )
        if completed.returncode == 0:
            path = completed.stdout.strip()
            if default_extension and not os.path.splitext(path)[1]:
                path += default_extension
            return path
        return ""

    return ""


async def _pick_open_file() -> str:
    loop = asyncio.get_running_loop()
    window = app.native.main_window
    if window is not None:
        try:
            native_file_types = _native_file_types(
                [
                    ("Supported files", "*.txt;*.log;*.docx;*.xlsx;*.csv;*.json;*.xml;*.md"),
                    ("All files", "*.*"),
                ]
            )
            paths = await window.create_file_dialog(
                dialog_type=webview.OPEN_DIALOG,
                directory=_dialog_directory(),
                allow_multiple=False,
                file_types=native_file_types,
            )
            if paths:
                selected = str(paths[0])
                _remember_dialog_path(selected)
                return selected
        except Exception:
            pass

    selected = await loop.run_in_executor(EXECUTOR, _fallback_open_file_dialog)
    _remember_dialog_path(selected)
    return selected


async def _pick_save_file(default_extension: str, filetypes: list[tuple[str, str]]) -> str:
    loop = asyncio.get_running_loop()
    window = app.native.main_window
    if window is not None:
        try:
            native_file_types = _native_file_types(filetypes)
            paths = await window.create_file_dialog(
                dialog_type=webview.SAVE_DIALOG,
                directory=_dialog_directory(),
                save_filename=f"export{default_extension}",
                file_types=native_file_types,
            )
            if paths:
                path = str(paths[0])
                if default_extension and not os.path.splitext(path)[1]:
                    path += default_extension
                _remember_dialog_path(path)
                return path
        except Exception:
            pass

    path = await loop.run_in_executor(EXECUTOR, lambda: _fallback_save_file_dialog(default_extension))
    _remember_dialog_path(path)
    return path


def _is_port_available(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            sock.bind((host, port))
            return True
        except OSError:
            return False


def _resolve_port(host: str) -> int:
    raw = os.environ.get("DIFF_DESKTOP_PORT", "8188").strip()
    try:
        preferred = int(raw)
    except ValueError:
        preferred = 8188

    if 0 < preferred < 65536 and _is_port_available(host, preferred):
        return preferred

    for candidate in range(max(1024, preferred + 1), 65536):
        if _is_port_available(host, candidate):
            return candidate

    raise RuntimeError("No available localhost port found")


@app.get("/api/results/{session_id}/meta")
def api_result_meta(session_id: str) -> dict:
    try:
        return RESULT_STORE.get_meta(session_id)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail="Result session not found") from exc


@app.get("/api/results/{session_id}/rows")
def api_result_rows(session_id: str, start: int = 0, limit: int = 400) -> dict:
    try:
        rows, total = RESULT_STORE.get_rows(session_id, start=start, limit=limit)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail="Result session not found") from exc

    return {
        "total": total,
        "start": start,
        "rows": rows,
    }


@app.post("/api/results/{session_id}/refine/{segment_id}")
def api_refine_segment(session_id: str, segment_id: int) -> dict:
    try:
        updated = RESULT_STORE.refine_segment(session_id, segment_id)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail="Result session not found") from exc
    return {"ok": bool(updated)}


@app.get("/api/session/current")
def api_current_session() -> dict:
    return {"session_id": LATEST_SESSION.get("id", "")}


@ui.page("/")
def build_page() -> None:
    ui.add_head_html(
        """
<style>
  @import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;600;700;800&family=IBM+Plex+Sans+Arabic:wght@400;500;700&family=JetBrains+Mono:wght@500;700&display=swap');
  :root {
      --bg-a: #f2f6fb;
      --bg-b: #e7eef7;
      --panel: #ffffff;
      --panel-alt: #f7fafc;
      --line: #d5deea;
      --ink: #0f223d;
      --ink-soft: #526581;
      --font-ui: "Manrope", "Avenir Next", "Segoe UI", sans-serif;
      --font-ui-rtl: "IBM Plex Sans Arabic", "Noto Sans Arabic", "Geeza Pro", "Tahoma", sans-serif;
      --font-mono: "JetBrains Mono", "SF Mono", Menlo, Consolas, monospace;
  }
  body.body--dark {
      --bg-a: #0b1320;
      --bg-b: #101a2a;
      --panel: #121d2d;
      --panel-alt: #172335;
      --line: #2a3a52;
      --ink: #dbe7f5;
      --ink-soft: #9bb0c8;
  }
  html, body, #q-app { min-height: 100%; overflow: auto; }
  body {
      background:
          radial-gradient(900px 500px at 10% -15%, #dbeafe 0%, rgba(219, 234, 254, 0) 58%),
          radial-gradient(900px 500px at 90% -25%, #dcfce7 0%, rgba(220, 252, 231, 0) 55%),
          linear-gradient(180deg, var(--bg-a) 0%, var(--bg-b) 100%);
      color: var(--ink);
      font-family: var(--font-ui);
  }
  body.body--dark {
      background:
          radial-gradient(900px 500px at 10% -15%, #1e293b 0%, rgba(30, 41, 59, 0) 58%),
          radial-gradient(900px 500px at 90% -25%, #0f2c33 0%, rgba(15, 44, 51, 0) 55%),
          linear-gradient(180deg, var(--bg-a) 0%, var(--bg-b) 100%);
  }
  body.rtl-mode {
      direction: rtl;
      font-family: var(--font-ui-rtl);
  }
  .q-btn,
  .q-field,
  .q-checkbox,
  .q-toggle,
  .q-menu,
  .q-item,
  .q-notification {
      font-family: inherit;
  }
  .app-shell {
      gap: 12px;
      min-height: 100vh;
      min-width: 1380px;
      overflow: visible;
  }
  .app-top {
      background: linear-gradient(130deg, #ffffff 0%, #f5fbff 100%);
      border: 1px solid var(--line);
      border-radius: 16px;
      box-shadow: 0 12px 30px rgba(15, 34, 61, 0.08);
      animation: rise 240ms ease-out both;
  }
  body.body--dark .app-top {
      background: linear-gradient(130deg, #132137 0%, #182b44 100%);
      border-color: #334760;
  }
  .app-title {
      font-size: 34px;
      line-height: 1.1;
      font-weight: 800;
      color: #0d2a4a;
      letter-spacing: 0.01em;
  }
  body.body--dark .app-title { color: #ecf4ff; }
  .app-sub {
      margin-top: 4px;
      color: var(--ink-soft);
      font-size: 14px;
      max-width: 840px;
  }
  body.body--dark .app-sub { color: #b6c8df; }
  .app-tools {
      border: 1px solid var(--line);
      border-radius: 10px;
      background: var(--panel-alt);
      padding: 8px 10px;
      gap: 14px;
  }
  body.body--dark .app-tools {
      background: #1a2b42;
      border-color: #334760;
  }
  .app-tool {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      color: #1f334d;
      font-size: 12px;
      font-weight: 700;
  }
  body.body--dark .app-tool { color: var(--ink); }
  body.rtl-mode .app-sub,
  body.rtl-mode .panel-title,
  body.rtl-mode .status-overview-label,
  body.rtl-mode .status-overview-value,
  body.rtl-mode .status-key,
  body.rtl-mode .status-value {
      text-align: right;
  }
  body.rtl-mode .compare-host,
  body.rtl-mode .diff-root,
  body.rtl-mode .fallback-overlay {
      direction: ltr;
  }
  .main-grid {
      display: grid;
      grid-template-columns: minmax(320px, 430px) minmax(0, 1fr);
      gap: 12px;
      align-items: start;
      flex: 1;
      min-height: 0;
      overflow: visible;
  }
  .left-stack {
      display: grid;
      gap: 12px;
      min-height: 0;
      overflow: visible;
      padding-right: 4px;
  }
  .right-stack {
      display: grid;
      gap: 12px;
      min-height: 0;
      overflow: visible;
      grid-template-rows: auto auto;
  }
  .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 14px;
      box-shadow: 0 8px 22px rgba(15, 34, 61, 0.06);
      animation: rise 220ms ease-out both;
  }
  body.body--dark .panel,
  body.body--dark .app-top {
      box-shadow: 0 10px 26px rgba(2, 6, 23, 0.45);
  }
  .panel-title {
      color: #0f2745;
      font-weight: 700;
      font-size: 15px;
      text-transform: none;
      letter-spacing: 0.01em;
  }
  body.body--dark .panel-title { color: var(--ink); }
  .status-panel {
      background: linear-gradient(180deg, #ffffff 0%, #f6faff 100%);
      border-color: #c7d6ea;
  }
  .status-overview {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px;
  }
  .status-overview-card {
      border: 1px solid #c7d6ea;
      border-radius: 12px;
      background: #ffffff;
      padding: 10px 12px;
      min-height: 82px;
  }
  .status-overview-label {
      color: #5d6f87;
      font-size: 10px;
      font-weight: 800;
      letter-spacing: 0.07em;
      text-transform: uppercase;
  }
  .status-overview-value {
      margin-top: 6px;
      color: #0f223d;
      font-size: 13px;
      font-weight: 800;
      line-height: 1.45;
      word-break: break-word;
  }
  .status-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(160px, 1fr));
      gap: 10px;
  }
  .status-tile {
      background: #eef4fb;
      border: 1px solid #c7d6ea;
      border-radius: 10px;
      padding: 10px 12px;
  }
  .status-key {
      color: #49607c;
      font-size: 10px;
      font-weight: 800;
      letter-spacing: 0.07em;
      text-transform: uppercase;
  }
  .status-value {
      margin-top: 4px;
      color: #0f223d;
      font-size: 13px;
      font-weight: 800;
      line-height: 1.35;
      word-break: break-word;
  }
  body.body--dark .status-panel {
      background: linear-gradient(180deg, #111d2d 0%, #132134 100%);
      border-color: #334760;
  }
  body.body--dark .status-overview-card {
      background: #172537;
      border-color: #334760;
  }
  body.body--dark .status-overview-label,
  body.body--dark .status-key {
      color: #9bb0c8;
  }
  body.body--dark .status-overview-value,
  body.body--dark .status-value {
      color: #e6f0ff;
  }
  body.body--dark .status-tile {
      background: #1a2a3f;
      border-color: #334760;
  }
  .status-textarea .q-field__control {
      background: #ffffff;
      border-radius: 10px;
      border: 1px solid #c7d6ea;
      min-height: 92px;
  }
  .status-textarea .q-field__native,
  .status-textarea textarea {
      color: #0f223d;
      font-weight: 700;
      line-height: 1.45;
  }
  body.body--dark .status-textarea .q-field__control {
      background: #172537;
      border-color: #334760;
  }
  body.body--dark .status-textarea .q-field__native,
  body.body--dark .status-textarea textarea {
      color: #e6f0ff;
  }
  .legend { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 8px; }
  .legend-item {
      padding: 3px 10px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 700;
      border: 1px solid transparent;
  }
  .legend-equal { background: #eef3fa; border-color: #bfd0e6; color: #243b57; }
  .legend-ins { background: #d8f7e0; border-color: #59cb80; color: #0f5a2f; }
  .legend-del { background: #ffe1e1; border-color: #f08989; color: #8f1f1f; }
  .legend-chg { background: #ffeec8; border-color: #f4bd52; color: #8a4f00; }
  body.body--dark .legend-equal { background: #1a2b42; border-color: #3b5677; color: #d9e6f7; }
  body.body--dark .legend-ins { background: #123a29; border-color: #2d8b56; color: #baf7cf; }
  body.body--dark .legend-del { background: #3d1a22; border-color: #a84a5a; color: #ffd2d9; }
  body.body--dark .legend-chg { background: #3f2e14; border-color: #b7862e; color: #ffe7ba; }
  .diff-root {
      --excel-cell-width: 150px;
      border: 1px solid #c8d4e5;
      border-radius: 12px;
      overflow: hidden;
      background: #ffffff;
      height: 100%;
      max-width: 100%;
      display: flex;
      flex-direction: column;
  }
  body.body--dark .diff-root,
  body.body--dark .fallback-overlay,
  body.body--dark .fb-pane,
  body.body--dark .diff-scroll {
      background: #101827;
      border-color: #3b4f6b;
      color: #ecf4ff;
  }
  body.body--dark .fb-pane-head,
  body.body--dark .fb-head,
  body.body--dark .fb-table th,
  body.body--dark .excel-cols,
  body.body--dark .diff-hscroll {
      background: #1a2a40;
      color: #ecf4ff;
      border-color: #3b4f6b;
  }
  .diff-empty {
      min-height: 220px;
      display: grid;
      place-items: center;
      color: #64748b;
      font-weight: 650;
  }
  body.body--dark .diff-empty { color: #b7c9df; }
  .excel-cols {
      height: 28px;
      border-bottom: 1px solid #dbe3ef;
      background: #f8fafc;
      overflow: hidden;
      position: relative;
      flex: 0 0 auto;
  }
  .excel-cols.hidden { display: none; }
  .excel-cols-inner {
      position: relative;
      min-width: 100%;
      height: 100%;
      will-change: transform;
  }
  .excel-cols-row {
      position: absolute;
      top: 0;
      left: 0;
      height: 100%;
      width: calc(var(--side-width) * 2);
      display: grid;
      grid-template-columns: var(--side-width) var(--side-width);
  }
  .excel-col-side {
      display: grid;
      grid-template-columns: 72px minmax(0, 1fr);
      overflow: hidden;
  }
  .excel-col-side:first-child { border-right: 1px solid #dbe3ef; }
  .excel-col-lno {
      display: grid;
      place-items: center end;
      padding-right: 8px;
      font-size: 10px;
      font-weight: 800;
      color: #64748b;
      background: #f1f5f9;
      border-right: 1px solid #e2e8f0;
      user-select: none;
  }
  .excel-col-cells {
      display: flex;
      align-items: center;
      gap: 4px;
      min-width: 0;
      overflow: hidden;
      padding: 0 4px;
  }
  .excel-col-chip {
      flex: 0 0 var(--excel-cell-width);
      width: var(--excel-cell-width);
      height: 18px;
      border: 1px solid #cbd5e1;
      border-radius: 4px;
      background: #ffffff;
      color: #334155;
      font-size: 10px;
      font-weight: 800;
      line-height: 18px;
      text-align: center;
      user-select: none;
  }
  body.body--dark .excel-col-side:first-child { border-right-color: #3b4f6b; }
  body.body--dark .excel-col-lno {
      color: #b7c9df;
      background: #24364f;
      border-right-color: #3b4f6b;
  }
  body.body--dark .excel-col-chip {
      border-color: #465e7e;
      background: #16263a;
      color: #d7e6f8;
  }
  .diff-scroll {
      position: relative;
      width: 100%;
      height: auto;
      flex: 1 1 auto;
      min-height: 0;
      overflow: auto;
      max-width: 100%;
      touch-action: pan-x pan-y;
      -webkit-overflow-scrolling: touch;
      overscroll-behavior: contain;
      background: #ffffff;
      font-family: var(--font-mono);
      font-size: 12px;
      line-height: 24px;
  }
  .diff-hscroll {
      height: 14px;
      overflow-x: auto;
      overflow-y: hidden;
      border-top: 1px solid #dbe3ef;
      background: #f8fafc;
      cursor: ew-resize;
  }
  .diff-hscroll-inner {
      height: 1px;
      min-width: 100%;
  }
  .diff-spacer { position: relative; min-width: 100%; }
  .diff-viewport { position: absolute; top: 0; left: 0; min-width: 100%; }
  .dv-row {
      position: absolute;
      left: 0;
      height: 24px;
      width: calc(var(--side-width) * 2);
      display: grid;
      grid-template-columns: var(--side-width) var(--side-width);
      border-bottom: 1px solid #eff4f9;
  }
  .dv-side {
      display: grid;
      grid-template-columns: 72px minmax(0, 1fr);
      overflow: hidden;
  }
  .dv-side:first-child { border-right: 1px solid #dbe3ef; }
  .dv-lno {
      background: #f8fafc;
      color: #64748b;
      text-align: right;
      padding: 0 8px;
      border-right: 1px solid #e2e8f0;
      user-select: none;
  }
  .dv-text {
      white-space: pre;
      overflow: hidden;
      text-overflow: clip;
      padding: 0 8px;
      color: #10243f;
      font-weight: 700;
  }
  .dv-text.excel-mode { padding: 0 4px; }
  .dv-excel-row {
      height: 24px;
      display: flex;
      align-items: center;
      gap: 4px;
      min-width: 0;
      overflow: hidden;
  }
  .dv-excel-rnum {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      flex: 0 0 auto;
      min-width: 38px;
      height: 18px;
      border: 1px solid #c9d7ea;
      border-radius: 4px;
      background: #eff6ff;
      color: #1e3a5f;
      font-size: 10px;
      font-weight: 700;
      line-height: 1;
      padding: 0 6px;
  }
  .dv-excel-cell {
      display: inline-flex;
      align-items: center;
      min-width: 0;
      width: var(--excel-cell-width);
      min-width: var(--excel-cell-width);
      max-width: var(--excel-cell-width);
      height: 18px;
      border: 1px solid #d8e2ef;
      border-radius: 4px;
      background: #ffffff;
      overflow: hidden;
      flex: 0 0 var(--excel-cell-width);
  }
  .dv-excel-col {
      flex: 0 0 auto;
      background: #f8fafc;
      color: #334155;
      border-right: 1px solid #e2e8f0;
      font-size: 10px;
      font-weight: 700;
      padding: 0 5px;
      line-height: 18px;
  }
  .dv-excel-val {
      flex: 1 1 auto;
      min-width: 0;
      padding: 0 6px;
      color: #0f172a;
      font-size: 11px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      line-height: 18px;
  }
  .dv-excel-more {
      flex: 0 0 auto;
      font-size: 10px;
      color: #64748b;
      font-weight: 700;
      padding: 0 4px;
  }
  .dv-sheet-badge {
      display: inline-flex;
      align-items: center;
      max-width: 100%;
      height: 18px;
      border: 1px solid #bfdbfe;
      border-radius: 999px;
      background: #eff6ff;
      color: #1e3a8a;
      font-size: 10px;
      font-weight: 700;
      padding: 0 8px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
  }
  .dv-excel-empty {
      color: #94a3b8;
      font-size: 11px;
      font-style: italic;
      white-space: nowrap;
  }
  .dv-refine {
      margin-left: 8px;
      font-size: 10px;
      border: 1px solid #cbd5e1;
      background: #f8fafc;
      color: #334155;
      border-radius: 4px;
      padding: 0 4px;
      cursor: pointer;
  }
  .status-equal { background: #ffffff; }
  .status-inserted { background: #e9faee; }
  .status-deleted { background: #ffeaea; }
  .status-changed { background: #fff3dc; }
  .token-ins { background: #8be6ad; color: #0e4a26; }
  .token-del { background: #ffb8b8; color: #6f1212; text-decoration: line-through; }
  body.body--dark .dv-row { border-bottom-color: #2d415d; }
  body.body--dark .dv-side:first-child { border-right-color: #3b4f6b; }
  body.body--dark .dv-lno {
      background: #1e3048;
      color: #b7c9df;
      border-right-color: #3b4f6b;
  }
  body.body--dark .dv-text {
      color: #ecf4ff;
  }
  body.body--dark .dv-excel-rnum {
      border-color: #4a6487;
      background: #1e3350;
      color: #d9e9ff;
  }
  body.body--dark .dv-excel-cell {
      border-color: #3f5472;
      background: #15253a;
  }
  body.body--dark .dv-excel-col {
      background: #22364f;
      color: #c6d8ef;
      border-right-color: #3f5472;
  }
  body.body--dark .dv-excel-val { color: #edf4ff; }
  body.body--dark .dv-excel-more { color: #b6c8de; }
  body.body--dark .dv-sheet-badge {
      border-color: #4c6c95;
      background: #1d3351;
      color: #deebff;
  }
  body.body--dark .dv-excel-empty { color: #9fb3cd; }
  body.body--dark .dv-refine {
      border-color: #4a6384;
      background: #1a2b42;
      color: #dce8fa;
  }
  body.body--dark .status-equal { background: #132134; }
  body.body--dark .status-inserted { background: #133326; }
  body.body--dark .status-deleted { background: #3b1a24; }
  body.body--dark .status-changed { background: #3d3016; }
  body.body--dark .token-ins { background: #1f7a48; color: #dcffe9; }
  body.body--dark .token-del { background: #8b3847; color: #ffe1e6; text-decoration: line-through; }
  .compare-panel {
      min-height: 0;
      display: flex;
      flex-direction: column;
      height: min(76vh, 820px);
      min-height: 520px;
      max-width: 100%;
      overflow: hidden;
  }
  .compare-full {
      width: 100%;
      height: min(78vh, 900px);
      min-height: 560px;
  }
  .compare-host {
      flex: 1;
      min-height: 0;
      max-width: 100%;
      overflow: hidden;
      position: relative;
  }
  .compare-export-panel {
      background: linear-gradient(180deg, #ffffff 0%, #f7fbff 100%);
      border-color: #c7d6ea;
  }
  .action-layout {
      display: grid;
      grid-template-columns: minmax(0, 1fr);
      gap: 10px;
  }
  .action-main {
      display: flex;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
  }
  .action-main .q-btn {
      min-width: 118px;
      font-weight: 800;
      letter-spacing: 0.01em;
  }
  .export-toolbar {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
  }
  .export-toolbar .q-btn {
      width: 100%;
      font-weight: 800;
  }
  .action-note {
      color: #4a6380;
      font-size: 12px;
      font-weight: 700;
  }
  .compare-search-dock {
      border: 1px solid #c8d8eb;
      border-radius: 12px;
      background: #f7fbff;
      padding: 8px;
      display: grid;
      grid-template-columns: minmax(220px, 1fr) auto auto auto auto auto;
      gap: 8px;
      align-items: end;
  }
  .compare-search-dock .q-btn {
      min-width: 104px;
      font-weight: 800;
  }
  .search-hit-chip {
      justify-self: start;
      display: inline-flex;
      align-items: center;
      border: 1px solid #b7cce7;
      background: #eaf4ff;
      color: #21486f;
      border-radius: 999px;
      padding: 4px 10px;
      font-size: 12px;
      font-weight: 800;
      min-height: 30px;
  }
  .search-hit-chip.empty {
      border-style: dashed;
      background: #f6f9fd;
      color: #6a819d;
  }
  .dv-row.row-focus {
      z-index: 3;
      outline: 2px solid #0ea5e9;
      box-shadow: inset 0 0 0 1px rgba(14, 165, 233, 0.35), 0 0 0 2px rgba(14, 165, 233, 0.2);
  }
  .fb-row.search-focus td {
      border-top: 2px solid #0ea5e9;
      border-bottom: 2px solid #0ea5e9;
      background: linear-gradient(90deg, #dff4ff 0%, #f4fbff 100%);
  }
  .fb-row.search-focus td:first-child { border-left: 2px solid #0ea5e9; }
  .fb-row.search-focus td:last-child { border-right: 2px solid #0ea5e9; }
  body.body--dark .compare-export-panel {
      background: linear-gradient(180deg, #111d2d 0%, #15263a 100%);
      border-color: #334760;
  }
  body.body--dark .action-note { color: #b3c7df; }
  body.body--dark .compare-search-dock {
      border-color: #3b4f6b;
      background: #16263a;
  }
  body.body--dark .search-hit-chip {
      border-color: #466185;
      background: #1a3350;
      color: #dbebff;
  }
  body.body--dark .search-hit-chip.empty {
      background: #1b2b40;
      color: #a7bed9;
  }
  body.body--dark .dv-row.row-focus {
      outline-color: #38bdf8;
      box-shadow: inset 0 0 0 1px rgba(56, 189, 248, 0.45), 0 0 0 2px rgba(56, 189, 248, 0.24);
  }
  body.body--dark .fb-row.search-focus td {
      border-top-color: #38bdf8;
      border-bottom-color: #38bdf8;
      background: linear-gradient(90deg, #16344f 0%, #1b2e46 100%);
  }
  body.body--dark .fb-row.search-focus td:first-child { border-left-color: #38bdf8; }
  body.body--dark .fb-row.search-focus td:last-child { border-right-color: #38bdf8; }
  .fallback-overlay {
      position: absolute;
      inset: 0;
      z-index: 20;
      border: 1px solid #c8d4e5;
      border-radius: 12px;
      overflow: hidden;
      background: #ffffff;
      display: flex;
      flex-direction: column;
  }
  .fb-head {
      padding: 6px 10px;
      border-bottom: 1px solid #dbe3ef;
      background: #f8fafc;
      color: #334155;
      font-size: 11px;
      font-weight: 700;
  }
  .fb-split {
      flex: 1;
      min-height: 0;
      display: grid;
      grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
      gap: 8px;
      padding: 8px;
      background: #f8fafc;
  }
  .fb-pane {
      min-width: 0;
      min-height: 0;
      border: 1px solid #dbe3ef;
      border-radius: 10px;
      background: #ffffff;
      overflow: hidden;
      display: flex;
      flex-direction: column;
  }
  .fb-pane-head {
      border-bottom: 1px solid #e2e8f0;
      background: #f8fafc;
      color: #334155;
      font-size: 11px;
      font-weight: 700;
      line-height: 30px;
      padding: 0 10px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
  }
  .fb-scroll {
      flex: 1;
      min-height: 0;
      overflow: auto;
      font-family: var(--font-mono);
      font-size: 12px;
      line-height: 22px;
  }
  .fb-table {
      border-collapse: collapse;
      width: max-content;
      min-width: 100%;
  }
  .fb-table th, .fb-table td {
      border-bottom: 1px solid #eff4f9;
      border-right: 1px solid #eff4f9;
      vertical-align: top;
      padding: 0;
  }
  .fb-table th {
      position: sticky;
      top: 0;
      background: #f8fafc;
      color: #334155;
      z-index: 2;
      font-size: 11px;
      font-weight: 700;
      line-height: 28px;
      padding: 0 8px;
      text-align: left;
  }
  .fb-lno {
      width: 72px;
      min-width: 72px;
      background: #f8fafc;
      color: #64748b;
      text-align: right;
      padding: 0 8px;
      user-select: none;
  }
  .fb-text {
      min-width: 520px;
      padding: 0 8px;
      white-space: pre;
      overflow: hidden;
      text-overflow: clip;
      color: #10243f;
      font-weight: 700;
  }
  .fb-row.equal { background: #ffffff; }
  .fb-row.inserted { background: #e9faee; }
  .fb-row.deleted { background: #ffeaea; }
  .fb-row.changed { background: #fff3dc; }
  .fb-empty {
      display: grid;
      place-items: center;
      height: 100%;
      color: #64748b;
      font-weight: 700;
  }
  body.body--dark .fb-split { background: #111d2d; }
  body.body--dark .fb-table th,
  body.body--dark .fb-table td { border-color: #2f425f; }
  body.body--dark .fb-lno {
      background: #1e3048;
      color: #b7c9df;
  }
  body.body--dark .fb-text { color: #ecf4ff; }
  body.body--dark .fb-row.equal { background: #132134; }
  body.body--dark .fb-row.inserted { background: #133326; }
  body.body--dark .fb-row.deleted { background: #3b1a24; }
  body.body--dark .fb-row.changed { background: #3d3016; }
  body.body--dark .fb-empty { color: #b7c9df; }
  @keyframes rise {
      from { opacity: 0; transform: translateY(8px); }
      to { opacity: 1; transform: translateY(0); }
  }
  @media (max-width: 1180px) {
      .main-grid { grid-template-columns: 1fr; }
      .main-grid { overflow: visible; }
      .left-stack { overflow: visible; padding-right: 0; }
      .right-stack { grid-template-rows: auto auto; }
      .status-overview { grid-template-columns: 1fr; }
      .compare-panel { min-height: 520px; height: 70vh; }
      .compare-full { min-height: 520px; height: 70vh; }
      .fb-split { grid-template-columns: 1fr; }
      .export-toolbar { grid-template-columns: 1fr; }
      .compare-search-dock {
          grid-template-columns: 1fr 1fr;
      }
      .search-hit-chip {
          grid-column: 1 / -1;
      }
  }
</style>
<script>
window.diffApp = (() => {
  const state = {
    sessionId: null,
    markerSessionId: '',
    totalRows: 0,
    rowHeight: 24,
    overscan: 40,
    sideWidth: 720,
    minSideWidth: 620,
    maxSideWidth: 6400,
    container: null,
    spacer: null,
    viewport: null,
    hScroll: null,
    hScrollInner: null,
    excelCols: null,
    excelColsInner: null,
    syncingFromMain: false,
    syncingFromBar: false,
    comparisonKind: '',
    displayMode: '',
    rangeStart: -1,
    rows: [],
    ticking: false,
    focusRow: -1,
  };

  function almostEqual(a, b) {
    return Math.abs((Number(a) || 0) - (Number(b) || 0)) < 0.5;
  }

  function escapeHtml(text) {
    return String(text || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/\"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function toExcelColumnName(index) {
    let n = Number(index) + 1;
    if (!Number.isFinite(n) || n <= 0) return '';
    let label = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      label = String.fromCharCode(65 + rem) + label;
      n = Math.floor((n - 1) / 26);
    }
    return label;
  }

  function parseExcelRenderedLine(line) {
    const raw = String(line || '').replace(/\r$/, '');
    if (!raw) return { kind: 'empty' };

    if (raw.startsWith('[[SHEET]]')) {
      return { kind: 'sheet', name: raw.replace('[[SHEET]]', '').trim() };
    }

    const match = raw.match(/^R(\d+)(?:\t(.*))?$/);
    if (!match) return null;

    const rowNumber = match[1];
    const body = match[2] || '';
    const values = body ? body.split('\t') : [];
    return { kind: 'row', rowNumber, values };
  }

  function isExcelRenderedMode() {
    return state.comparisonKind === 'excel' && state.displayMode === 'rendered';
  }

  function excelCellBudget() {
    const width = Math.max(620, Math.min(6400, state.sideWidth || 720));
    return Math.max(4, Math.min(22, Math.floor((width - 130) / 145)));
  }

  function normalizeExcelValues(values) {
    const source = Array.isArray(values)
      ? values.map((value) => String(value == null ? '' : value))
      : [];
    if (source.length === 0) return { startCol: 0, values: [] };

    let first = 0;
    while (first < source.length && source[first] === '') first++;
    if (first >= source.length) return { startCol: 0, values: [] };

    let last = source.length - 1;
    while (last >= first && source[last] === '') last--;
    return { startCol: first, values: source.slice(first, last + 1) };
  }

  function renderExcelColumnHeader() {
    if (!state.excelCols || !state.excelColsInner) return;
    if (!isExcelRenderedMode()) {
      state.excelCols.classList.add('hidden');
      state.excelColsInner.innerHTML = '';
      return;
    }

    const budget = excelCellBudget();
    let chips = '';
    for (let i = 0; i < budget; i++) {
      chips += `<span class="excel-col-chip">${toExcelColumnName(i)}</span>`;
    }

    const side = `
      <div class="excel-col-side">
        <div class="excel-col-lno">#</div>
        <div class="excel-col-cells">${chips}</div>
      </div>
    `;

    state.excelColsInner.innerHTML = `
      <div class="excel-cols-row" style="--side-width:${state.sideWidth}px">
        ${side}
        ${side}
      </div>
    `;
    state.excelCols.classList.remove('hidden');
  }

  function syncExcelHeaderPosition() {
    if (!state.excelColsInner || !state.container) return;
    state.excelColsInner.style.transform = `translateX(${-state.container.scrollLeft}px)`;
  }

  function renderExcelContent(rawText) {
    const parsed = parseExcelRenderedLine(rawText);
    if (!parsed) return `<span class="dv-excel-empty">${escapeHtml(rawText)}</span>`;
    if (parsed.kind === 'empty') return '<span class="dv-excel-empty">(empty)</span>';
    if (parsed.kind === 'sheet') {
      return `<span class="dv-sheet-badge">Sheet: ${escapeHtml(parsed.name || '-')}</span>`;
    }

    const normalized = normalizeExcelValues(parsed.values);
    if (normalized.values.length === 0) {
      return `
        <div class="dv-excel-row">
          <span class="dv-excel-rnum">R${escapeHtml(parsed.rowNumber)}</span>
          <span class="dv-excel-empty">(empty row)</span>
        </div>
      `;
    }

    const budget = excelCellBudget();
    const visibleCells = normalized.values.slice(0, budget);
    const hidden = Math.max(0, normalized.values.length - visibleCells.length);
    const startHint = normalized.startCol > 0 ? `<span class="dv-excel-more">start ${toExcelColumnName(normalized.startCol)}</span>` : '';

    let cells = '';
    for (let i = 0; i < visibleCells.length; i++) {
      const colName = toExcelColumnName(normalized.startCol + i);
      cells += `
        <span class="dv-excel-cell">
          <span class="dv-excel-col">${colName}</span>
          <span class="dv-excel-val">${escapeHtml(visibleCells[i])}</span>
        </span>
      `;
    }
    const more = hidden > 0 ? `<span class="dv-excel-more">+${hidden} cells</span>` : '';

    return `
      <div class="dv-excel-row">
        <span class="dv-excel-rnum">R${escapeHtml(parsed.rowNumber)}</span>
        ${startHint}
        ${cells}
        ${more}
      </div>
    `;
  }

  function mountRoot() {
    const root = document.getElementById('diff-root');
    if (!root) return false;
    root.classList.remove('diff-empty');
    root.innerHTML = `
      <div id="excel-cols" class="excel-cols hidden">
        <div id="excel-cols-inner" class="excel-cols-inner"></div>
      </div>
      <div id="diff-scroll" class="diff-scroll">
        <div id="diff-spacer" class="diff-spacer"></div>
        <div id="diff-viewport" class="diff-viewport"></div>
      </div>
      <div id="diff-hscroll" class="diff-hscroll">
        <div id="diff-hscroll-inner" class="diff-hscroll-inner"></div>
      </div>
    `;
    state.container = document.getElementById('diff-scroll');
    state.spacer = document.getElementById('diff-spacer');
    state.viewport = document.getElementById('diff-viewport');
    state.hScroll = document.getElementById('diff-hscroll');
    state.hScrollInner = document.getElementById('diff-hscroll-inner');
    state.excelCols = document.getElementById('excel-cols');
    state.excelColsInner = document.getElementById('excel-cols-inner');

    state.container.addEventListener('scroll', () => {
      if (state.hScroll && !state.syncingFromBar) {
        if (!almostEqual(state.hScroll.scrollLeft, state.container.scrollLeft)) {
          state.syncingFromMain = true;
          state.hScroll.scrollLeft = state.container.scrollLeft;
          state.syncingFromMain = false;
        }
      }
      syncExcelHeaderPosition();
      if (!state.ticking) {
        state.ticking = true;
        window.requestAnimationFrame(async () => {
          state.ticking = false;
          await render(false);
        });
      }
    });

    state.container.addEventListener('wheel', (event) => {
      if (event.shiftKey) {
        state.container.scrollLeft += event.deltaY;
        if (state.hScroll) {
          state.syncingFromMain = true;
          state.hScroll.scrollLeft = state.container.scrollLeft;
          state.syncingFromMain = false;
        }
        event.preventDefault();
      }
    }, { passive: false });

    if (state.hScroll) {
      state.hScroll.addEventListener('scroll', () => {
        if (!state.container || state.syncingFromMain) return;
        if (!almostEqual(state.container.scrollLeft, state.hScroll.scrollLeft)) {
          state.syncingFromBar = true;
          state.container.scrollLeft = state.hScroll.scrollLeft;
          state.syncingFromBar = false;
        }
      });
    }

    return true;
  }

  function updateCanvasWidthFromRows() {
    if (!state.container || !state.spacer || !state.viewport) return;

    let maxLen = 0;
    for (const row of state.rows) {
      const leftLen = String(row.left_text == null ? '' : row.left_text).length;
      const rightLen = String(row.right_text == null ? '' : row.right_text).length;
      if (leftLen > maxLen) maxLen = leftLen;
      if (rightLen > maxLen) maxLen = rightLen;
    }

    const viewportWidth = Math.max(760, state.container.clientWidth || 0);
    const dynamicMaxSide = Math.min(state.maxSideWidth, Math.max(1600, Math.floor(viewportWidth * 5)));
    const estimatedSide = Math.floor(maxLen * 7.2) + 140;
    state.sideWidth = Math.min(dynamicMaxSide, Math.max(state.minSideWidth, estimatedSide));

    const canvasWidth = Math.max(state.container.clientWidth, state.sideWidth * 2);
    state.spacer.style.width = `${canvasWidth}px`;
    state.viewport.style.width = `${canvasWidth}px`;
    if (state.hScroll && state.hScrollInner) {
      state.hScrollInner.style.width = `${canvasWidth}px`;
      if (!almostEqual(state.hScroll.scrollLeft, state.container.scrollLeft)) {
        state.syncingFromMain = true;
        state.hScroll.scrollLeft = state.container.scrollLeft;
        state.syncingFromMain = false;
      }
    }
    if (state.excelColsInner) {
      state.excelColsInner.style.width = `${canvasWidth}px`;
    }
    renderExcelColumnHeader();
    syncExcelHeaderPosition();
  }

  function showEmpty(message) {
    const root = document.getElementById('diff-root');
    if (!root) return;
    root.classList.add('diff-empty');
    root.innerText = message;
    state.container = null;
    state.spacer = null;
    state.viewport = null;
    state.hScroll = null;
    state.hScrollInner = null;
    state.excelCols = null;
    state.excelColsInner = null;
    state.rangeStart = -1;
    state.rows = [];
    state.sideWidth = 720;
    state.maxSideWidth = 6400;
    state.focusRow = -1;
  }

  async function loadSessionSafe(sessionId) {
    const normalized = String(sessionId || '').trim();
    if (!normalized) return;
    if (normalized === state.sessionId && state.totalRows > 0) return;
    try {
      await loadSession(normalized);
    } catch (_error) {
      showEmpty('Compare view failed to load.');
    }
  }

  function watchServerSession() {
    let inflight = false;
    const check = async () => {
      if (inflight) return;
      inflight = true;
      try {
        const response = await fetch('/api/session/current', { cache: 'no-store' });
        if (!response.ok) return;
        const payload = await response.json();
        const current = String((payload && payload.session_id) || '').trim();
        if (!current || current === state.markerSessionId) return;
        state.markerSessionId = current;
        loadSessionSafe(current);
      } catch (_error) {
        return;
      } finally {
        inflight = false;
      }
    };

    check();
    setInterval(check, 600);
  }

  async function loadSession(sessionId) {
    try {
      state.sessionId = sessionId;
      const response = await fetch(`/api/results/${sessionId}/meta`);
      if (!response.ok) {
        showEmpty('Failed to load comparison result.');
        return;
      }
      const meta = await response.json();
      state.totalRows = meta.total_rows;
      state.comparisonKind = meta.comparison_kind || '';
      state.displayMode = meta.display_mode || '';
      state.rangeStart = -1;
      state.rows = [];
      state.sideWidth = 720;
      state.maxSideWidth = 6400;
      state.focusRow = -1;

      if (state.totalRows <= 0) {
        showEmpty('No rows to display.');
        return;
      }

      if (!mountRoot()) {
        showEmpty('Compare container not ready.');
        return;
      }

      state.spacer.style.height = `${Math.max(1, state.totalRows) * state.rowHeight}px`;
      updateCanvasWidthFromRows();
      state.container.scrollTop = 0;
      await render(true);
    } catch (_error) {
      showEmpty('Failed to load comparison result.');
    }
  }

  function needsFetch(start, end) {
    if (state.rangeStart < 0) return true;
    const rangeEnd = state.rangeStart + state.rows.length;
    return start < state.rangeStart || end > rangeEnd;
  }

  async function fetchRange(start, end) {
    const limit = Math.max(1, end - start);
    const response = await fetch(`/api/results/${state.sessionId}/rows?start=${start}&limit=${limit}`);
    if (!response.ok) {
      throw new Error(`rows request failed: ${response.status}`);
    }
    const payload = await response.json();
    state.rangeStart = start;
    state.rows = payload.rows;
  }

  function makeRowHtml(row, rowIndex) {
    const leftNo = row.left_line_no == null ? '' : row.left_line_no;
    const rightNo = row.right_line_no == null ? '' : row.right_line_no;
    const leftText = row.left_text == null ? '' : String(row.left_text);
    const rightText = row.right_text == null ? '' : String(row.right_text);
    const excelMode = isExcelRenderedMode();
    const leftMarkup = excelMode
      ? renderExcelContent(leftText)
      : (row.left_markup != null ? row.left_markup : escapeHtml(leftText));
    const rightMarkup = excelMode
      ? renderExcelContent(rightText)
      : (row.right_markup != null ? row.right_markup : escapeHtml(rightText));
    const rowStatus = ['equal', 'inserted', 'deleted', 'changed'].indexOf(row.status) >= 0 ? row.status : 'changed';
    const focusClass = rowIndex === state.focusRow ? ' row-focus' : '';
    const textClass = excelMode ? 'dv-text excel-mode' : 'dv-text';
    const refine = row.can_refine
      ? `<button class="dv-refine" onclick="window.diffApp.refineSegment(${row.segment_id}); event.stopPropagation();">Refine</button>`
      : '';
    return `
      <div class="dv-row status-${rowStatus}${focusClass}" data-row-index="${rowIndex}" style="--side-width:${state.sideWidth}px; transform: translateY(${rowIndex * state.rowHeight}px)">
        <div class="dv-side">
          <div class="dv-lno">${leftNo}</div>
          <div class="${textClass}">${leftMarkup}</div>
        </div>
        <div class="dv-side">
          <div class="dv-lno">${rightNo}</div>
          <div class="${textClass}">${rightMarkup}${refine}</div>
        </div>
      </div>
    `;
  }

  async function render(force) {
    try {
      if (!state.container || !state.viewport || state.totalRows === 0) {
        if (state.viewport) state.viewport.innerHTML = '';
        return;
      }

      const scrollTop = state.container.scrollTop;
      const viewportHeight = state.container.clientHeight;
      const visibleStart = Math.max(0, Math.floor(scrollTop / state.rowHeight) - state.overscan);
      const visibleEnd = Math.min(
        state.totalRows,
        Math.ceil((scrollTop + viewportHeight) / state.rowHeight) + state.overscan,
      );

      if (force || needsFetch(visibleStart, visibleEnd)) {
        const fetchStart = Math.max(0, visibleStart - state.overscan);
        const fetchEnd = Math.min(state.totalRows, visibleEnd + state.overscan);
        await fetchRange(fetchStart, fetchEnd);
      }

      updateCanvasWidthFromRows();

      let html = '';
      for (let index = visibleStart; index < visibleEnd; index++) {
        const localIndex = index - state.rangeStart;
        const row = state.rows[localIndex];
        if (!row) continue;
        html += makeRowHtml(row, index);
      }
      state.viewport.innerHTML = html;
    } catch (_error) {
      showEmpty('Compare view failed to render.');
    }
  }

  async function scrollToRow(index, highlight = false) {
    if (!state.container) return;
    const clamped = Math.max(0, Math.min(index, Math.max(0, state.totalRows - 1)));
    if (highlight) state.focusRow = clamped;
    state.container.scrollTop = clamped * state.rowHeight;
    await render(false);
  }

  async function jumpToRow(index, highlight = true) {
    await scrollToRow(index, highlight);
  }

  async function clearFocus() {
    if (state.focusRow < 0) return;
    state.focusRow = -1;
    await render(false);
  }

  function getCurrentRow() {
    if (!state.container) return 0;
    return Math.max(0, Math.floor(state.container.scrollTop / state.rowHeight));
  }

  async function refineSegment(segmentId) {
    if (!state.sessionId) return;
    const response = await fetch(`/api/results/${state.sessionId}/refine/${segmentId}`, { method: 'POST' });
    if (!response.ok) return;
    const body = await response.json();
    if (body.ok) {
      const current = getCurrentRow();
      await loadSession(state.sessionId);
      await scrollToRow(current);
    }
  }

  watchServerSession();

  return { loadSession, scrollToRow, jumpToRow, clearFocus, getCurrentRow, refineSegment };
})();
</script>
        """
    )

    current = {
        "session_id": "",
        "job_id": "",
        "search_hits": [],
        "search_index": -1,
        "search_no_match": False,
        "search_loading": False,
        "search_query": "",
        "search_token": 0,
        "search_task": None,
        "current_row": 0,
        "left_path": "",
        "right_path": "",
        "phase_raw": "idle",
        "picker_busy": False,
    }
    locale_state = {"lang": "en"}
    ui_text: dict[str, dict[str, str]] = {
        "en": {
            "app_title": "Diff Desktop",
            "app_sub": "Select files, compare, review differences, then export report.",
            "lang_toggle": "Arabic",
            "dark_toggle": "Dark mode",
            "panel_files": "1) Files",
            "panel_settings": "2) Settings",
            "panel_compare_export": "3) Compare And Export",
            "panel_status": "4) Status",
            "compare_actions_note": "Start comparison, then export the generated report in your preferred format.",
            "left_file": "Left file",
            "right_file": "Right file",
            "browse": "Browse",
            "clear": "Clear",
            "excel_mode": "Excel mode",
            "profile": "Performance profile",
            "chunk_size": "Chunk size MB",
            "ignore_case": "Ignore case",
            "ignore_whitespace": "Ignore whitespace",
            "ignore_timestamps": "Ignore timestamps",
            "auto_ignore_timestamps": "Auto-ignore timestamps",
            "collapse_repeats": "Collapse repeated logs",
            "structured_logs": "Structured log mode",
            "ignore_regex": "Ignore regex lines (optional)",
            "compare": "Compare",
            "cancel": "Cancel",
            "export_html": "Export HTML",
            "export_excel": "Export Excel Report",
            "export_csv": "Export CSV Report",
            "search_label": "Search in result",
            "search_placeholder": "Type a keyword and press Find",
            "find": "Find",
            "prev_match": "Prev Match",
            "next_match": "Next Match",
            "prev_change": "Prev Change",
            "next_change": "Next Change",
            "search_chip_idle": "Search results will appear here",
            "search_no_matches": "No matches found",
            "search_scanning": "Searching for more matches...",
            "search_matches_total": "{total} matches",
            "search_match_position": "Match {index} of {total}",
            "status_input": "Input",
            "status_phase": "Phase",
            "status_processed": "Processed",
            "status_worker_memory": "Worker Memory",
            "status_elapsed": "Elapsed",
            "status_cache": "Cache",
            "status_mode_card": "Mode",
            "status_summary_card": "Summary",
            "status_runtime_card": "Runtime",
            "phase_idle": "idle",
            "phase_indexing": "indexing",
            "phase_aligning": "aligning",
            "phase_completed": "completed",
            "phase_extracting": "extracting",
            "phase_comparing": "comparing",
            "phase_hashing": "hashing",
            "phase_reading": "reading",
            "mode_unknown": "Detected mode: -",
            "mode_value": "Detected mode: {kind} ({display})",
            "summary_running": "Running comparison...",
            "summary_initial": "Inserted: 0 | Deleted: 0 | Changed: 0 | Unchanged: 0",
            "summary_value": (
                "Inserted: {inserted} | Deleted: {deleted} | Changed: {changed} | "
                "Unchanged: {unchanged} | Collapsed Equal: {collapsed_equal} | "
                "Collapsed Changed: {collapsed_changed}"
            ),
            "stats_initial": "Time: 0 ms | Left: 0 B | Right: 0 B",
            "stats_value": "Time: {duration} | Left: {left} | Right: {right} | Profile: {profile} | Cache: {cache}",
            "cache_value": "{hits} hit / {misses} miss",
            "state_running": "running",
            "binary_preview": "Binary hex preview",
            "preview_left_title": "Left preview",
            "preview_right_title": "Right preview",
            "preview_not_binary": "(not binary)",
            "sheet_summary": "Excel per-sheet summary",
            "sheet_summary_empty": "No sheet-level changes",
            "sheet_summary_line": (
                "{sheet}: +cells {inserted_cells}, -cells {deleted_cells}, ~cells {changed_cells}, "
                "+rows {inserted_rows}, -rows {deleted_rows}, +cols {inserted_cols}, -cols {deleted_cols}, "
                "skipped={skipped}"
            ),
            "compare_view": "Compare View",
            "legend_equal": "Equal",
            "legend_inserted": "Inserted",
            "legend_deleted": "Deleted",
            "legend_changed": "Changed",
            "compare_empty": "Run Compare to display differences.",
            "fallback_loading": "Loading compare result...",
            "fallback_result_not_found": "Result session not found.",
            "fallback_no_rows": "No rows to display.",
            "fallback_showing_first": "Showing rows {start} to {end} of {total}.",
            "fallback_showing": "Showing rows {start} to {end}.",
            "fallback_left": "Left",
            "fallback_right": "Right",
            "fallback_col_lno": "L#",
            "fallback_col_rno": "R#",
            "fallback_col_content": "CONTENT",
            "notify_picker_unavailable": "Could not open file picker: {error}",
            "notify_compare_running": "A comparison is already running.",
            "notify_select_files": "Select both files before starting comparison.",
            "notify_left_missing": "Left file could not be found.",
            "notify_right_missing": "Right file could not be found.",
            "notify_compare_cancelled": "Comparison was cancelled.",
            "notify_compare_failed": "Comparison failed: {message}",
            "notify_cancel_requested": "Cancellation requested.",
            "notify_compare_first": "Run comparison first.",
            "notify_result_missing": "Comparison result is no longer available.",
            "notify_save_unavailable": "Could not open save dialog: {error}",
            "notify_export_html_done": "HTML report exported: {path}",
            "notify_export_csv_done": "CSV report exported: {path}",
            "notify_export_excel_done": "Excel report exported: {path}",
        },
        "ar": {
            "app_title": "أداة المقارنة",
            "app_sub": "اختر الملفات، نفذ المقارنة، راجع الفروقات، ثم صدّر التقرير.",
            "lang_toggle": "العربية",
            "dark_toggle": "الوضع الداكن",
            "panel_files": "1) الملفات",
            "panel_settings": "2) الإعدادات",
            "panel_compare_export": "3) المقارنة والتصدير",
            "panel_status": "4) الحالة",
            "compare_actions_note": "ابدأ المقارنة ثم صدّر التقرير النهائي بالصيغة المناسبة لك.",
            "left_file": "الملف الأيسر",
            "right_file": "الملف الأيمن",
            "browse": "استعراض",
            "clear": "مسح",
            "excel_mode": "وضع إكسل",
            "profile": "نمط الأداء",
            "chunk_size": "حجم الجزء MB",
            "ignore_case": "تجاهل حالة الأحرف",
            "ignore_whitespace": "تجاهل المسافات",
            "ignore_timestamps": "تجاهل الطوابع الزمنية",
            "auto_ignore_timestamps": "تجاهل الطابع تلقائيًا",
            "collapse_repeats": "طي التكرارات المتشابهة",
            "structured_logs": "وضع السجلات المنظّمة",
            "ignore_regex": "تجاهل الأسطر بالنمط (اختياري)",
            "compare": "قارن",
            "cancel": "إلغاء",
            "export_html": "تصدير HTML",
            "export_excel": "تصدير تقرير Excel",
            "export_csv": "تصدير تقرير CSV",
            "search_label": "بحث داخل النتيجة",
            "search_placeholder": "اكتب كلمة ثم اضغط بحث",
            "find": "بحث",
            "prev_match": "المطابقة السابقة",
            "next_match": "المطابقة التالية",
            "prev_change": "الاختلاف السابق",
            "next_change": "الاختلاف التالي",
            "search_chip_idle": "نتائج البحث ستظهر هنا",
            "search_no_matches": "لا توجد نتائج مطابقة",
            "search_scanning": "جاري البحث عن نتائج إضافية...",
            "search_matches_total": "عدد النتائج: {total}",
            "search_match_position": "النتيجة {index} من {total}",
            "status_input": "المدخلات",
            "status_phase": "المرحلة",
            "status_processed": "المعالج",
            "status_worker_memory": "ذاكرة العامل",
            "status_elapsed": "الوقت",
            "status_cache": "الكاش",
            "status_mode_card": "الوضع",
            "status_summary_card": "الملخص",
            "status_runtime_card": "التشغيل",
            "phase_idle": "خامل",
            "phase_indexing": "فهرسة",
            "phase_aligning": "محاذاة",
            "phase_completed": "مكتمل",
            "phase_extracting": "استخراج",
            "phase_comparing": "مقارنة",
            "phase_hashing": "توليد بصمة",
            "phase_reading": "قراءة",
            "mode_unknown": "وضع المقارنة: -",
            "mode_value": "وضع المقارنة: {kind} ({display})",
            "summary_running": "جاري تنفيذ المقارنة...",
            "summary_initial": "مضاف: 0 | محذوف: 0 | متغير: 0 | بدون تغيير: 0",
            "summary_value": (
                "مضاف: {inserted} | محذوف: {deleted} | متغير: {changed} | "
                "بدون تغيير: {unchanged} | مطوي متطابق: {collapsed_equal} | "
                "مطوي متغير: {collapsed_changed}"
            ),
            "stats_initial": "الوقت: 0 ms | الأيسر: 0 B | الأيمن: 0 B",
            "stats_value": "الوقت: {duration} | الأيسر: {left} | الأيمن: {right} | النمط: {profile} | الكاش: {cache}",
            "cache_value": "{hits} إصابة / {misses} تفويت",
            "state_running": "جاري",
            "binary_preview": "معاينة ثنائية (Hex)",
            "preview_left_title": "معاينة اليسار",
            "preview_right_title": "معاينة اليمين",
            "preview_not_binary": "(غير ثنائي)",
            "sheet_summary": "ملخص إكسل لكل ورقة",
            "sheet_summary_empty": "لا توجد تغييرات على مستوى الأوراق",
            "sheet_summary_line": (
                "{sheet}: +خلايا {inserted_cells}، -خلايا {deleted_cells}، ~خلايا {changed_cells}، "
                "+صفوف {inserted_rows}، -صفوف {deleted_rows}، +أعمدة {inserted_cols}، -أعمدة {deleted_cols}، "
                "مطابق={skipped}"
            ),
            "compare_view": "عرض المقارنة",
            "legend_equal": "متطابق",
            "legend_inserted": "مضاف",
            "legend_deleted": "محذوف",
            "legend_changed": "متغير",
            "compare_empty": "نفّذ المقارنة لعرض الفروقات.",
            "fallback_loading": "جاري تحميل نتيجة المقارنة...",
            "fallback_result_not_found": "جلسة النتيجة غير موجودة.",
            "fallback_no_rows": "لا توجد صفوف للعرض.",
            "fallback_showing_first": "عرض الصفوف من {start} إلى {end} من أصل {total}.",
            "fallback_showing": "عرض الصفوف من {start} إلى {end}.",
            "fallback_left": "اليسار",
            "fallback_right": "اليمين",
            "fallback_col_lno": "س#",
            "fallback_col_rno": "ص#",
            "fallback_col_content": "المحتوى",
            "notify_picker_unavailable": "تعذر فتح نافذة اختيار الملف: {error}",
            "notify_compare_running": "توجد مقارنة قيد التنفيذ بالفعل.",
            "notify_select_files": "يرجى اختيار الملفين قبل بدء المقارنة.",
            "notify_left_missing": "تعذر العثور على الملف الأيسر.",
            "notify_right_missing": "تعذر العثور على الملف الأيمن.",
            "notify_compare_cancelled": "تم إلغاء المقارنة.",
            "notify_compare_failed": "فشلت المقارنة: {message}",
            "notify_cancel_requested": "تم إرسال طلب الإلغاء.",
            "notify_compare_first": "نفّذ المقارنة أولًا.",
            "notify_result_missing": "نتيجة المقارنة غير متوفرة الآن.",
            "notify_save_unavailable": "تعذر فتح نافذة الحفظ: {error}",
            "notify_export_html_done": "تم تصدير تقرير HTML: {path}",
            "notify_export_csv_done": "تم تصدير تقرير CSV: {path}",
            "notify_export_excel_done": "تم تصدير تقرير Excel: {path}",
        },
    }

    def _tr(key: str) -> str:
        lang = locale_state["lang"]
        return ui_text.get(lang, ui_text["en"]).get(key, ui_text["en"].get(key, key))

    def _msg(key: str, **kwargs) -> str:
        template = _tr(key)
        try:
            return template.format(**kwargs)
        except Exception:
            return template

    def _notify(key: str, color: str, **kwargs) -> None:
        ui.notify(_msg(key, **kwargs), color=color)

    def _excel_mode_options() -> dict[str, str]:
        if locale_state["lang"] == "ar":
            return {
                "rendered": "عرض إكسل (مرئي)",
                "cell": "مقارنة خلايا إكسل",
            }
        return {
            "rendered": "Excel rendered diff",
            "cell": "Excel cell-level diff",
        }

    def _profile_options() -> dict[str, str]:
        if locale_state["lang"] == "ar":
            return {
                "ultra_fast": "سريع جدًا",
                "balanced": "متوازن",
                "high_accuracy": "دقة عالية",
            }
        return {
            "ultra_fast": "Ultra Fast",
            "balanced": "Balanced",
            "high_accuracy": "High Accuracy",
        }

    def _profile_label(profile_key: str) -> str:
        options = _profile_options()
        return options.get(profile_key, profile_key)

    def _format_cache_value(hits: int, misses: int) -> str:
        return _tr("cache_value").format(hits=hits, misses=misses)

    def _format_phase_text(phase: str) -> str:
        normalized = str(phase or "").strip().lower().replace("-", "_")
        phase_map = {
            "idle": "phase_idle",
            "indexing": "phase_indexing",
            "aligning": "phase_aligning",
            "completed": "phase_completed",
            "extracting": "phase_extracting",
            "comparing": "phase_comparing",
            "hashing": "phase_hashing",
            "reading": "phase_reading",
        }
        if normalized in phase_map:
            return _tr(phase_map[normalized])
        return phase

    def _format_status_mode(kind: str = "", display: str = "") -> str:
        if kind and display:
            return _tr("mode_value").format(kind=kind, display=display)
        return _tr("mode_unknown")

    def _format_status_summary(result=None, running: bool = False) -> str:
        if running:
            return _tr("summary_running")
        if result is None:
            return _tr("summary_initial")
        return _tr("summary_value").format(
            inserted=result.summary.inserted,
            deleted=result.summary.deleted,
            changed=result.summary.changed,
            unchanged=result.summary.unchanged,
            collapsed_equal=result.summary.collapsed_equal_blocks,
            collapsed_changed=result.summary.collapsed_change_blocks,
        )

    def _format_status_stats(result=None) -> str:
        if result is None:
            return _tr("stats_initial")
        return _tr("stats_value").format(
            duration=f"{result.stats.duration_ms:.2f} ms",
            left=_format_bytes(result.stats.left_size_bytes),
            right=_format_bytes(result.stats.right_size_bytes),
            profile=_profile_label(result.stats.profile_used),
            cache=_format_cache_value(result.stats.cache_hits, result.stats.cache_misses),
        )

    # Build a deterministic server-rendered compare table used as the primary safe UI view.
    def _render_fallback_compare(session_id: str, max_rows: int = 2000, focus_row: int | None = None) -> str:
        start = 0
        if focus_row is not None:
            start = max(0, int(focus_row) - max_rows // 2)
        try:
            rows, total = RESULT_STORE.get_rows(session_id, start=start, limit=max_rows)
        except KeyError:
            return f'<div class="fb-empty">{html_lib.escape(_tr("fallback_result_not_found"))}</div>'

        if not rows:
            return f'<div class="fb-empty">{html_lib.escape(_tr("fallback_no_rows"))}</div>'

        def _safe_markup(markup_value: object, text_value: object) -> str:
            markup = str(markup_value or "")
            if markup:
                return markup
            return html_lib.escape(str(text_value or ""))

        left_rows: list[str] = []
        right_rows: list[str] = []
        for offset, row in enumerate(rows):
            status = str(row.get("status", "changed")).lower()
            if status not in {"equal", "inserted", "deleted", "changed"}:
                status = "changed"
            row_index = start + offset
            row_class = f"fb-row {status}"
            row_id_left = ""
            if focus_row is not None and row_index == focus_row:
                row_class += " search-focus"
                row_id_left = ' id="fb-focus-row"'
            left_no = html_lib.escape("" if row.get("left_line_no") is None else str(row.get("left_line_no")))
            right_no = html_lib.escape("" if row.get("right_line_no") is None else str(row.get("right_line_no")))
            left_markup = _safe_markup(row.get("left_markup"), row.get("left_text"))
            right_markup = _safe_markup(row.get("right_markup"), row.get("right_text"))
            left_rows.append(
                f"""
<tr class="{row_class}" data-row-index="{row_index}"{row_id_left}>
  <td class="fb-lno">{left_no}</td>
  <td class="fb-text">{left_markup or "&nbsp;"}</td>
</tr>
""".strip()
            )
            right_rows.append(
                f"""
<tr class="{row_class}" data-row-index="{row_index}">
  <td class="fb-lno">{right_no}</td>
  <td class="fb-text">{right_markup or "&nbsp;"}</td>
</tr>
""".strip()
            )

        shown = len(rows)
        start_label = start + 1
        end_label = start + shown
        if total > shown or start > 0:
            truncated_note = _msg("fallback_showing_first", start=start_label, end=end_label, total=total)
        else:
            truncated_note = _msg("fallback_showing", start=start_label, end=end_label)
        left_name = html_lib.escape(os.path.basename(current.get("left_path", "")) or _tr("fallback_left"))
        right_name = html_lib.escape(os.path.basename(current.get("right_path", "")) or _tr("fallback_right"))
        return (
            f'<div class="fb-head">{truncated_note}</div>'
            '<div class="fb-split">'
            '<section class="fb-pane">'
            f'<div class="fb-pane-head">{html_lib.escape(_tr("fallback_left"))}: {left_name}</div>'
            '<div class="fb-scroll"><table class="fb-table">'
            f"<thead><tr><th>{html_lib.escape(_tr('fallback_col_lno'))}</th><th>{html_lib.escape(_tr('fallback_col_content'))}</th></tr></thead>"
            f"<tbody>{''.join(left_rows)}</tbody>"
            "</table></div></section>"
            '<section class="fb-pane">'
            f'<div class="fb-pane-head">{html_lib.escape(_tr("fallback_right"))}: {right_name}</div>'
            '<div class="fb-scroll"><table class="fb-table">'
            f"<thead><tr><th>{html_lib.escape(_tr('fallback_col_rno'))}</th><th>{html_lib.escape(_tr('fallback_col_content'))}</th></tr></thead>"
            f"<tbody>{''.join(right_rows)}</tbody>"
            "</table></div></section>"
            "</div>"
        )

    def _set_selected_file(side: str, target_input: ui.input, path: str) -> None:
        normalized = os.path.abspath(path)
        current[f"{side}_path"] = normalized
        target_input.value = os.path.basename(normalized)

    def _clear_selected_file(side: str, target_input: ui.input) -> None:
        current[f"{side}_path"] = ""
        target_input.value = ""

    def _cancel_search_task() -> None:
        task = current.get("search_task")
        if task is not None and not task.done():
            task.cancel()
        current["search_task"] = None
        current["search_loading"] = False

    async def choose_file(target_input: ui.input, side: str) -> None:
        if current.get("picker_busy"):
            return
        current["picker_busy"] = True
        try:
            path = await _pick_open_file()
        except Exception as exc:
            _notify("notify_picker_unavailable", color="negative", error=str(exc))
            return
        finally:
            current["picker_busy"] = False
        if path:
            _set_selected_file(side, target_input, path)

    def _update_progress(event: dict) -> None:
        current["phase_raw"] = str(event.get("phase", "-"))
        phase_label.text = _format_phase_text(current["phase_raw"])
        processed = int(event.get("processed", 0))
        total = int(event.get("total", 1))
        progress_label.text = f"{_format_bytes(processed)} / {_format_bytes(total)}"
        memory_label.text = _format_bytes(int(event.get("memory_bytes", 0)))
        elapsed_label.text = f"{float(event.get('elapsed_ms', 0.0)):.0f} ms"
        cache_label.text = _tr("state_running")

    async def choose_left_file() -> None:
        await choose_file(left_file, "left")

    async def choose_right_file() -> None:
        await choose_file(right_file, "right")

    def clear_left_file() -> None:
        _clear_selected_file("left", left_file)

    def clear_right_file() -> None:
        _clear_selected_file("right", right_file)

    async def run_compare() -> None:
        if current["job_id"]:
            _notify("notify_compare_running", color="warning")
            return

        left_path = (current["left_path"] or left_file.value.strip()).strip()
        right_path = (current["right_path"] or right_file.value.strip()).strip()
        if not left_path or not right_path:
            _notify("notify_select_files", color="warning")
            return
        if not os.path.exists(left_path):
            _notify("notify_left_missing", color="negative")
            return
        if not os.path.exists(right_path):
            _notify("notify_right_missing", color="negative")
            return

        current["left_path"] = left_path
        current["right_path"] = right_path
        LATEST_SESSION["id"] = ""

        options = DiffOptions(
            ignore_case=ignore_case.value,
            ignore_whitespace=ignore_whitespace.value,
            ignore_regex=ignore_regex.value.strip(),
            ignore_timestamps=ignore_timestamps.value,
            auto_ignore_timestamps=auto_ignore_timestamps.value,
            collapse_repeated_logs=collapse_repeats.value,
            structured_log_mode=structured_logs.value,
            profile=profile_select.value,
            chunk_size_mb=int(chunk_size.value),
        )

        payload = {
            "left_path": left_path,
            "right_path": right_path,
            "excel_mode": excel_mode.value,
            "options": options.__dict__,
        }

        file_size_label.text = (
            f"{os.path.basename(left_path)} ({_format_bytes(os.path.getsize(left_path))}) vs "
            f"{os.path.basename(right_path)} ({_format_bytes(os.path.getsize(right_path))})"
        )

        loop = asyncio.get_running_loop()
        job_id = await loop.run_in_executor(EXECUTOR, lambda: WORKER_MANAGER.start_compare(payload))
        current["job_id"] = job_id

        compare_button.disable()
        cancel_button.enable()
        loading.visible = True
        current["phase_raw"] = "indexing"
        phase_label.text = _format_phase_text(current["phase_raw"])
        _cancel_search_task()
        current["search_hits"] = []
        current["search_index"] = -1
        current["search_no_match"] = False
        current["search_query"] = ""
        summary_label.text = _format_status_summary(running=True)
        mode_label.text = _format_status_mode()
        _update_search_result_chip()
        compare_fallback.visible = False
        compare_fallback.content = f'<div class="fb-empty">{html_lib.escape(_tr("fallback_loading"))}</div>'
        export_csv_button.disable()
        export_html_button.disable()
        export_xlsx_button.disable()

        # Drain worker events until a terminal state arrives.
        terminal = False
        while current["job_id"] == job_id and not terminal:
            events = await loop.run_in_executor(EXECUTOR, lambda: WORKER_MANAGER.poll(job_id))
            for event in events:
                event_type = event.get("type")
                if event_type == "progress":
                    _update_progress(event)
                elif event_type == "result":
                    result = deserialize_result(event["result"])
                    RESULT_STORE.put(result)
                    current["session_id"] = result.session_id
                    _cancel_search_task()
                    current["search_hits"] = []
                    current["search_index"] = -1
                    current["search_no_match"] = False
                    current["search_query"] = ""
                    current["current_row"] = 0

                    summary_label.text = _format_status_summary(result=result)
                    stats_label.text = _format_status_stats(result=result)
                    cache_label.text = _format_cache_value(result.stats.cache_hits, result.stats.cache_misses)
                    mode_label.text = _format_status_mode(result.comparison_kind, result.display_mode)

                    if result.binary_preview_left or result.binary_preview_right:
                        binary_preview.value = (
                            f"{_tr('preview_left_title')}:\n"
                            + (result.binary_preview_left or _tr("preview_not_binary"))
                            + f"\n\n{_tr('preview_right_title')}:\n"
                            + (result.binary_preview_right or _tr("preview_not_binary"))
                        )
                        binary_preview.visible = True
                    else:
                        binary_preview.visible = False

                    if result.display_mode == "excel_cell":
                        sheet_summary_text = "\n".join(
                            _msg(
                                "sheet_summary_line",
                                sheet=item.sheet,
                                inserted_cells=item.inserted_cells,
                                deleted_cells=item.deleted_cells,
                                changed_cells=item.changed_cells,
                                inserted_rows=item.inserted_rows,
                                deleted_rows=item.deleted_rows,
                                inserted_cols=item.inserted_cols,
                                deleted_cols=item.deleted_cols,
                                skipped=item.skipped_as_identical,
                            )
                            for item in result.sheet_summaries
                        )
                        sheet_summary.value = sheet_summary_text or _tr("sheet_summary_empty")
                        sheet_summary.visible = True
                    else:
                        sheet_summary.visible = False

                    export_html_button.enable()
                    export_xlsx_button.enable()
                    if result.cell_changes or result.metadata.get("excel_changes_csv"):
                        export_csv_button.enable()
                    else:
                        export_csv_button.disable()

                    compare_fallback.content = _render_fallback_compare(result.session_id)
                    compare_fallback.visible = True
                    terminal = True
                    LATEST_SESSION["id"] = result.session_id
                    current["phase_raw"] = "completed"
                    phase_label.text = _format_phase_text(current["phase_raw"])
                elif event_type == "cancelled":
                    _notify("notify_compare_cancelled", color="warning")
                    current["phase_raw"] = "idle"
                    phase_label.text = _format_phase_text(current["phase_raw"])
                    terminal = True
                elif event_type == "error":
                    _notify("notify_compare_failed", color="negative", message=event.get("message", "unknown error"))
                    current["phase_raw"] = "idle"
                    phase_label.text = _format_phase_text(current["phase_raw"])
                    terminal = True

            if not terminal:
                await asyncio.sleep(0.25)

        await loop.run_in_executor(EXECUTOR, lambda: WORKER_MANAGER.remove(job_id))
        if current["job_id"] == job_id:
            current["job_id"] = ""

        compare_button.enable()
        cancel_button.disable()
        loading.visible = False

    async def cancel_compare() -> None:
        job_id = current["job_id"]
        if not job_id:
            return

        loop = asyncio.get_running_loop()
        await loop.run_in_executor(EXECUTOR, lambda: WORKER_MANAGER.cancel(job_id))
        current["job_id"] = ""
        current["phase_raw"] = "idle"
        phase_label.text = _format_phase_text(current["phase_raw"])
        compare_button.enable()
        cancel_button.disable()
        loading.visible = False
        _notify("notify_cancel_requested", color="warning")

    async def _scroll_compare_to_row(row: int, highlight: bool = False) -> None:
        # JS compare renderer may be rebuilding; swallow transient bridge errors.
        try:
            highlight_flag = "true" if highlight else "false"
            await ui.run_javascript(f"window.diffApp.jumpToRow({row}, {highlight_flag})", timeout=3.0)
        except Exception:
            return

    async def _scroll_fallback_focus() -> None:
        try:
            await ui.run_javascript(
                """
                const row = document.getElementById('fb-focus-row');
                if (!row) return;
                const idx = row.getAttribute('data-row-index');
                const targets = idx ? document.querySelectorAll(`.fb-row[data-row-index="${idx}"]`) : [row];
                targets.forEach((target) => {
                    target.scrollIntoView({block: 'center', inline: 'nearest', behavior: 'smooth'});
                });
                """,
                timeout=2.0,
            )
        except Exception:
            return

    async def _clear_compare_focus() -> None:
        try:
            await ui.run_javascript("window.diffApp.clearFocus()", timeout=2.0)
        except Exception:
            return

    def _update_search_result_chip() -> None:
        hits = current["search_hits"]
        idx = current["search_index"]
        is_loading = bool(current.get("search_loading"))
        if current.get("search_no_match"):
            search_result_label.text = _tr("search_no_matches")
            search_result_label.classes(replace="search-hit-chip empty")
            return
        if not hits:
            search_result_label.text = _tr("search_scanning") if is_loading else _tr("search_chip_idle")
            search_result_label.classes(replace="search-hit-chip empty")
            return
        if idx < 0:
            if is_loading:
                search_result_label.text = _tr("search_scanning")
            else:
                search_result_label.text = _msg("search_matches_total", total=len(hits))
            search_result_label.classes(replace="search-hit-chip")
            return
        position = _msg("search_match_position", index=idx + 1, total=len(hits))
        search_result_label.text = f"{position} | {_tr('search_scanning')}" if is_loading else position
        search_result_label.classes(replace="search-hit-chip")

    async def _complete_search_hits(token: int, session_id: str, query: str, first_hit: int) -> None:
        loop = asyncio.get_running_loop()
        try:
            hits = await loop.run_in_executor(EXECUTOR, lambda: RESULT_STORE.search_rows(session_id, query))
        except asyncio.CancelledError:
            return
        except Exception:
            if token == current.get("search_token"):
                current["search_task"] = None
                current["search_loading"] = False
                _update_search_result_chip()
            return

        if token != current.get("search_token"):
            return
        if session_id != current.get("session_id"):
            return
        if query.casefold() != current.get("search_query"):
            return

        current["search_loading"] = False
        current["search_task"] = None
        if not hits:
            hits = [first_hit]
        current["search_hits"] = hits

        active_row = int(current.get("current_row", first_hit))
        if active_row in hits:
            current["search_index"] = hits.index(active_row)
        else:
            current["search_index"] = 0
            current["current_row"] = hits[0]
        _update_search_result_chip()

    async def run_search() -> None:
        session_id = current["session_id"]
        query = search_input.value.strip()
        query_key = query.casefold()
        if not session_id:
            _notify("notify_compare_first", color="warning")
            return
        if not query:
            _cancel_search_task()
            current["search_hits"] = []
            current["search_index"] = -1
            current["search_no_match"] = False
            current["search_query"] = ""
            _update_search_result_chip()
            await _clear_compare_focus()
            if compare_fallback.visible:
                compare_fallback.content = _render_fallback_compare(session_id)
            return

        if current.get("search_query") == query_key and current["search_hits"]:
            if current["search_index"] < 0 or current["search_index"] >= len(current["search_hits"]):
                current["search_index"] = 0
            row = current["search_hits"][current["search_index"]]
            current["search_no_match"] = False
            current["current_row"] = row
            _update_search_result_chip()
            await _scroll_compare_to_row(row, highlight=True)
            if compare_fallback.visible:
                compare_fallback.content = _render_fallback_compare(session_id, focus_row=row)
                await _scroll_fallback_focus()
            return

        _cancel_search_task()
        current["search_token"] = int(current.get("search_token", 0)) + 1
        token = current["search_token"]
        current["search_query"] = query_key
        current["search_hits"] = []
        current["search_index"] = -1
        current["search_no_match"] = False
        current["search_loading"] = True
        _update_search_result_chip()

        loop = asyncio.get_running_loop()
        start_row = max(0, int(current.get("current_row", 0)))
        first_hit = await loop.run_in_executor(
            EXECUTOR,
            lambda: RESULT_STORE.find_first_hit(session_id, query, start_row=start_row),
        )
        if first_hit is None and start_row > 0:
            first_hit = await loop.run_in_executor(
                EXECUTOR,
                lambda: RESULT_STORE.find_first_hit(session_id, query, start_row=0),
            )
        if token != current.get("search_token"):
            return
        if session_id != current.get("session_id"):
            return
        if query_key != current.get("search_query"):
            return

        if first_hit is None:
            current["search_no_match"] = True
            current["search_loading"] = False
            current["search_hits"] = []
            current["search_index"] = -1
            _update_search_result_chip()
            await _clear_compare_focus()
            if compare_fallback.visible:
                compare_fallback.content = _render_fallback_compare(session_id)
            return

        current["search_hits"] = [first_hit]
        current["search_index"] = 0
        current["current_row"] = first_hit
        _update_search_result_chip()
        await _scroll_compare_to_row(first_hit, highlight=True)
        if compare_fallback.visible:
            compare_fallback.content = _render_fallback_compare(session_id, focus_row=first_hit)
            await _scroll_fallback_focus()

        current["search_task"] = asyncio.create_task(
            _complete_search_hits(token=token, session_id=session_id, query=query, first_hit=first_hit)
        )

    async def search_next() -> None:
        hits = current["search_hits"]
        if not hits:
            return
        current["search_index"] = (current["search_index"] + 1) % len(hits)
        row = hits[current["search_index"]]
        current["current_row"] = row
        _update_search_result_chip()
        await _scroll_compare_to_row(row, highlight=True)
        if compare_fallback.visible and current["session_id"]:
            compare_fallback.content = _render_fallback_compare(current["session_id"], focus_row=row)
            await _scroll_fallback_focus()

    async def search_prev() -> None:
        hits = current["search_hits"]
        if not hits:
            return
        current["search_index"] = (current["search_index"] - 1) % len(hits)
        row = hits[current["search_index"]]
        current["current_row"] = row
        _update_search_result_chip()
        await _scroll_compare_to_row(row, highlight=True)
        if compare_fallback.visible and current["session_id"]:
            compare_fallback.content = _render_fallback_compare(current["session_id"], focus_row=row)
            await _scroll_fallback_focus()

    async def jump_next_change() -> None:
        session_id = current["session_id"]
        if not session_id:
            return

        loop = asyncio.get_running_loop()
        target = await loop.run_in_executor(
            EXECUTOR,
            lambda: RESULT_STORE.next_change(session_id, int(current["current_row"])),
        )
        if target is None:
            return
        current["current_row"] = target
        await _scroll_compare_to_row(target)

    async def jump_prev_change() -> None:
        session_id = current["session_id"]
        if not session_id:
            return

        loop = asyncio.get_running_loop()
        target = await loop.run_in_executor(
            EXECUTOR,
            lambda: RESULT_STORE.prev_change(session_id, int(current["current_row"])),
        )
        if target is None:
            return
        current["current_row"] = target
        await _scroll_compare_to_row(target)

    async def export_html() -> None:
        session_id = current["session_id"]
        if not session_id:
            _notify("notify_compare_first", color="warning")
            return

        result = RESULT_STORE.get(session_id)
        if result is None:
            _notify("notify_result_missing", color="negative")
            return

        try:
            path = await _pick_save_file(".html", [("HTML", "*.html"), ("All files", "*.*")])
        except Exception as exc:
            _notify("notify_save_unavailable", color="negative", error=str(exc))
            return
        if not path:
            return

        loop = asyncio.get_running_loop()
        saved = await loop.run_in_executor(EXECUTOR, lambda: export_diff_to_html(result, path))
        _notify("notify_export_html_done", color="positive", path=saved)

    async def export_csv() -> None:
        session_id = current["session_id"]
        if not session_id:
            _notify("notify_compare_first", color="warning")
            return

        result = RESULT_STORE.get(session_id)
        if result is None:
            _notify("notify_result_missing", color="negative")
            return

        try:
            path = await _pick_save_file(".csv", [("CSV", "*.csv"), ("All files", "*.*")])
        except Exception as exc:
            _notify("notify_save_unavailable", color="negative", error=str(exc))
            return
        if not path:
            return

        loop = asyncio.get_running_loop()
        saved = await loop.run_in_executor(
            EXECUTOR,
            lambda: export_excel_changes_to_csv(
                result.cell_changes,
                path,
                source_csv_path=result.metadata.get("excel_changes_csv"),
            ),
        )
        _notify("notify_export_csv_done", color="positive", path=saved)

    async def export_xlsx_report() -> None:
        session_id = current["session_id"]
        if not session_id:
            _notify("notify_compare_first", color="warning")
            return

        result = RESULT_STORE.get(session_id)
        if result is None:
            _notify("notify_result_missing", color="negative")
            return

        try:
            path = await _pick_save_file(".xlsx", [("Excel Workbook", "*.xlsx"), ("All files", "*.*")])
        except Exception as exc:
            _notify("notify_save_unavailable", color="negative", error=str(exc))
            return
        if not path:
            return

        loop = asyncio.get_running_loop()
        saved = await loop.run_in_executor(EXECUTOR, lambda: export_diff_to_excel(result, path))
        _notify("notify_export_excel_done", color="positive", path=saved)

    dark_mode = ui.dark_mode(value=False)

    async def _apply_language(is_arabic: bool) -> None:
        locale_state["lang"] = "ar" if is_arabic else "en"

        app_title.text = _tr("app_title")
        app_sub.text = _tr("app_sub")
        language_label.text = _tr("lang_toggle")
        dark_label.text = _tr("dark_toggle")
        files_title.text = _tr("panel_files")
        settings_title.text = _tr("panel_settings")
        compare_export_title.text = _tr("panel_compare_export")
        compare_actions_note.text = _tr("compare_actions_note")
        status_title.text = _tr("panel_status")
        compare_view_title.text = _tr("compare_view")
        legend_equal.text = _tr("legend_equal")
        legend_inserted.text = _tr("legend_inserted")
        legend_deleted.text = _tr("legend_deleted")
        legend_changed.text = _tr("legend_changed")

        left_file.set_label(_tr("left_file"))
        right_file.set_label(_tr("right_file"))
        excel_mode.set_options(_excel_mode_options(), value=excel_mode.value)
        excel_mode.set_label(_tr("excel_mode"))
        profile_select.set_options(_profile_options(), value=profile_select.value)
        profile_select.set_label(_tr("profile"))
        chunk_size.set_label(_tr("chunk_size"))
        ignore_regex.set_label(_tr("ignore_regex"))
        search_input.set_label(_tr("search_label"))
        search_input.props(f'placeholder={json.dumps(_tr("search_placeholder"), ensure_ascii=False)}')
        search_input.update()
        binary_preview.set_label(_tr("binary_preview"))
        sheet_summary.set_label(_tr("sheet_summary"))

        browse_left_button.set_text(_tr("browse"))
        clear_left_button.set_text(_tr("clear"))
        browse_right_button.set_text(_tr("browse"))
        clear_right_button.set_text(_tr("clear"))
        compare_button.set_text(_tr("compare"))
        cancel_button.set_text(_tr("cancel"))
        export_html_button.set_text(_tr("export_html"))
        export_xlsx_button.set_text(_tr("export_excel"))
        export_csv_button.set_text(_tr("export_csv"))
        find_button.set_text(_tr("find"))
        prev_match_button.set_text(_tr("prev_match"))
        next_match_button.set_text(_tr("next_match"))
        prev_change_button.set_text(_tr("prev_change"))
        next_change_button.set_text(_tr("next_change"))

        ignore_case.set_text(_tr("ignore_case"))
        ignore_whitespace.set_text(_tr("ignore_whitespace"))
        ignore_timestamps.set_text(_tr("ignore_timestamps"))
        auto_ignore_timestamps.set_text(_tr("auto_ignore_timestamps"))
        collapse_repeats.set_text(_tr("collapse_repeats"))
        structured_logs.set_text(_tr("structured_logs"))

        status_input_label.text = _tr("status_input")
        status_phase_label.text = _tr("status_phase")
        status_processed_label.text = _tr("status_processed")
        status_worker_memory_label.text = _tr("status_worker_memory")
        status_elapsed_label.text = _tr("status_elapsed")
        status_cache_label.text = _tr("status_cache")
        status_mode_card_label.text = _tr("status_mode_card")
        status_summary_card_label.text = _tr("status_summary_card")
        status_runtime_card_label.text = _tr("status_runtime_card")
        phase_label.text = _format_phase_text(current.get("phase_raw", "idle"))
        _update_search_result_chip()

        if current["job_id"]:
            mode_label.text = _format_status_mode()
            summary_label.text = _format_status_summary(running=True)
            stats_label.text = _format_status_stats()
            cache_label.text = _tr("state_running")
        elif current["session_id"]:
            current_result = RESULT_STORE.get(current["session_id"])
            if current_result is not None:
                mode_label.text = _format_status_mode(current_result.comparison_kind, current_result.display_mode)
                summary_label.text = _format_status_summary(result=current_result)
                stats_label.text = _format_status_stats(result=current_result)
                cache_label.text = _format_cache_value(current_result.stats.cache_hits, current_result.stats.cache_misses)
            else:
                mode_label.text = _format_status_mode()
                summary_label.text = _format_status_summary()
                stats_label.text = _format_status_stats()
        else:
            mode_label.text = _format_status_mode()
            summary_label.text = _format_status_summary()
            stats_label.text = _format_status_stats()

        if current["session_id"] and compare_fallback.visible:
            focused = current["current_row"] if current["search_hits"] and current["search_index"] >= 0 else None
            compare_fallback.content = _render_fallback_compare(current["session_id"], focus_row=focused)
            if focused is not None:
                await _scroll_fallback_focus()
        elif not current["session_id"]:
            empty_text = html_lib.escape(_tr("compare_empty"))
            compare_fallback.content = f'<div class="fb-empty">{empty_text}</div>'

        rtl = "true" if is_arabic else "false"
        direction = "rtl" if is_arabic else "ltr"
        await ui.run_javascript(
            f"""
            document.documentElement.lang = {json.dumps("ar" if is_arabic else "en")};
            document.documentElement.dir = {json.dumps(direction)};
            document.body.classList.toggle('rtl-mode', {rtl});
            """
        )

    async def _on_language_change(event) -> None:
        await _apply_language(bool(event.value))

    def _on_dark_mode_change(event) -> None:
        if bool(event.value):
            dark_mode.enable()
            return
        dark_mode.disable()

    with ui.column().classes("app-shell w-full max-w-[1720px] mx-auto q-pa-md"):
        with ui.card().classes("app-top w-full q-pa-md"):
            with ui.row().classes("w-full items-start justify-between gap-3 wrap"):
                with ui.column().classes("gap-0"):
                    app_title = ui.label(_tr("app_title")).classes("app-title")
                    app_sub = ui.label(_tr("app_sub")).classes("app-sub")
                with ui.row().classes("items-center app-tools"):
                    with ui.row().classes("items-center app-tool"):
                        language_label = ui.label(_tr("lang_toggle"))
                        language_switch = ui.switch(value=False, on_change=_on_language_change)
                    with ui.row().classes("items-center app-tool"):
                        dark_label = ui.label(_tr("dark_toggle"))
                        ui.switch(value=False, on_change=_on_dark_mode_change)

        with ui.element("div").classes("main-grid w-full"):
            with ui.element("div").classes("left-stack"):
                with ui.card().classes("panel q-pa-md"):
                    files_title = ui.label(_tr("panel_files")).classes("panel-title")
                    with ui.row().classes("w-full items-end gap-2 q-mt-sm"):
                        left_file = ui.input(_tr("left_file")).props("readonly").classes("col")
                        browse_left_button = ui.button(_tr("browse"), on_click=choose_left_file).props("outline")
                        clear_left_button = ui.button(_tr("clear"), on_click=clear_left_file).props("flat")
                    with ui.row().classes("w-full items-end gap-2 q-mt-sm"):
                        right_file = ui.input(_tr("right_file")).props("readonly").classes("col")
                        browse_right_button = ui.button(_tr("browse"), on_click=choose_right_file).props("outline")
                        clear_right_button = ui.button(_tr("clear"), on_click=clear_right_file).props("flat")

                with ui.card().classes("panel q-pa-md"):
                    settings_title = ui.label(_tr("panel_settings")).classes("panel-title")
                    excel_mode = ui.select(
                        _excel_mode_options(),
                        value="rendered",
                        label=_tr("excel_mode"),
                    ).classes("w-full q-mt-sm")

                    profile_select = ui.select(
                        _profile_options(),
                        value="balanced",
                        label=_tr("profile"),
                    ).classes("w-full q-mt-sm")

                    chunk_size = ui.number(_tr("chunk_size"), value=8, min=4, max=16, step=1).classes("w-full q-mt-sm")

                    with ui.column().classes("w-full q-mt-sm gap-1"):
                        ignore_case = ui.checkbox(_tr("ignore_case"))
                        ignore_whitespace = ui.checkbox(_tr("ignore_whitespace"))
                        ignore_timestamps = ui.checkbox(_tr("ignore_timestamps"))
                        auto_ignore_timestamps = ui.checkbox(_tr("auto_ignore_timestamps"), value=True)
                        collapse_repeats = ui.checkbox(_tr("collapse_repeats"), value=True)
                        structured_logs = ui.checkbox(_tr("structured_logs"))

                    ignore_regex = ui.input(_tr("ignore_regex")).classes("w-full q-mt-sm")

            with ui.element("div").classes("right-stack"):
                with ui.card().classes("panel compare-export-panel q-pa-md"):
                    compare_export_title = ui.label(_tr("panel_compare_export")).classes("panel-title")
                    with ui.element("div").classes("action-layout q-mt-sm"):
                        with ui.row().classes("action-main"):
                            compare_button = ui.button(_tr("compare"), on_click=run_compare).props("unelevated color=primary")
                            cancel_button = ui.button(_tr("cancel"), on_click=cancel_compare).props("outline color=negative")
                            cancel_button.disable()
                            loading = ui.spinner(size="1.8rem", color="primary")
                            loading.visible = False
                        with ui.element("div").classes("export-toolbar"):
                            export_html_button = ui.button(_tr("export_html"), on_click=export_html).props("outline")
                            export_xlsx_button = ui.button(_tr("export_excel"), on_click=export_xlsx_report).props("outline")
                            export_csv_button = ui.button(_tr("export_csv"), on_click=export_csv).props("outline")
                            export_html_button.disable()
                            export_xlsx_button.disable()
                            export_csv_button.disable()
                        compare_actions_note = ui.label(_tr("compare_actions_note")).classes("action-note")

                with ui.card().classes("panel status-panel q-pa-md"):
                    status_title = ui.label(_tr("panel_status")).classes("panel-title")
                    with ui.element("div").classes("status-overview q-mt-sm"):
                        with ui.element("div").classes("status-overview-card"):
                            status_mode_card_label = ui.label(_tr("status_mode_card")).classes("status-overview-label")
                            mode_label = ui.label(_format_status_mode()).classes("status-overview-value")
                        with ui.element("div").classes("status-overview-card"):
                            status_summary_card_label = ui.label(_tr("status_summary_card")).classes("status-overview-label")
                            summary_label = ui.label(_format_status_summary()).classes("status-overview-value")
                        with ui.element("div").classes("status-overview-card"):
                            status_runtime_card_label = ui.label(_tr("status_runtime_card")).classes("status-overview-label")
                            stats_label = ui.label(_format_status_stats()).classes("status-overview-value")

                    with ui.element("div").classes("status-grid q-mt-sm"):
                        with ui.element("div").classes("status-tile"):
                            status_input_label = ui.label(_tr("status_input")).classes("status-key")
                            file_size_label = ui.label("-").classes("status-value")
                        with ui.element("div").classes("status-tile"):
                            status_phase_label = ui.label(_tr("status_phase")).classes("status-key")
                            phase_label = ui.label(_format_phase_text("idle")).classes("status-value")
                        with ui.element("div").classes("status-tile"):
                            status_processed_label = ui.label(_tr("status_processed")).classes("status-key")
                            progress_label = ui.label("0 B / 0 B").classes("status-value")
                        with ui.element("div").classes("status-tile"):
                            status_worker_memory_label = ui.label(_tr("status_worker_memory")).classes("status-key")
                            memory_label = ui.label("0 B").classes("status-value")
                        with ui.element("div").classes("status-tile"):
                            status_elapsed_label = ui.label(_tr("status_elapsed")).classes("status-key")
                            elapsed_label = ui.label("0 ms").classes("status-value")
                        with ui.element("div").classes("status-tile"):
                            status_cache_label = ui.label(_tr("status_cache")).classes("status-key")
                            cache_label = ui.label("-").classes("status-value")

                    binary_preview = ui.textarea(label=_tr("binary_preview"), value="").props("readonly autogrow").classes("w-full q-mt-sm status-textarea")
                    binary_preview.visible = False

                    sheet_summary = ui.textarea(label=_tr("sheet_summary"), value="").props("readonly autogrow").classes("w-full q-mt-sm status-textarea")
                    sheet_summary.visible = False

        with ui.card().classes("panel compare-panel compare-full q-pa-sm w-full"):
            with ui.row().classes("w-full items-center justify-between q-px-sm q-pt-sm gap-2 wrap"):
                compare_view_title = ui.label(_tr("compare_view")).classes("panel-title")
                search_result_label = ui.label(_tr("search_chip_idle")).classes("search-hit-chip empty")
            with ui.element("div").classes("compare-search-dock q-mx-sm q-mt-xs q-mb-xs"):
                search_input = ui.input(_tr("search_label")).props(
                    f'clearable placeholder={json.dumps(_tr("search_placeholder"), ensure_ascii=False)}'
                ).classes("w-full")
                find_button = ui.button(_tr("find"), on_click=run_search).props("outline")
                prev_match_button = ui.button(_tr("prev_match"), on_click=search_prev).props("outline")
                next_match_button = ui.button(_tr("next_match"), on_click=search_next).props("outline")
                prev_change_button = ui.button(_tr("prev_change"), on_click=jump_prev_change).props("outline")
                next_change_button = ui.button(_tr("next_change"), on_click=jump_next_change).props("outline")
            with ui.element("div").classes("legend q-px-sm"):
                legend_equal = ui.label(_tr("legend_equal")).classes("legend-item legend-equal")
                legend_inserted = ui.label(_tr("legend_inserted")).classes("legend-item legend-ins")
                legend_deleted = ui.label(_tr("legend_deleted")).classes("legend-item legend-del")
                legend_changed = ui.label(_tr("legend_changed")).classes("legend-item legend-chg")
            with ui.element("div").classes("w-full compare-host"):
                ui.html(f'<div id="diff-root" class="diff-root diff-empty">{html_lib.escape(_tr("compare_empty"))}</div>').classes("w-full h-full")
                compare_fallback = ui.html(f'<div class="fb-empty">{html_lib.escape(_tr("compare_empty"))}</div>').classes("fallback-overlay")
                compare_fallback.visible = False


def run() -> None:
    host = "127.0.0.1"
    port = _resolve_port(host)

    ui.run(
        title="Diff Desktop",
        reload=False,
        native=True,
        host=host,
        port=port,
        window_size=(1480, 940),
    )
