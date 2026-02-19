# Diff Desktop (Enterprise-Scale Offline Diff)

A local desktop diff application designed for large files and responsive UX on typical laptops.

## What changed in this upgrade

- Streaming, chunk-based indexing for text comparison (no full-file RAM load for large files)
- Disk-backed line index cache with invalidation rules:
  - file size change
  - modified timestamp change
  - quick fingerprint mismatch
- Memory-mapped lazy line access (on-demand line retrieval by byte offsets)
- Adaptive diff strategy by size/profile:
  - `<5MB`: fine-grained line diff, inline refinement
  - `5MB-50MB`: line diff with guarded refinement
  - `50MB-1GB`: chunk-aligned changed-island diff, coarse block collapse, lazy refine
  - `>1GB`: automatic ultra-fast coarse mode
- Worker-process comparison pipeline with IPC progress streaming and cancellation
- Virtualized rendering over range metadata (no duplicated full text in UI memory)
- Streaming search over diff rows, next/previous change navigation
- Binary-file detection and read-only hex preview
- Excel optimization:
  - per-sheet checksum skip
  - sparse cell comparison
  - parallel sheet scans
  - per-sheet summary stats
  - streamed CSV staging for export
- Word optimization:
  - DOCX extraction to normalized text via XML streaming parser
  - heading/style/formatting-aware line normalization

## Architecture

```text
.
├── core/
│   ├── adaptive_diff.py
│   ├── comparator.py
│   ├── docx_stream.py
│   ├── excel_diff.py
│   ├── hash_utils.py
│   ├── line_accessor.py
│   ├── line_index.py
│   ├── log_utils.py
│   ├── models.py
│   ├── pipeline.py
│   └── profiles.py
├── cache/
│   └── cache_manager.py
├── workers/
│   ├── compare_worker.py
│   └── manager.py
├── ui/
│   ├── app.py
│   └── state.py
├── export/
│   ├── csv_exporter.py
│   └── html_exporter.py
├── main.py
├── requirements.txt
└── README.md
```

## Runtime behavior

- Offline/local only.
- Diff execution happens in a separate process.
- UI stays responsive during indexing/diff/export.
- Long jobs can be cancelled.
- Results are stored as diff segments/ranges + lazy line accessors.

## Run locally

```bash
python3 -m venv .venv
source .venv/bin/activate  # macOS/Linux
# .venv\Scripts\activate  # Windows

pip install -r requirements.txt
python main.py
```

## Packaging

### macOS (.app)

```bash
pyinstaller \
  --noconfirm \
  --windowed \
  --name DiffDesktop \
  --collect-all nicegui \
  --collect-all pywebview \
  --hidden-import webview.platforms.cocoa \
  main.py
```

Output: `dist/DiffDesktop.app`

### Windows (.exe)

```powershell
pyinstaller `
  --noconfirm `
  --windowed `
  --name DiffDesktop `
  --collect-all nicegui `
  --collect-all pywebview `
  --hidden-import webview.platforms.winforms `
  main.py
```

Output: `dist\DiffDesktop\DiffDesktop.exe`

## Notes

- App cache default: `~/.diff_desktop_cache`
- Override cache path: set `DIFF_DESKTOP_CACHE_DIR`
- For very large files, keep regex filters simple to preserve throughput.
