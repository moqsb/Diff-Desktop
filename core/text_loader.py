from __future__ import annotations

from pathlib import Path


def file_size_bytes(path: str) -> int:
    return Path(path).stat().st_size


def load_text_lines(path: str) -> list[str]:
    with open(path, "rb") as fh:
        raw = fh.read()

    for encoding in ("utf-8", "utf-8-sig", "cp1252", "latin-1"):
        try:
            decoded = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        decoded = raw.decode("utf-8", errors="replace")

    return decoded.splitlines()
