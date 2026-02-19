from __future__ import annotations

import codecs
from pathlib import Path
from typing import Callable, Iterator, Optional

ProgressFn = Callable[[int], None]
CancelFn = Callable[[], bool]


def read_sample(path: str, max_bytes: int = 1024 * 1024) -> bytes:
    with open(path, "rb") as fh:
        return fh.read(max_bytes)


def is_probably_binary(sample: bytes) -> bool:
    if not sample:
        return False
    if b"\x00" in sample:
        return True

    text_bytes = bytearray({7, 8, 9, 10, 12, 13, 27} | set(range(0x20, 0x7F)))
    non_text = sample.translate(None, text_bytes)
    return (len(non_text) / max(1, len(sample))) > 0.30


def detect_encoding(sample: bytes) -> str:
    if not sample:
        return "utf-8"

    for encoding in ("utf-8", "utf-8-sig", "cp1252", "latin-1"):
        try:
            sample.decode(encoding)
            return encoding
        except UnicodeDecodeError:
            continue

    return "utf-8"


def iter_file_lines_bytes(
    path: str,
    chunk_size: int,
    on_progress: Optional[ProgressFn] = None,
    is_cancelled: Optional[CancelFn] = None,
    max_unterminated_line_bytes: int = 64 * 1024 * 1024,
) -> Iterator[tuple[int, bytes]]:
    file_path = Path(path)
    total_size = file_path.stat().st_size

    buffer = b""
    buffer_start_offset = 0
    processed = 0

    with file_path.open("rb", buffering=chunk_size) as fh:
        while True:
            if is_cancelled and is_cancelled():
                return

            chunk = fh.read(chunk_size)
            if not chunk:
                break

            processed += len(chunk)
            buffer += chunk

            search_start = 0
            while True:
                newline_index = buffer.find(b"\n", search_start)
                if newline_index < 0:
                    break

                raw_line = buffer[search_start:newline_index]
                if raw_line.endswith(b"\r"):
                    raw_line = raw_line[:-1]

                line_offset = buffer_start_offset + search_start
                yield line_offset, raw_line
                search_start = newline_index + 1

            if search_start > 0:
                buffer = buffer[search_start:]
                buffer_start_offset += search_start

            if len(buffer) > max_unterminated_line_bytes:
                # Split pathological huge lines to avoid runaway memory.
                line_offset = buffer_start_offset
                raw_line = buffer[:max_unterminated_line_bytes]
                yield line_offset, raw_line
                buffer = buffer[max_unterminated_line_bytes:]
                buffer_start_offset += max_unterminated_line_bytes

            if on_progress:
                on_progress(min(processed, total_size))

    if buffer:
        raw_line = buffer[:-1] if buffer.endswith(b"\r") else buffer
        yield buffer_start_offset, raw_line

    if on_progress:
        on_progress(total_size)


def safe_decode_line(line_bytes: bytes, encoding: str) -> str:
    decoder = codecs.getincrementaldecoder(encoding)(errors="replace")
    return decoder.decode(line_bytes, final=True)
