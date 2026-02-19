from __future__ import annotations

import mmap
import os
import struct
from pathlib import Path
from threading import RLock

from .models import IndexReference


class MappedLineAccessor:
    def __init__(self, index: IndexReference) -> None:
        self.index = index
        self._lock = RLock()

        self._file_fh = None
        self._file_mm = None
        self._offset_fh = None
        self._offset_mm = None

        if not index.is_binary:
            self._file_fh = open(index.file_path, "rb")
            self._file_mm = mmap.mmap(self._file_fh.fileno(), 0, access=mmap.ACCESS_READ)

            self._offset_fh = open(index.offsets_path, "rb")
            self._offset_mm = mmap.mmap(self._offset_fh.fileno(), 0, access=mmap.ACCESS_READ)

    def close(self) -> None:
        with self._lock:
            if self._offset_mm is not None:
                self._offset_mm.close()
                self._offset_mm = None
            if self._offset_fh is not None:
                self._offset_fh.close()
                self._offset_fh = None

            if self._file_mm is not None:
                self._file_mm.close()
                self._file_mm = None
            if self._file_fh is not None:
                self._file_fh.close()
                self._file_fh = None

    def __del__(self) -> None:  # pragma: no cover
        try:
            self.close()
        except Exception:
            pass

    def get_line(self, line_index: int) -> str:
        if self.index.is_binary or self._file_mm is None or self._offset_mm is None:
            return ""
        if line_index < 0 or line_index >= self.index.line_count:
            return ""

        with self._lock:
            start = self._get_offset(line_index)
            if line_index + 1 < self.index.line_count:
                end = self._get_offset(line_index + 1)
            else:
                end = self.index.size_bytes

            raw = self._file_mm[start:end]
            if raw.endswith(b"\n"):
                raw = raw[:-1]
            if raw.endswith(b"\r"):
                raw = raw[:-1]

            return raw.decode(self.index.encoding, errors="replace")

    def iter_lines(self, start: int, end: int):
        for idx in range(max(0, start), min(end, self.index.line_count)):
            yield idx, self.get_line(idx)

    def get_hex_preview(self, max_bytes: int = 256) -> str:
        target = Path(self.index.file_path)
        if not target.exists():
            return ""
        with target.open("rb") as fh:
            data = fh.read(max_bytes)
        chunks = [data[i : i + 16] for i in range(0, len(data), 16)]
        lines = []
        for offset, chunk in enumerate(chunks):
            hex_part = " ".join(f"{value:02x}" for value in chunk)
            ascii_part = "".join(chr(value) if 32 <= value < 127 else "." for value in chunk)
            lines.append(f"{offset * 16:08x}  {hex_part:<47}  {ascii_part}")
        return "\n".join(lines)

    def _get_offset(self, line_index: int) -> int:
        if self._offset_mm is None:
            return 0
        offset_pos = line_index * 8
        if offset_pos + 8 > self._offset_mm.size():
            return self.index.size_bytes
        return struct.unpack_from("<Q", self._offset_mm, offset_pos)[0]

    @staticmethod
    def estimate_memory_bytes() -> int:
        try:
            import psutil  # type: ignore

            return int(psutil.Process(os.getpid()).memory_info().rss)
        except Exception:
            try:
                import resource

                usage = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
                if os.name == "posix" and "darwin" in os.sys.platform:
                    return int(usage)
                return int(usage * 1024)
            except Exception:
                return 0
