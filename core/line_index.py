from __future__ import annotations

import hashlib
import re
import struct
import time
from array import array
from pathlib import Path
from typing import Callable, Optional

from cache import CacheManager

from .errors import ComparisonCancelled
from .hash_utils import hash64_bytes, mix_hash64, quick_file_fingerprint
from .models import IndexReference
from .streaming import detect_encoding, is_probably_binary, iter_file_lines_bytes, read_sample

IndexProgressFn = Callable[[str, int, int], None]
CancelFn = Callable[[], bool]

_TIMESTAMP_PATTERN = re.compile(
    r"^(\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}|\d{2}:\d{2}:\d{2}|\[[A-Z][a-z]{2}\s+\d{1,2}\s+\d{2}:\d{2}:\d{2}\])"
)


def _path_key(path: str) -> str:
    return hashlib.sha1(str(Path(path).resolve()).encode("utf-8")).hexdigest()


def _manifest_to_index(manifest: dict) -> IndexReference:
    return IndexReference(
        file_path=manifest["file_path"],
        size_bytes=int(manifest["size_bytes"]),
        mtime_ns=int(manifest["mtime_ns"]),
        encoding=manifest["encoding"],
        is_binary=bool(manifest["is_binary"]),
        quick_fingerprint=manifest["quick_fingerprint"],
        cache_key=manifest["cache_key"],
        line_count=int(manifest["line_count"]),
        offsets_path=manifest.get("offsets_path", ""),
        hashes_path=manifest.get("hashes_path", ""),
        chunk_hashes=[int(v) for v in manifest.get("chunk_hashes", [])],
        chunk_line_counts=[int(v) for v in manifest.get("chunk_line_counts", [])],
        log_timestamp_ratio=float(manifest.get("log_timestamp_ratio", 0.0)),
    )


def build_or_load_index(
    path: str,
    cache_manager: CacheManager,
    chunk_size_bytes: int,
    chunk_lines: int,
    on_progress: Optional[IndexProgressFn] = None,
    is_cancelled: Optional[CancelFn] = None,
) -> tuple[IndexReference, bool]:
    target = Path(path).resolve()
    stat = target.stat()
    size_bytes = stat.st_size
    mtime_ns = stat.st_mtime_ns
    quick_fp = quick_file_fingerprint(str(target))

    path_key = _path_key(str(target))
    cache_key = f"{path_key}_{quick_fp[:16]}"

    manifest = cache_manager.load_manifest(path_key)
    if manifest:
        same_size = int(manifest.get("size_bytes", -1)) == size_bytes
        same_mtime = int(manifest.get("mtime_ns", -1)) == mtime_ns
        same_fingerprint = manifest.get("quick_fingerprint") == quick_fp
        offsets_exists = bool(manifest.get("offsets_path")) and Path(manifest["offsets_path"]).exists()
        hashes_exists = bool(manifest.get("hashes_path")) and Path(manifest["hashes_path"]).exists()
        binary_cached = bool(manifest.get("is_binary"))
        artifacts_ok = binary_cached or (offsets_exists and hashes_exists)
        if same_size and same_mtime and same_fingerprint and artifacts_ok:
            if on_progress:
                on_progress("indexing", size_bytes, size_bytes)
            return _manifest_to_index(manifest), True

    sample = read_sample(str(target), max_bytes=min(1024 * 1024, max(4096, size_bytes)))
    encoding = detect_encoding(sample)
    binary = is_probably_binary(sample)

    if binary:
        binary_manifest = {
            "file_path": str(target),
            "size_bytes": size_bytes,
            "mtime_ns": mtime_ns,
            "encoding": encoding,
            "is_binary": True,
            "quick_fingerprint": quick_fp,
            "cache_key": cache_key,
            "line_count": 0,
            "offsets_path": "",
            "hashes_path": "",
            "chunk_hashes": [],
            "chunk_line_counts": [],
            "log_timestamp_ratio": 0.0,
            "updated_at": time.time(),
        }
        cache_manager.save_manifest(path_key, binary_manifest)
        if on_progress:
            on_progress("indexing", size_bytes, size_bytes)
        return _manifest_to_index(binary_manifest), False

    offsets_path, hashes_path = cache_manager.create_index_paths(cache_key)

    chunk_hashes: list[int] = []
    chunk_line_counts: list[int] = []

    line_count = 0
    block_hash = 0
    block_lines = 0
    timestamp_hits = 0
    sampled_lines = 0

    with offsets_path.open("wb") as offsets_fh, hashes_path.open("wb") as hashes_fh:
        for line_offset, line_bytes in iter_file_lines_bytes(
            str(target),
            chunk_size=chunk_size_bytes,
            on_progress=(lambda processed: on_progress("indexing", processed, size_bytes)) if on_progress else None,
            is_cancelled=is_cancelled,
        ):
            if is_cancelled and is_cancelled():
                raise ComparisonCancelled("Indexing cancelled")

            offsets_fh.write(struct.pack("<Q", line_offset))

            line_hash = hash64_bytes(line_bytes)
            hashes_fh.write(struct.pack("<Q", line_hash))

            block_hash = mix_hash64(block_hash, line_hash)
            block_lines += 1
            line_count += 1

            if sampled_lines < 20000:
                sampled_lines += 1
                preview = line_bytes[:128].decode(encoding, errors="ignore")
                if _TIMESTAMP_PATTERN.match(preview):
                    timestamp_hits += 1

            if block_lines >= chunk_lines:
                chunk_hashes.append(block_hash)
                chunk_line_counts.append(block_lines)
                block_hash = 0
                block_lines = 0

    if block_lines > 0:
        chunk_hashes.append(block_hash)
        chunk_line_counts.append(block_lines)

    timestamp_ratio = float(timestamp_hits) / float(sampled_lines) if sampled_lines else 0.0

    manifest_data = {
        "file_path": str(target),
        "size_bytes": size_bytes,
        "mtime_ns": mtime_ns,
        "encoding": encoding,
        "is_binary": False,
        "quick_fingerprint": quick_fp,
        "cache_key": cache_key,
        "line_count": line_count,
        "offsets_path": str(offsets_path),
        "hashes_path": str(hashes_path),
        "chunk_hashes": chunk_hashes,
        "chunk_line_counts": chunk_line_counts,
        "log_timestamp_ratio": timestamp_ratio,
        "updated_at": time.time(),
    }

    cache_manager.save_manifest(path_key, manifest_data)
    if on_progress:
        on_progress("indexing", size_bytes, size_bytes)
    return _manifest_to_index(manifest_data), False


def read_hash_slice(index: IndexReference, start: int, end: int) -> array:
    clamped_start = max(0, min(start, index.line_count))
    clamped_end = max(clamped_start, min(end, index.line_count))
    count = clamped_end - clamped_start

    out = array("Q")
    if count == 0:
        return out

    with open(index.hashes_path, "rb") as fh:
        fh.seek(clamped_start * 8)
        data = fh.read(count * 8)
    out.frombytes(data)
    return out
