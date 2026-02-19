from __future__ import annotations

import hashlib
from pathlib import Path

try:  # pragma: no cover - optional accelerator
    import xxhash  # type: ignore
except Exception:  # pragma: no cover
    xxhash = None

try:  # pragma: no cover - optional accelerator
    import blake3  # type: ignore
except Exception:  # pragma: no cover
    blake3 = None


def hash64_bytes(data: bytes) -> int:
    if xxhash is not None:
        return xxhash.xxh3_64_intdigest(data)
    if blake3 is not None:
        digest = blake3.blake3(data).digest(length=8)
        return int.from_bytes(digest, "little", signed=False)
    digest = hashlib.blake2b(data, digest_size=8).digest()
    return int.from_bytes(digest, "little", signed=False)


def mix_hash64(acc: int, value: int) -> int:
    # A lightweight hash combiner adapted for 64-bit integers.
    x = acc ^ (value + 0x9E3779B97F4A7C15 + ((acc << 6) & 0xFFFFFFFFFFFFFFFF) + (acc >> 2))
    return x & 0xFFFFFFFFFFFFFFFF


def quick_file_fingerprint(path: str, sample_size: int = 65536) -> str:
    file_path = Path(path)
    size = file_path.stat().st_size

    hasher = hashlib.blake2b(digest_size=16)
    hasher.update(size.to_bytes(8, "little", signed=False))

    with file_path.open("rb") as fh:
        first = fh.read(sample_size)
        hasher.update(first)

        if size > sample_size * 2:
            middle_offset = max(0, (size // 2) - (sample_size // 2))
            fh.seek(middle_offset)
            hasher.update(fh.read(sample_size))

        if size > sample_size:
            last_offset = max(0, size - sample_size)
            fh.seek(last_offset)
            hasher.update(fh.read(sample_size))

    return hasher.hexdigest()
