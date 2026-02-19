from __future__ import annotations

import re
from typing import Optional

_TIMESTAMP_PREFIX = re.compile(
    r"^(\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}(?:[.,]\d+)?(?:Z|[+-]\d{2}:?\d{2})?|\d{2}:\d{2}:\d{2}(?:[.,]\d+)?)\s*"
)

_KEY_VALUE = re.compile(r"([A-Za-z0-9_.-]+)=([^\s]+)")


def normalize_line(
    text: str,
    ignore_case: bool,
    ignore_whitespace: bool,
    ignore_regex: Optional[re.Pattern[str]],
    ignore_timestamps: bool,
) -> Optional[str]:
    if ignore_regex and ignore_regex.search(text):
        return None

    normalized = text
    if ignore_timestamps:
        normalized = _TIMESTAMP_PREFIX.sub("", normalized)

    if ignore_whitespace:
        normalized = re.sub(r"\s+", "", normalized)
    if ignore_case:
        normalized = normalized.casefold()

    return normalized


def parse_key_value_pairs(line: str) -> dict[str, str]:
    return {match.group(1): match.group(2) for match in _KEY_VALUE.finditer(line)}
