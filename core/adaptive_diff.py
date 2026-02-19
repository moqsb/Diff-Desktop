from __future__ import annotations

import re
from array import array
from dataclasses import replace
from difflib import SequenceMatcher
from typing import Callable, Optional

from .errors import ComparisonCancelled
from .hash_utils import hash64_bytes
from .line_accessor import MappedLineAccessor
from .line_index import read_hash_slice
from .log_utils import normalize_line
from .models import DiffOptions, DiffSegment, DiffSummary, IndexReference
from .profiles import PerformanceProfile

CancelFn = Callable[[], bool]
ProgressFn = Callable[[str, int, int], None]

_IGNORED_HASH = hash64_bytes(b"<IGNORED_LINE>")


def segment_row_count(segment: DiffSegment) -> int:
    if segment.collapsed:
        return 1
    if segment.status in {"equal", "equal_block"}:
        return max(0, segment.left_len)
    if segment.status == "inserted":
        return max(0, segment.right_len)
    if segment.status == "deleted":
        return max(0, segment.left_len)
    return max(segment.left_len, segment.right_len)


def compare_text_indexes(
    left_index: IndexReference,
    right_index: IndexReference,
    options: DiffOptions,
    profile: PerformanceProfile,
    on_progress: Optional[ProgressFn] = None,
    is_cancelled: Optional[CancelFn] = None,
) -> tuple[list[DiffSegment], DiffSummary, list[int]]:
    if is_cancelled and is_cancelled():
        raise ComparisonCancelled("Cancelled before diff")

    left_size = left_index.size_bytes
    right_size = right_index.size_bytes
    max_size = max(left_size, right_size)

    if (
        left_index.quick_fingerprint == right_index.quick_fingerprint
        and left_index.line_count == right_index.line_count
        and left_size == right_size
    ):
        segments = [
            DiffSegment(
                segment_id=0,
                status="equal_block",
                left_start=0,
                right_start=0,
                left_len=left_index.line_count,
                right_len=right_index.line_count,
                collapsed=True,
                description=f"Files are identical ({left_index.line_count} lines)",
            )
        ]
        summary = summarize_segments(segments)
        return segments, summary, []

    if on_progress:
        on_progress("aligning", 0, max_size)

    if max_size < 5 * 1024 * 1024:
        strategy = "small"
    elif max_size < 50 * 1024 * 1024:
        strategy = "medium"
    elif max_size <= 1024 * 1024 * 1024:
        strategy = "large"
    else:
        strategy = "ultra"

    if profile.name == "ultra_fast" and strategy != "small":
        strategy = "ultra"

    left_accessor = MappedLineAccessor(left_index)
    right_accessor = MappedLineAccessor(right_index)

    try:
        if strategy == "small":
            segments = _diff_line_ranges(
                left_index,
                right_index,
                left_accessor,
                right_accessor,
                0,
                left_index.line_count,
                0,
                right_index.line_count,
                options,
                profile,
                collapse_equal=False,
                allow_coarse=False,
                is_cancelled=is_cancelled,
            )
        elif strategy == "medium":
            segments = _diff_line_ranges(
                left_index,
                right_index,
                left_accessor,
                right_accessor,
                0,
                left_index.line_count,
                0,
                right_index.line_count,
                options,
                profile,
                collapse_equal=True,
                allow_coarse=True,
                is_cancelled=is_cancelled,
            )
        else:
            segments = _large_or_ultra_diff(
                left_index,
                right_index,
                left_accessor,
                right_accessor,
                options,
                profile,
                ultra=(strategy == "ultra"),
                on_progress=on_progress,
                is_cancelled=is_cancelled,
            )
    finally:
        left_accessor.close()
        right_accessor.close()

    segments = _merge_adjacent(segments)
    if options.collapse_repeated_logs and (left_index.log_timestamp_ratio >= 0.25 or right_index.log_timestamp_ratio >= 0.25):
        segments = _collapse_repeated_equal_runs(segments, left_index, min_run=8)
    segments = _assign_ids(segments)

    summary = summarize_segments(segments)
    anchors = compute_change_anchors(segments)

    if on_progress:
        on_progress("diffing", max_size, max_size)

    return segments, summary, anchors


def refine_segment(
    left_index: IndexReference,
    right_index: IndexReference,
    segment: DiffSegment,
    options: DiffOptions,
    profile: PerformanceProfile,
    is_cancelled: Optional[CancelFn] = None,
) -> list[DiffSegment]:
    if segment.status not in {"changed", "change_block"}:
        return [segment]

    left_accessor = MappedLineAccessor(left_index)
    right_accessor = MappedLineAccessor(right_index)
    try:
        refined = _diff_line_ranges(
            left_index,
            right_index,
            left_accessor,
            right_accessor,
            segment.left_start,
            segment.left_start + segment.left_len,
            segment.right_start,
            segment.right_start + segment.right_len,
            options,
            profile,
            collapse_equal=False,
            allow_coarse=False,
            is_cancelled=is_cancelled,
        )
    finally:
        left_accessor.close()
        right_accessor.close()

    refined = _merge_adjacent(refined)
    return _assign_ids(refined)


def summarize_segments(segments: list[DiffSegment]) -> DiffSummary:
    summary = DiffSummary()
    for segment in segments:
        if segment.status in {"equal", "equal_block"}:
            summary.unchanged += segment.left_len
            if segment.collapsed:
                summary.collapsed_equal_blocks += 1
            continue

        if segment.status == "inserted":
            summary.inserted += segment.right_len
            continue

        if segment.status == "deleted":
            summary.deleted += segment.left_len
            continue

        pair = min(segment.left_len, segment.right_len)
        summary.changed += pair
        if segment.left_len > segment.right_len:
            summary.deleted += segment.left_len - segment.right_len
        elif segment.right_len > segment.left_len:
            summary.inserted += segment.right_len - segment.left_len

        if segment.collapsed:
            summary.collapsed_change_blocks += 1

    return summary


def compute_change_anchors(segments: list[DiffSegment]) -> list[int]:
    anchors: list[int] = []
    row_cursor = 0
    for segment in segments:
        if segment.status not in {"equal", "equal_block"}:
            anchors.append(row_cursor)
        row_cursor += segment_row_count(segment)
    return anchors


def _large_or_ultra_diff(
    left_index: IndexReference,
    right_index: IndexReference,
    left_accessor: MappedLineAccessor,
    right_accessor: MappedLineAccessor,
    options: DiffOptions,
    profile: PerformanceProfile,
    ultra: bool,
    on_progress: Optional[ProgressFn],
    is_cancelled: Optional[CancelFn],
) -> list[DiffSegment]:
    left_chunks = left_index.chunk_hashes
    right_chunks = right_index.chunk_hashes

    if not left_chunks and not right_chunks:
        return []

    left_offsets = _chunk_line_offsets(left_index.chunk_line_counts)
    right_offsets = _chunk_line_offsets(right_index.chunk_line_counts)

    matcher = SequenceMatcher(a=left_chunks, b=right_chunks, autojunk=True)
    chunk_opcodes = matcher.get_opcodes()

    segments: list[DiffSegment] = []

    for tag, i1, i2, j1, j2 in chunk_opcodes:
        if is_cancelled and is_cancelled():
            raise ComparisonCancelled("Cancelled while aligning chunks")

        left_start = left_offsets[i1]
        left_end = left_offsets[i2]
        right_start = right_offsets[j1]
        right_end = right_offsets[j2]

        left_len = left_end - left_start
        right_len = right_end - right_start

        if tag == "equal":
            segments.append(
                DiffSegment(
                    segment_id=0,
                    status="equal_block",
                    left_start=left_start,
                    right_start=right_start,
                    left_len=left_len,
                    right_len=right_len,
                    collapsed=True,
                    description=f"{left_len} identical lines",
                )
            )
            continue

        max_island = max(left_len, right_len)
        can_refine = (not ultra) and (max_island <= profile.large_refine_max_lines)

        if can_refine:
            refined = _diff_line_ranges(
                left_index,
                right_index,
                left_accessor,
                right_accessor,
                left_start,
                left_end,
                right_start,
                right_end,
                options,
                profile,
                collapse_equal=True,
                allow_coarse=True,
                is_cancelled=is_cancelled,
            )
            segments.extend(refined)
        else:
            segments.append(
                DiffSegment(
                    segment_id=0,
                    status="change_block",
                    left_start=left_start,
                    right_start=right_start,
                    left_len=left_len,
                    right_len=right_len,
                    collapsed=True,
                    lazy_refine=not ultra,
                    description=(
                        "Ultra Fast coarse block"
                        if ultra
                        else f"Large changed island ({left_len} vs {right_len} lines)"
                    ),
                )
            )

    if on_progress:
        on_progress("aligning", max(left_index.size_bytes, right_index.size_bytes), max(left_index.size_bytes, right_index.size_bytes))

    return segments


def _chunk_line_offsets(chunk_sizes: list[int]) -> list[int]:
    offsets = [0]
    running = 0
    for size in chunk_sizes:
        running += size
        offsets.append(running)
    return offsets


def _diff_line_ranges(
    left_index: IndexReference,
    right_index: IndexReference,
    left_accessor: MappedLineAccessor,
    right_accessor: MappedLineAccessor,
    left_start: int,
    left_end: int,
    right_start: int,
    right_end: int,
    options: DiffOptions,
    profile: PerformanceProfile,
    collapse_equal: bool,
    allow_coarse: bool,
    is_cancelled: Optional[CancelFn],
) -> list[DiffSegment]:
    left_len = max(0, left_end - left_start)
    right_len = max(0, right_end - right_start)

    if left_len == 0 and right_len == 0:
        return []

    if allow_coarse and max(left_len, right_len) > profile.max_seq_lines:
        return [
            DiffSegment(
                segment_id=0,
                status="change_block",
                left_start=left_start,
                right_start=right_start,
                left_len=left_len,
                right_len=right_len,
                collapsed=True,
                lazy_refine=True,
                description=f"Coarse block ({left_len} vs {right_len} lines)",
            )
        ]

    left_hashes = _get_hash_range(
        left_index,
        left_accessor,
        left_start,
        left_end,
        options,
        force_normalize=(left_len <= profile.medium_refine_max_lines),
    )
    right_hashes = _get_hash_range(
        right_index,
        right_accessor,
        right_start,
        right_end,
        options,
        force_normalize=(right_len <= profile.medium_refine_max_lines),
    )

    if allow_coarse and len(left_hashes) * len(right_hashes) > 40_000_000_000:
        return [
            DiffSegment(
                segment_id=0,
                status="change_block",
                left_start=left_start,
                right_start=right_start,
                left_len=left_len,
                right_len=right_len,
                collapsed=True,
                lazy_refine=True,
                description="Guarded coarse block",
            )
        ]

    matcher = SequenceMatcher(a=left_hashes, b=right_hashes, autojunk=True)
    opcodes = matcher.get_opcodes()

    segments: list[DiffSegment] = []
    ignore_equal_threshold = profile.collapse_equal_over if collapse_equal else 1_000_000_000

    for tag, i1, i2, j1, j2 in opcodes:
        if is_cancelled and is_cancelled():
            raise ComparisonCancelled("Cancelled while diffing lines")

        abs_left_start = left_start + i1
        abs_right_start = right_start + j1
        abs_left_len = i2 - i1
        abs_right_len = j2 - j1

        if tag == "equal":
            collapsed = collapse_equal and abs_left_len >= ignore_equal_threshold
            segments.append(
                DiffSegment(
                    segment_id=0,
                    status="equal_block" if collapsed else "equal",
                    left_start=abs_left_start,
                    right_start=abs_right_start,
                    left_len=abs_left_len,
                    right_len=abs_right_len,
                    collapsed=collapsed,
                    description=(f"{abs_left_len} identical lines" if collapsed else ""),
                )
            )
        elif tag == "insert":
            segments.append(
                DiffSegment(
                    segment_id=0,
                    status="inserted",
                    left_start=abs_left_start,
                    right_start=abs_right_start,
                    left_len=0,
                    right_len=abs_right_len,
                )
            )
        elif tag == "delete":
            segments.append(
                DiffSegment(
                    segment_id=0,
                    status="deleted",
                    left_start=abs_left_start,
                    right_start=abs_right_start,
                    left_len=abs_left_len,
                    right_len=0,
                )
            )
        else:
            too_big = allow_coarse and max(abs_left_len, abs_right_len) > profile.medium_refine_max_lines
            segments.append(
                DiffSegment(
                    segment_id=0,
                    status="change_block" if too_big else "changed",
                    left_start=abs_left_start,
                    right_start=abs_right_start,
                    left_len=abs_left_len,
                    right_len=abs_right_len,
                    collapsed=too_big,
                    lazy_refine=too_big,
                    description=(
                        f"Large replacement ({abs_left_len} vs {abs_right_len} lines)"
                        if too_big
                        else ""
                    ),
                )
            )

    return segments


def _get_hash_range(
    index: IndexReference,
    accessor: MappedLineAccessor,
    start: int,
    end: int,
    options: DiffOptions,
    force_normalize: bool,
) -> array:
    should_normalize = force_normalize or options.ignore_case or options.ignore_whitespace or bool(options.ignore_regex)
    should_ignore_ts = options.ignore_timestamps or (options.auto_ignore_timestamps and index.log_timestamp_ratio >= 0.55)

    if not should_normalize and not should_ignore_ts:
        return read_hash_slice(index, start, end)

    pattern = re.compile(options.ignore_regex) if options.ignore_regex else None
    result = array("Q")
    for _, line in accessor.iter_lines(start, end):
        normalized = normalize_line(
            line,
            ignore_case=options.ignore_case,
            ignore_whitespace=options.ignore_whitespace,
            ignore_regex=pattern,
            ignore_timestamps=should_ignore_ts,
        )
        if normalized is None:
            result.append(_IGNORED_HASH)
        else:
            result.append(hash64_bytes(normalized.encode("utf-8", errors="replace")))
    return result


def _assign_ids(segments: list[DiffSegment]) -> list[DiffSegment]:
    return [replace(segment, segment_id=index) for index, segment in enumerate(segments)]


def _merge_adjacent(segments: list[DiffSegment]) -> list[DiffSegment]:
    if not segments:
        return []

    merged: list[DiffSegment] = [segments[0]]
    for segment in segments[1:]:
        prev = merged[-1]
        contiguous_left = prev.left_start + prev.left_len == segment.left_start
        contiguous_right = prev.right_start + prev.right_len == segment.right_start
        compatible = (
            prev.status == segment.status
            and prev.collapsed == segment.collapsed
            and prev.lazy_refine == segment.lazy_refine
            and contiguous_left
            and contiguous_right
        )
        if compatible:
            merged[-1] = replace(
                prev,
                left_len=prev.left_len + segment.left_len,
                right_len=prev.right_len + segment.right_len,
                description=prev.description or segment.description,
            )
        else:
            merged.append(segment)

    return merged


def _collapse_repeated_equal_runs(
    segments: list[DiffSegment],
    left_index: IndexReference,
    min_run: int,
) -> list[DiffSegment]:
    collapsed: list[DiffSegment] = []
    for segment in segments:
        if (
            segment.status in {"equal", "equal_block"}
            and not segment.collapsed
            and segment.left_len >= min_run
        ):
            hashes = read_hash_slice(
                left_index,
                segment.left_start,
                segment.left_start + segment.left_len,
            )
            if hashes and all(value == hashes[0] for value in hashes):
                collapsed.append(
                    replace(
                        segment,
                        status="equal_block",
                        collapsed=True,
                        description=f"{segment.left_len} repeated identical log lines collapsed",
                    )
                )
                continue
        collapsed.append(segment)
    return collapsed
