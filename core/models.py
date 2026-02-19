from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Optional


@dataclass
class DiffOptions:
    ignore_case: bool = False
    ignore_whitespace: bool = False
    ignore_regex: str = ""
    ignore_timestamps: bool = False
    auto_ignore_timestamps: bool = True
    collapse_repeated_logs: bool = True
    structured_log_mode: bool = False
    profile: str = "balanced"
    chunk_size_mb: int = 8
    hex_preview_bytes: int = 256


@dataclass
class DiffSegment:
    segment_id: int
    status: str
    left_start: int
    right_start: int
    left_len: int
    right_len: int
    collapsed: bool = False
    lazy_refine: bool = False
    description: str = ""
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass
class DiffSummary:
    inserted: int = 0
    deleted: int = 0
    changed: int = 0
    unchanged: int = 0
    collapsed_equal_blocks: int = 0
    collapsed_change_blocks: int = 0


@dataclass
class PerformanceStats:
    duration_ms: float
    left_size_bytes: int
    right_size_bytes: int
    profile_used: str
    cache_hits: int = 0
    cache_misses: int = 0
    bytes_processed: int = 0
    peak_memory_bytes: int = 0


@dataclass
class IndexReference:
    file_path: str
    size_bytes: int
    mtime_ns: int
    encoding: str
    is_binary: bool
    quick_fingerprint: str
    cache_key: str
    line_count: int
    offsets_path: str
    hashes_path: str
    chunk_hashes: list[int] = field(default_factory=list)
    chunk_line_counts: list[int] = field(default_factory=list)
    log_timestamp_ratio: float = 0.0


@dataclass
class CellChange:
    sheet: str
    cell: str
    old_value: str
    new_value: str
    change_type: str


@dataclass
class SheetSummary:
    sheet: str
    checksum_left: str
    checksum_right: str
    inserted_cells: int
    deleted_cells: int
    changed_cells: int
    inserted_rows: int
    deleted_rows: int
    inserted_cols: int
    deleted_cols: int
    skipped_as_identical: bool = False


@dataclass
class ComparisonResult:
    session_id: str
    comparison_kind: str
    display_mode: str
    left_path: str
    right_path: str
    segments: list[DiffSegment]
    summary: DiffSummary
    stats: PerformanceStats
    left_index: Optional[IndexReference] = None
    right_index: Optional[IndexReference] = None
    cell_changes: list[CellChange] = field(default_factory=list)
    sheet_summaries: list[SheetSummary] = field(default_factory=list)
    change_anchors: list[int] = field(default_factory=list)
    options: DiffOptions = field(default_factory=DiffOptions)
    binary_preview_left: str = ""
    binary_preview_right: str = ""
    phase: str = "completed"
    error: str = ""
    metadata: dict[str, Any] = field(default_factory=dict)
