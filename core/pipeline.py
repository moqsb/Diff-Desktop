from __future__ import annotations

import hashlib
import os
import tempfile
import time
import uuid
from dataclasses import asdict
from pathlib import Path
from typing import Callable, Optional

from cache import CacheManager

from .adaptive_diff import compare_text_indexes, compute_change_anchors, segment_row_count, summarize_segments
from .docx_stream import extract_docx_to_text_file
from .errors import ComparisonCancelled
from .excel_diff import compare_excel_workbooks, extract_xlsx_to_text_file
from .file_types import detect_file_type
from .line_accessor import MappedLineAccessor
from .line_index import build_or_load_index, read_hash_slice
from .models import (
    ComparisonResult,
    DiffOptions,
    DiffSegment,
    DiffSummary,
    PerformanceStats,
)
from .profiles import select_profile

ProgressCallback = Callable[[dict], None]
CancelFn = Callable[[], bool]


def _emit_progress(
    callback: Optional[ProgressCallback],
    phase: str,
    processed: int,
    total: int,
    **extra,
) -> None:
    if not callback:
        return
    payload = {
        "type": "progress",
        "phase": phase,
        "processed": int(max(0, processed)),
        "total": int(max(1, total)),
    }
    payload.update(extra)
    callback(payload)


def _ensure_exists(path: str) -> None:
    if not Path(path).exists():
        raise FileNotFoundError(f"File not found: {path}")


def _temp_extraction_path(cache_manager: CacheManager, original_path: str, suffix: str) -> str:
    target = Path(original_path).resolve()
    stat = target.stat()
    key = hashlib.sha1(f"{target}:{stat.st_size}:{stat.st_mtime_ns}".encode("utf-8")).hexdigest()
    path = cache_manager.tmp_dir / f"extract_{key}{suffix}"
    return str(path)


def compare_files(
    left_path: str,
    right_path: str,
    options: DiffOptions,
    excel_mode: str = "rendered",
    progress_callback: Optional[ProgressCallback] = None,
    is_cancelled: Optional[CancelFn] = None,
) -> ComparisonResult:
    started = time.perf_counter()
    cache_manager = CacheManager()

    _ensure_exists(left_path)
    _ensure_exists(right_path)

    left_abs = str(Path(left_path).resolve())
    right_abs = str(Path(right_path).resolve())
    left_size = Path(left_abs).stat().st_size
    right_size = Path(right_abs).stat().st_size
    max_size = max(left_size, right_size)

    profile, downgraded = select_profile(options.profile, max_size)

    cache_hits = 0
    cache_misses = 0
    bytes_processed = 0

    _emit_progress(progress_callback, "indexing", 0, max_size or 1, profile=profile.name)

    left_type = detect_file_type(left_abs)
    right_type = detect_file_type(right_abs)

    if left_type == "xlsx" and right_type == "xlsx" and excel_mode == "cell":
        output = compare_excel_workbooks(
            left_abs,
            right_abs,
            on_progress=lambda phase, processed, total: _emit_progress(
                progress_callback,
                phase,
                processed,
                total,
                profile=profile.name,
            ),
            is_cancelled=is_cancelled,
        )

        segments: list[DiffSegment] = []
        for idx, change in enumerate(output.preview_changes):
            left_text = f"{change.sheet}!{change.cell}: {change.old_value}" if change.old_value else ""
            right_text = f"{change.sheet}!{change.cell}: {change.new_value}" if change.new_value else ""
            segments.append(
                DiffSegment(
                    segment_id=idx,
                    status=change.change_type,
                    left_start=idx,
                    right_start=idx,
                    left_len=1 if left_text else 0,
                    right_len=1 if right_text else 0,
                    metadata={"left_text": left_text, "right_text": right_text, "sheet": change.sheet, "cell": change.cell},
                )
            )

        summary = summarize_segments(segments)
        anchors = compute_change_anchors(segments)

        duration_ms = (time.perf_counter() - started) * 1000
        stats = PerformanceStats(
            duration_ms=duration_ms,
            left_size_bytes=left_size,
            right_size_bytes=right_size,
            profile_used=profile.name,
            cache_hits=cache_hits,
            cache_misses=cache_misses,
            bytes_processed=left_size + right_size,
            peak_memory_bytes=MappedLineAccessor.estimate_memory_bytes(),
        )

        return ComparisonResult(
            session_id=str(uuid.uuid4()),
            comparison_kind="excel",
            display_mode="excel_cell",
            left_path=left_abs,
            right_path=right_abs,
            segments=segments,
            summary=summary,
            stats=stats,
            cell_changes=output.preview_changes,
            sheet_summaries=output.sheet_summaries,
            change_anchors=anchors,
            options=options,
            metadata={
                "profile_downgraded": downgraded,
                "strategy": "excel_cell",
                "excel_changes_csv": output.all_changes_csv,
            },
        )

    left_text_path = left_abs
    right_text_path = right_abs
    comparison_kind = "text"
    extraction_meta: dict[str, object] = {}

    if left_type == "docx":
        comparison_kind = "docx"
        left_text_path = _temp_extraction_path(cache_manager, left_abs, ".docx.txt")
        if not Path(left_text_path).exists():
            extract_meta = extract_docx_to_text_file(
                left_abs,
                left_text_path,
                on_progress=lambda phase, processed, total: _emit_progress(progress_callback, phase, processed, total, side="left"),
                is_cancelled=is_cancelled,
            )
            extraction_meta["left_docx"] = extract_meta

    if right_type == "docx":
        comparison_kind = "docx"
        right_text_path = _temp_extraction_path(cache_manager, right_abs, ".docx.txt")
        if not Path(right_text_path).exists():
            extract_meta = extract_docx_to_text_file(
                right_abs,
                right_text_path,
                on_progress=lambda phase, processed, total: _emit_progress(progress_callback, phase, processed, total, side="right"),
                is_cancelled=is_cancelled,
            )
            extraction_meta["right_docx"] = extract_meta

    if left_type == "xlsx" and excel_mode == "rendered":
        comparison_kind = "excel"
        left_text_path = _temp_extraction_path(cache_manager, left_abs, ".xlsx.txt")
        if not Path(left_text_path).exists():
            extract_xlsx_to_text_file(
                left_abs,
                left_text_path,
                on_progress=lambda phase, processed, total: _emit_progress(progress_callback, phase, processed, total, side="left"),
                is_cancelled=is_cancelled,
            )

    if right_type == "xlsx" and excel_mode == "rendered":
        comparison_kind = "excel"
        right_text_path = _temp_extraction_path(cache_manager, right_abs, ".xlsx.txt")
        if not Path(right_text_path).exists():
            extract_xlsx_to_text_file(
                right_abs,
                right_text_path,
                on_progress=lambda phase, processed, total: _emit_progress(progress_callback, phase, processed, total, side="right"),
                is_cancelled=is_cancelled,
            )

    def _index_progress(side: str):
        def wrapper(phase: str, processed: int, total: int) -> None:
            nonlocal bytes_processed
            bytes_processed = max(bytes_processed, processed)
            _emit_progress(progress_callback, phase, processed, total, side=side, profile=profile.name)

        return wrapper

    left_index, left_cache_hit = build_or_load_index(
        left_text_path,
        cache_manager,
        chunk_size_bytes=max(4 * 1024 * 1024, min(16 * 1024 * 1024, options.chunk_size_mb * 1024 * 1024)),
        chunk_lines=profile.chunk_lines,
        on_progress=_index_progress("left"),
        is_cancelled=is_cancelled,
    )
    right_index, right_cache_hit = build_or_load_index(
        right_text_path,
        cache_manager,
        chunk_size_bytes=max(4 * 1024 * 1024, min(16 * 1024 * 1024, options.chunk_size_mb * 1024 * 1024)),
        chunk_lines=profile.chunk_lines,
        on_progress=_index_progress("right"),
        is_cancelled=is_cancelled,
    )

    cache_hits += int(left_cache_hit) + int(right_cache_hit)
    cache_misses += int(not left_cache_hit) + int(not right_cache_hit)

    if left_index.is_binary or right_index.is_binary:
        left_preview = ""
        right_preview = ""
        if options.hex_preview_bytes > 0:
            if left_index.is_binary:
                left_preview = MappedLineAccessor(left_index).get_hex_preview(options.hex_preview_bytes)
            if right_index.is_binary:
                right_preview = MappedLineAccessor(right_index).get_hex_preview(options.hex_preview_bytes)

        segment = DiffSegment(
            segment_id=0,
            status="binary",
            left_start=0,
            right_start=0,
            left_len=0,
            right_len=0,
            collapsed=True,
            description="Binary file detected. Text diff disabled.",
        )
        duration_ms = (time.perf_counter() - started) * 1000
        stats = PerformanceStats(
            duration_ms=duration_ms,
            left_size_bytes=left_size,
            right_size_bytes=right_size,
            profile_used=profile.name,
            cache_hits=cache_hits,
            cache_misses=cache_misses,
            bytes_processed=left_size + right_size,
            peak_memory_bytes=MappedLineAccessor.estimate_memory_bytes(),
        )
        return ComparisonResult(
            session_id=str(uuid.uuid4()),
            comparison_kind="binary",
            display_mode="binary",
            left_path=left_abs,
            right_path=right_abs,
            segments=[segment],
            summary=DiffSummary(),
            stats=stats,
            left_index=left_index,
            right_index=right_index,
            binary_preview_left=left_preview,
            binary_preview_right=right_preview,
            options=options,
            metadata={"profile_downgraded": downgraded, "strategy": "binary"},
        )

    _emit_progress(progress_callback, "aligning", 0, max_size or 1, profile=profile.name)
    segments, summary, anchors = compare_text_indexes(
        left_index,
        right_index,
        options,
        profile,
        on_progress=lambda phase, processed, total: _emit_progress(progress_callback, phase, processed, total, profile=profile.name),
        is_cancelled=is_cancelled,
    )

    row_count = sum(segment_row_count(segment) for segment in segments)

    moved_paragraph_candidates = 0
    if comparison_kind == "docx":
        deleted_hashes = set()
        inserted_hashes = set()
        for segment in segments:
            if segment.status == "deleted" and segment.left_len > 0:
                deleted_hashes.update(
                    read_hash_slice(
                        left_index,
                        segment.left_start,
                        segment.left_start + segment.left_len,
                    )
                )
            elif segment.status == "inserted" and segment.right_len > 0:
                inserted_hashes.update(
                    read_hash_slice(
                        right_index,
                        segment.right_start,
                        segment.right_start + segment.right_len,
                    )
                )
        moved_paragraph_candidates = len(deleted_hashes & inserted_hashes)

    duration_ms = (time.perf_counter() - started) * 1000
    stats = PerformanceStats(
        duration_ms=duration_ms,
        left_size_bytes=left_size,
        right_size_bytes=right_size,
        profile_used=profile.name,
        cache_hits=cache_hits,
        cache_misses=cache_misses,
        bytes_processed=max(bytes_processed, left_size + right_size),
        peak_memory_bytes=MappedLineAccessor.estimate_memory_bytes(),
    )

    _emit_progress(progress_callback, "completed", max_size, max_size, rows=row_count, profile=profile.name)

    return ComparisonResult(
        session_id=str(uuid.uuid4()),
        comparison_kind=comparison_kind,
        display_mode="rendered",
        left_path=left_abs,
        right_path=right_abs,
        segments=segments,
        summary=summary,
        stats=stats,
        left_index=left_index,
        right_index=right_index,
        change_anchors=anchors,
        options=options,
        metadata={
            "profile_downgraded": downgraded,
            "strategy": profile.name,
            "rows": row_count,
            "extraction": extraction_meta,
            "docx_moved_paragraph_candidates": moved_paragraph_candidates,
        },
    )


def serialize_result(result: ComparisonResult) -> dict:
    payload = asdict(result)
    return payload


def deserialize_result(payload: dict) -> ComparisonResult:
    from .models import (
        CellChange,
        DiffOptions,
        DiffSegment,
        DiffSummary,
        IndexReference,
        PerformanceStats,
        SheetSummary,
    )

    left_index = IndexReference(**payload["left_index"]) if payload.get("left_index") else None
    right_index = IndexReference(**payload["right_index"]) if payload.get("right_index") else None

    return ComparisonResult(
        session_id=payload["session_id"],
        comparison_kind=payload["comparison_kind"],
        display_mode=payload["display_mode"],
        left_path=payload["left_path"],
        right_path=payload["right_path"],
        segments=[DiffSegment(**segment) for segment in payload.get("segments", [])],
        summary=DiffSummary(**payload["summary"]),
        stats=PerformanceStats(**payload["stats"]),
        left_index=left_index,
        right_index=right_index,
        cell_changes=[CellChange(**change) for change in payload.get("cell_changes", [])],
        sheet_summaries=[SheetSummary(**summary) for summary in payload.get("sheet_summaries", [])],
        change_anchors=[int(value) for value in payload.get("change_anchors", [])],
        options=DiffOptions(**payload.get("options", {})),
        binary_preview_left=payload.get("binary_preview_left", ""),
        binary_preview_right=payload.get("binary_preview_right", ""),
        phase=payload.get("phase", "completed"),
        error=payload.get("error", ""),
        metadata=payload.get("metadata", {}),
    )
