from __future__ import annotations

import bisect
import html
from collections import OrderedDict
from dataclasses import dataclass, field
from threading import RLock
from typing import Optional

from diff_match_patch import diff_match_patch

from core.adaptive_diff import refine_segment, segment_row_count, summarize_segments
from core.line_accessor import MappedLineAccessor
from core.log_utils import parse_key_value_pairs
from core.models import ComparisonResult, DiffSegment
from core.profiles import profile_from_name


@dataclass
class _SessionContext:
    result: ComparisonResult
    left_accessor: Optional[MappedLineAccessor]
    right_accessor: Optional[MappedLineAccessor]
    row_prefix: list[int]
    total_rows: int
    search_hits_cache: OrderedDict[str, list[int]] = field(default_factory=OrderedDict)
    search_text_cache: OrderedDict[int, str] = field(default_factory=OrderedDict)

    def close(self) -> None:
        if self.left_accessor:
            self.left_accessor.close()
        if self.right_accessor:
            self.right_accessor.close()


class ResultStore:
    def __init__(self, max_sessions: int = 12) -> None:
        self._lock = RLock()
        self._sessions: OrderedDict[str, _SessionContext] = OrderedDict()
        self._max_sessions = max_sessions
        self._search_hits_cache_limit = 20
        self._search_text_cache_limit = 12000

        self._char_dmp = diff_match_patch()
        self._char_dmp.Diff_Timeout = 0.2

    def put(self, result: ComparisonResult) -> None:
        with self._lock:
            left_accessor = MappedLineAccessor(result.left_index) if result.left_index and not result.left_index.is_binary else None
            right_accessor = MappedLineAccessor(result.right_index) if result.right_index and not result.right_index.is_binary else None

            prefix = [0]
            running = 0
            for segment in result.segments:
                running += segment_row_count(segment)
                prefix.append(running)

            self._sessions[result.session_id] = _SessionContext(
                result=result,
                left_accessor=left_accessor,
                right_accessor=right_accessor,
                row_prefix=prefix,
                total_rows=running,
            )
            self._sessions.move_to_end(result.session_id)

            while len(self._sessions) > self._max_sessions:
                _, evicted = self._sessions.popitem(last=False)
                evicted.close()

    def get(self, session_id: str) -> Optional[ComparisonResult]:
        with self._lock:
            context = self._sessions.get(session_id)
            return context.result if context else None

    def get_meta(self, session_id: str) -> dict:
        with self._lock:
            context = self._sessions.get(session_id)
            if context is None:
                raise KeyError(session_id)

            result = context.result
            return {
                "total_rows": context.total_rows,
                "summary": {
                    "inserted": result.summary.inserted,
                    "deleted": result.summary.deleted,
                    "changed": result.summary.changed,
                    "unchanged": result.summary.unchanged,
                    "collapsed_equal_blocks": result.summary.collapsed_equal_blocks,
                    "collapsed_change_blocks": result.summary.collapsed_change_blocks,
                },
                "stats": {
                    "duration_ms": result.stats.duration_ms,
                    "left_size_bytes": result.stats.left_size_bytes,
                    "right_size_bytes": result.stats.right_size_bytes,
                    "profile_used": result.stats.profile_used,
                    "cache_hits": result.stats.cache_hits,
                    "cache_misses": result.stats.cache_misses,
                    "bytes_processed": result.stats.bytes_processed,
                    "peak_memory_bytes": result.stats.peak_memory_bytes,
                },
                "comparison_kind": result.comparison_kind,
                "display_mode": result.display_mode,
                "change_anchors": result.change_anchors,
            }

    def get_rows(self, session_id: str, start: int, limit: int) -> tuple[list[dict], int]:
        with self._lock:
            context = self._sessions.get(session_id)
            if context is None:
                raise KeyError(session_id)

            start = max(0, start)
            limit = max(1, min(limit, 2000))
            end = min(context.total_rows, start + limit)

            rows = [self._serialize_row(context, row_index) for row_index in range(start, end)]
            return rows, context.total_rows

    def search_rows(
        self,
        session_id: str,
        query: str,
        max_hits: int = 5000,
        start_row: int = 0,
    ) -> list[int]:
        with self._lock:
            context = self._sessions.get(session_id)
            if context is None:
                raise KeyError(session_id)

            needle = query.casefold().strip()
            if not needle:
                return []

            cached_hits = context.search_hits_cache.get(needle)
            if cached_hits is not None:
                context.search_hits_cache.move_to_end(needle)
                start_at = max(0, start_row)
                if start_at <= 0:
                    return cached_hits[:max_hits]
                idx = bisect.bisect_left(cached_hits, start_at)
                return cached_hits[idx : idx + max_hits]

            hits: list[int] = []
            total_rows = context.total_rows
            row = max(0, start_row)

            while row < total_rows:
                if needle in self._row_search_text(context, row):
                    hits.append(row)
                    if len(hits) >= max_hits:
                        break
                row += 1

            if start_row <= 0:
                context.search_hits_cache[needle] = hits
                while len(context.search_hits_cache) > self._search_hits_cache_limit:
                    context.search_hits_cache.popitem(last=False)

            return hits

    def find_first_hit(self, session_id: str, query: str, start_row: int = 0) -> Optional[int]:
        with self._lock:
            context = self._sessions.get(session_id)
            if context is None:
                raise KeyError(session_id)

            needle = query.casefold().strip()
            if not needle:
                return None

            cached_hits = context.search_hits_cache.get(needle)
            start_at = max(0, start_row)
            if cached_hits is not None:
                context.search_hits_cache.move_to_end(needle)
                idx = bisect.bisect_left(cached_hits, start_at)
                if idx < len(cached_hits):
                    return cached_hits[idx]
                return None

            total_rows = context.total_rows
            row = start_at
            while row < total_rows:
                if needle in self._row_search_text(context, row):
                    return row
                row += 1
            return None

    def next_change(self, session_id: str, current_row: int) -> Optional[int]:
        with self._lock:
            context = self._sessions.get(session_id)
            if context is None:
                raise KeyError(session_id)

            anchors = context.result.change_anchors
            for anchor in anchors:
                if anchor > current_row:
                    return anchor
            return anchors[0] if anchors else None

    def prev_change(self, session_id: str, current_row: int) -> Optional[int]:
        with self._lock:
            context = self._sessions.get(session_id)
            if context is None:
                raise KeyError(session_id)

            anchors = context.result.change_anchors
            for anchor in reversed(anchors):
                if anchor < current_row:
                    return anchor
            return anchors[-1] if anchors else None

    def refine_segment(self, session_id: str, segment_id: int) -> bool:
        with self._lock:
            context = self._sessions.get(session_id)
            if context is None:
                raise KeyError(session_id)

            result = context.result
            segment = None
            for candidate in result.segments:
                if candidate.segment_id == segment_id:
                    segment = candidate
                    break

            if segment is None or not segment.lazy_refine or result.left_index is None or result.right_index is None:
                return False

            profile = profile_from_name(result.stats.profile_used)
            refined_segments = refine_segment(
                left_index=result.left_index,
                right_index=result.right_index,
                segment=segment,
                options=result.options,
                profile=profile,
                is_cancelled=None,
            )

            updated: list[DiffSegment] = []
            for existing in result.segments:
                if existing.segment_id == segment_id:
                    updated.extend(refined_segments)
                else:
                    updated.append(existing)

            for idx, seg in enumerate(updated):
                seg.segment_id = idx

            result.segments = updated
            result.summary = summarize_segments(updated)

            prefix = [0]
            running = 0
            anchors: list[int] = []
            for seg in updated:
                if seg.status not in {"equal", "equal_block"}:
                    anchors.append(running)
                running += segment_row_count(seg)
                prefix.append(running)

            result.change_anchors = anchors
            context.row_prefix = prefix
            context.total_rows = running
            context.search_hits_cache.clear()
            context.search_text_cache.clear()
            return True

    def close(self) -> None:
        with self._lock:
            for context in self._sessions.values():
                context.close()
            self._sessions.clear()

    def _serialize_row(self, context: _SessionContext, row_index: int, include_markup: bool = True) -> dict:
        segment_index = bisect.bisect_right(context.row_prefix, row_index) - 1
        if segment_index < 0:
            segment_index = 0
        segment = context.result.segments[segment_index]
        segment_row_offset = row_index - context.row_prefix[segment_index]

        left_text, right_text, left_no, right_no, status = self._row_content(context, segment, segment_row_offset)

        left_markup = html.escape(left_text)
        right_markup = html.escape(right_text)

        if include_markup and status == "changed" and left_text and right_text:
            if context.result.options.structured_log_mode:
                structured = self._structured_log_markup(left_text, right_text)
                if structured is not None:
                    left_markup, right_markup = structured
                else:
                    left_markup, right_markup = self._char_refine(left_text, right_text)
            else:
                left_markup, right_markup = self._char_refine(left_text, right_text)

        if include_markup and status == "inserted":
            right_markup = f'<span class="token-ins">{right_markup}</span>'
        if include_markup and status == "deleted":
            left_markup = f'<span class="token-del">{left_markup}</span>'

        return {
            "row_index": row_index,
            "status": status,
            "left_line_no": left_no,
            "right_line_no": right_no,
            "left_markup": left_markup,
            "right_markup": right_markup,
            "left_text": left_text,
            "right_text": right_text,
            "segment_id": segment.segment_id,
            "can_refine": bool(segment.lazy_refine),
        }

    def _row_search_text(self, context: _SessionContext, row_index: int) -> str:
        cached = context.search_text_cache.get(row_index)
        if cached is not None:
            context.search_text_cache.move_to_end(row_index)
            return cached

        segment_index = bisect.bisect_right(context.row_prefix, row_index) - 1
        if segment_index < 0:
            segment_index = 0
        segment = context.result.segments[segment_index]
        segment_row_offset = row_index - context.row_prefix[segment_index]

        left_text, right_text, _, _, _ = self._row_content(context, segment, segment_row_offset)
        searchable = f"{left_text}\n{right_text}".casefold()

        context.search_text_cache[row_index] = searchable
        while len(context.search_text_cache) > self._search_text_cache_limit:
            context.search_text_cache.popitem(last=False)
        return searchable

    def _row_content(
        self,
        context: _SessionContext,
        segment: DiffSegment,
        segment_row_offset: int,
    ) -> tuple[str, str, Optional[int], Optional[int], str]:
        left_accessor = context.left_accessor
        right_accessor = context.right_accessor

        if left_accessor is None and right_accessor is None:
            left_text = str(segment.metadata.get("left_text", ""))
            right_text = str(segment.metadata.get("right_text", ""))
            left_no = segment.left_start + 1 if segment.left_len else None
            right_no = segment.right_start + 1 if segment.right_len else None
            status = segment.status if segment.status in {"inserted", "deleted", "changed"} else "changed"
            return left_text, right_text, left_no, right_no, status

        if segment.status == "binary":
            return segment.description, segment.description, None, None, "changed"

        if segment.collapsed:
            if segment.status in {"equal", "equal_block"}:
                text = segment.description or f"{segment.left_len} identical lines collapsed"
                left_no = segment.left_start + 1 if segment.left_len else None
                right_no = segment.right_start + 1 if segment.right_len else None
                return text, text, left_no, right_no, "equal"

            text = segment.description or f"Changed block: left {segment.left_len} lines, right {segment.right_len} lines"
            if segment.lazy_refine:
                text = f"{text} (click refine)"
            left_no = segment.left_start + 1 if segment.left_len else None
            right_no = segment.right_start + 1 if segment.right_len else None
            return text, text, left_no, right_no, "changed"

        if segment.status in {"equal", "equal_block"}:
            left_idx = segment.left_start + segment_row_offset
            right_idx = segment.right_start + segment_row_offset
            left_text = left_accessor.get_line(left_idx) if left_accessor else ""
            right_text = right_accessor.get_line(right_idx) if right_accessor else ""
            return left_text, right_text, left_idx + 1, right_idx + 1, "equal"

        if segment.status == "inserted":
            right_idx = segment.right_start + segment_row_offset
            right_text = right_accessor.get_line(right_idx) if right_accessor else ""
            return "", right_text, None, right_idx + 1, "inserted"

        if segment.status == "deleted":
            left_idx = segment.left_start + segment_row_offset
            left_text = left_accessor.get_line(left_idx) if left_accessor else ""
            return left_text, "", left_idx + 1, None, "deleted"

        left_idx = segment.left_start + segment_row_offset if segment_row_offset < segment.left_len else None
        right_idx = segment.right_start + segment_row_offset if segment_row_offset < segment.right_len else None

        left_text = left_accessor.get_line(left_idx) if (left_accessor and left_idx is not None) else ""
        right_text = right_accessor.get_line(right_idx) if (right_accessor and right_idx is not None) else ""

        if left_idx is None:
            return "", right_text, None, (right_idx + 1 if right_idx is not None else None), "inserted"
        if right_idx is None:
            return left_text, "", (left_idx + 1 if left_idx is not None else None), None, "deleted"

        return left_text, right_text, left_idx + 1, right_idx + 1, "changed"

    def _char_refine(self, left_text: str, right_text: str) -> tuple[str, str]:
        if len(left_text) + len(right_text) > 4000:
            return html.escape(left_text), html.escape(right_text)

        diffs = self._char_dmp.diff_main(left_text, right_text, checklines=False)
        self._char_dmp.diff_cleanupSemanticLossless(diffs)

        left_parts: list[str] = []
        right_parts: list[str] = []

        for op, text in diffs:
            escaped = html.escape(text)
            if op == -1:
                left_parts.append(f'<span class="token-del">{escaped}</span>')
            elif op == 1:
                right_parts.append(f'<span class="token-ins">{escaped}</span>')
            else:
                left_parts.append(escaped)
                right_parts.append(escaped)

        return "".join(left_parts), "".join(right_parts)

    @staticmethod
    def _structured_log_markup(left_text: str, right_text: str) -> Optional[tuple[str, str]]:
        left_pairs = parse_key_value_pairs(left_text)
        right_pairs = parse_key_value_pairs(right_text)
        if not left_pairs or not right_pairs:
            return None

        def render(line: str, own: dict[str, str], other: dict[str, str], cls: str) -> str:
            markup = html.escape(line)
            for key, value in own.items():
                if other.get(key) != value:
                    token = html.escape(f"{key}={value}")
                    markup = markup.replace(token, f'<span class="{cls}">{token}</span>')
            return markup

        return render(left_text, left_pairs, right_pairs, "token-del"), render(right_text, right_pairs, left_pairs, "token-ins")
