from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class PerformanceProfile:
    name: str
    chunk_lines: int
    collapse_equal_over: int
    medium_refine_max_lines: int
    large_refine_max_lines: int
    enable_char_refine: bool
    max_seq_lines: int


ULTRA_FAST = PerformanceProfile(
    name="ultra_fast",
    chunk_lines=4096,
    collapse_equal_over=120,
    medium_refine_max_lines=2500,
    large_refine_max_lines=300,
    enable_char_refine=False,
    max_seq_lines=120000,
)

BALANCED = PerformanceProfile(
    name="balanced",
    chunk_lines=2048,
    collapse_equal_over=400,
    medium_refine_max_lines=20000,
    large_refine_max_lines=2500,
    enable_char_refine=True,
    max_seq_lines=350000,
)

HIGH_ACCURACY = PerformanceProfile(
    name="high_accuracy",
    chunk_lines=1024,
    collapse_equal_over=800,
    medium_refine_max_lines=70000,
    large_refine_max_lines=9000,
    enable_char_refine=True,
    max_seq_lines=600000,
)


def profile_from_name(name: str) -> PerformanceProfile:
    normalized = (name or "").strip().lower().replace(" ", "_")
    if normalized in {"ultra", "ultra_fast", "fast"}:
        return ULTRA_FAST
    if normalized in {"high_accuracy", "accuracy", "high"}:
        return HIGH_ACCURACY
    return BALANCED


def select_profile(requested: str, max_file_size: int) -> tuple[PerformanceProfile, bool]:
    requested_normalized = (requested or "balanced").strip().lower().replace(" ", "_")

    if max_file_size > 1024 * 1024 * 1024:
        return ULTRA_FAST, requested_normalized != "ultra_fast"

    if requested_normalized in {"ultra", "ultra_fast", "fast"}:
        profile = ULTRA_FAST
    elif requested_normalized in {"high_accuracy", "accuracy", "high"}:
        profile = HIGH_ACCURACY
    else:
        profile = BALANCED

    downgraded = False
    if max_file_size > 500 * 1024 * 1024 and profile is HIGH_ACCURACY:
        profile = BALANCED
        downgraded = True

    return profile, downgraded
