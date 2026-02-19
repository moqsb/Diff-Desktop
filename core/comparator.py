from __future__ import annotations

from typing import Callable, Optional

from .models import ComparisonResult, DiffOptions
from .pipeline import compare_files

ProgressCallback = Callable[[dict], None]
CancelFn = Callable[[], bool]


class CompareService:
    def compare(
        self,
        left_path: str,
        right_path: str,
        options: DiffOptions,
        excel_mode: str = "rendered",
        progress_callback: Optional[ProgressCallback] = None,
        is_cancelled: Optional[CancelFn] = None,
    ) -> ComparisonResult:
        return compare_files(
            left_path=left_path,
            right_path=right_path,
            options=options,
            excel_mode=excel_mode,
            progress_callback=progress_callback,
            is_cancelled=is_cancelled,
        )
