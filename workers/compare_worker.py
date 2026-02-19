from __future__ import annotations

import os
import time
import traceback
from multiprocessing import Event, Queue
from typing import Any

from core.errors import ComparisonCancelled
from core.models import DiffOptions
from core.pipeline import compare_files, serialize_result


def _memory_bytes() -> int:
    try:
        import psutil  # type: ignore

        return int(psutil.Process(os.getpid()).memory_info().rss)
    except Exception:
        return 0


def run_compare_worker(payload: dict[str, Any], output_queue: Queue, cancel_event: Event) -> None:
    started = time.perf_counter()

    def emit(event: dict[str, Any]) -> None:
        event.setdefault("memory_bytes", _memory_bytes())
        event.setdefault("elapsed_ms", (time.perf_counter() - started) * 1000)
        output_queue.put(event)

    def progress_callback(event: dict[str, Any]) -> None:
        emit(event)

    try:
        options = DiffOptions(**payload["options"])

        result = compare_files(
            left_path=payload["left_path"],
            right_path=payload["right_path"],
            options=options,
            excel_mode=payload.get("excel_mode", "rendered"),
            progress_callback=progress_callback,
            is_cancelled=cancel_event.is_set,
        )

        if cancel_event.is_set():
            emit({"type": "cancelled", "message": "Cancelled"})
            return

        emit(
            {
                "type": "result",
                "result": serialize_result(result),
            }
        )
    except ComparisonCancelled as exc:
        emit({"type": "cancelled", "message": str(exc)})
    except Exception as exc:
        emit(
            {
                "type": "error",
                "message": str(exc),
                "traceback": traceback.format_exc(limit=20),
            }
        )
