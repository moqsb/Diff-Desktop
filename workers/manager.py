from __future__ import annotations

import queue
import time
import uuid
import multiprocessing as mp
from dataclasses import dataclass
from typing import Any

from .compare_worker import run_compare_worker


@dataclass
class _JobHandle:
    process: Any
    queue: Any
    cancel_event: Any
    created_at: float


class WorkerManager:
    def __init__(self) -> None:
        methods = mp.get_all_start_methods()
        method = "spawn" if "spawn" in methods else methods[0]
        self._ctx = mp.get_context(method)
        self._jobs: dict[str, _JobHandle] = {}

    def start_compare(self, payload: dict[str, Any]) -> str:
        job_id = str(uuid.uuid4())
        out_queue = self._ctx.Queue()
        cancel_event = self._ctx.Event()
        process = self._ctx.Process(
            target=run_compare_worker,
            args=(payload, out_queue, cancel_event),
            daemon=True,
        )
        process.start()

        self._jobs[job_id] = _JobHandle(
            process=process,
            queue=out_queue,
            cancel_event=cancel_event,
            created_at=time.time(),
        )
        return job_id

    def poll(self, job_id: str) -> list[dict[str, Any]]:
        handle = self._jobs.get(job_id)
        if handle is None:
            return []

        events: list[dict[str, Any]] = []
        while True:
            try:
                events.append(handle.queue.get_nowait())
            except queue.Empty:
                break

        if not handle.process.is_alive():
            terminal_seen = any(event.get("type") in {"result", "error", "cancelled"} for event in events)
            if not terminal_seen:
                events.append(
                    {
                        "type": "error",
                        "message": "Worker exited unexpectedly.",
                    }
                )
        return events

    def cancel(self, job_id: str) -> bool:
        handle = self._jobs.get(job_id)
        if handle is None:
            return False

        handle.cancel_event.set()
        handle.process.join(timeout=1.0)
        if handle.process.is_alive():
            handle.process.terminate()
            handle.process.join(timeout=1.0)

        return True

    def remove(self, job_id: str) -> None:
        handle = self._jobs.pop(job_id, None)
        if handle is None:
            return

        if handle.process.is_alive():
            handle.cancel_event.set()
            handle.process.terminate()
            handle.process.join(timeout=1.0)

        handle.queue.close()

    def cleanup_stale(self, max_age_seconds: int = 1800) -> None:
        now = time.time()
        stale = [job_id for job_id, handle in self._jobs.items() if now - handle.created_at > max_age_seconds]
        for job_id in stale:
            self.remove(job_id)
