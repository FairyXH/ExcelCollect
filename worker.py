"""后台合并线程与队列消息。"""
from __future__ import annotations

import queue
import threading
import traceback
from dataclasses import dataclass
from typing import Any

from merger import ExcelMerger, MergeOptions


@dataclass(frozen=True)
class WorkerRequest:
    folder: str
    options: MergeOptions


class MergeWorker:
    def __init__(self, request: WorkerRequest, output_queue: queue.Queue[dict[str, Any]]) -> None:
        self.request = request
        self.output_queue = output_queue
        self.thread = threading.Thread(target=self._run, name="excel-merge-worker", daemon=True)

    def start(self) -> None:
        self.thread.start()

    def _emit(self, payload: dict[str, Any]) -> None:
        self.output_queue.put(payload)

    def _run(self) -> None:
        try:
            merger = ExcelMerger(
                self.request.options,
                log=lambda level, message: self._emit({"type": "log", "level": level, "message": message}),
                progress=lambda value, message: self._emit({"type": "progress", "value": value, "message": message}),
            )
            self._emit({"type": "done", "result": merger.run(self.request.folder)})
        except Exception as exc:
            self._emit({"type": "error", "message": str(exc), "traceback": traceback.format_exc()})
