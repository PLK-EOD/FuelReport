"""GUI-neutral progress events shared by workflow and presentation layers."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable


@dataclass(frozen=True)
class ProgressUpdate:
    stage: str
    message: str
    state: str = "indeterminate"
    current: int | None = None
    total: int | None = None
    blocked: bool = False

    @property
    def percentage(self) -> int | None:
        if self.state == "completed":
            return 100
        if self.state != "determinate" or self.current is None or not self.total:
            return None
        return max(0, min(100, round(self.current * 100 / self.total)))

    @classmethod
    def indeterminate(cls, stage: str, message: str | None = None) -> "ProgressUpdate":
        return cls(stage, message or stage, "indeterminate")

    @classmethod
    def determinate(cls, stage: str, current: int, total: int, message: str | None = None) -> "ProgressUpdate":
        text = message or f"{stage} — {current} з {total}"
        return cls(stage, text, "determinate", current, total)

    @classmethod
    def completed(cls, message: str = "Готово", *, blocked: bool = False) -> "ProgressUpdate":
        return cls("Готово", message, "completed", 1, 1, blocked)

    @classmethod
    def failed(cls, message: str = "Не вдалося завершити операцію.") -> "ProgressUpdate":
        return cls("Помилка", message, "failed")


ProgressCallback = Callable[[ProgressUpdate], None]


def emit_progress(callback: ProgressCallback | None, update: ProgressUpdate) -> None:
    if callback is not None:
        callback(update)
