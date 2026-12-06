from __future__ import annotations

from collections.abc import Callable


ProgressCallback = Callable[[int, str], None]


def report_progress(
    callback: ProgressCallback | None,
    percent: int,
    message: str,
) -> None:
    if callback is not None:
        callback(max(0, min(100, percent)), message)
