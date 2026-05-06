from __future__ import annotations

import time
from pathlib import Path
from typing import Callable

from .logging_utils import get_logger

logger = get_logger(__name__)


def watch_file(path: Path, interval_seconds: float, on_change: Callable[[], None]) -> None:
    last_mtime: float | None = None
    file_missing_reported = False
    while True:
        try:
            mtime = path.stat().st_mtime
            if last_mtime is not None and mtime != last_mtime:
                on_change()
            last_mtime = mtime
            file_missing_reported = False
        except FileNotFoundError:
            if not file_missing_reported:
                logger.warning("Файл не найден, продолжаю ожидание: %s", path)
                file_missing_reported = True
        time.sleep(interval_seconds)
