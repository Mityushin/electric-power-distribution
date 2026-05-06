from __future__ import annotations

import time
from pathlib import Path
from typing import Callable


def watch_file(path: Path, interval_seconds: float, on_change: Callable[[], None]) -> None:
    last_mtime: float | None = None
    while True:
        try:
            mtime = path.stat().st_mtime
            if last_mtime is not None and mtime != last_mtime:
                on_change()
            last_mtime = mtime
        except FileNotFoundError:
            pass
        time.sleep(interval_seconds)
