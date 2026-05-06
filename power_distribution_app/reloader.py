from __future__ import annotations

import os
import signal
import subprocess
import sys
import time
from pathlib import Path

from .config import AppConfig
from .logging_utils import get_logger

logger = get_logger(__name__)


def _snapshot_py_files(base_dir: Path) -> dict[Path, float]:
    snapshot: dict[Path, float] = {}
    for path in base_dir.rglob("*.py"):
        if any(part in {".git", "__pycache__"} for part in path.parts):
            continue
        try:
            snapshot[path] = path.stat().st_mtime
        except FileNotFoundError:
            continue
    return snapshot


def _start_child(open_browser: bool) -> subprocess.Popen:
    env = os.environ.copy()
    if not open_browser:
        env["OPEN_BROWSER"] = "0"
    env["POWER_DIST_PARENT_PID"] = str(os.getpid())
    cmd = [sys.executable, "-m", "power_distribution_app", "serve"]
    logger.info("Запуск сервера: %s", " ".join(cmd))
    return subprocess.Popen(cmd, env=env)


def run_with_reload(interval_seconds: float, open_browser: bool) -> None:
    if interval_seconds <= 0:
        raise ValueError("--reload-interval must be > 0")

    config = AppConfig.from_env()
    base_dir = config.base_dir
    logger.info("Режим авто-перезапуска включен. Слежу за .py в %s", base_dir)

    child: subprocess.Popen | None = _start_child(open_browser=open_browser)
    previous = _snapshot_py_files(base_dir)

    try:
        while True:
            time.sleep(interval_seconds)
            current = _snapshot_py_files(base_dir)
            has_changes = current != previous
            if has_changes:
                changed_paths = sorted({p for p in current.keys() | previous.keys() if current.get(p) != previous.get(p)})
                if changed_paths:
                    rel = ", ".join(str(path.relative_to(base_dir)) for path in changed_paths[:3])
                    suffix = "..." if len(changed_paths) > 3 else ""
                    logger.info("Изменения кода: %s%s", rel, suffix)
                previous = current

                if child is not None and child.poll() is None:
                    child.terminate()
                    try:
                        child.wait(timeout=3)
                    except subprocess.TimeoutExpired:
                        child.kill()
                        child.wait()

                child = _start_child(open_browser=False)

            if child is not None and child.poll() is not None:
                if child.returncode == 0:
                    logger.warning("Сервер завершился, запускаю снова...")
                    child = _start_child(open_browser=False)
                else:
                    logger.error(
                        "Сервер завершился с ошибкой (код %s). Исправьте проблему и сохраните .py файл для повторного запуска.",
                        child.returncode,
                    )
                    child = None

            if child is None and has_changes:
                child = _start_child(open_browser=False)
    except KeyboardInterrupt:
        logger.info("Авто-перезапуск остановлен.")
        if child is not None and child.poll() is None:
            child.send_signal(signal.SIGINT)
            try:
                child.wait(timeout=2)
            except subprocess.TimeoutExpired:
                child.terminate()
