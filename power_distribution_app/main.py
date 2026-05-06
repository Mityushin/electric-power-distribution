from __future__ import annotations

import os
import errno
import threading
import time
import webbrowser
from pathlib import Path

from .config import AppConfig
from .logging_utils import get_logger
from .renderer import render_page
from .server import Handler, ThreadingServer
from .state import AppState
from .watcher import watch_file

logger = get_logger(__name__)


def _start_parent_watchdog() -> None:
    raw_parent_pid = os.getenv("POWER_DIST_PARENT_PID")
    if not raw_parent_pid:
        return
    try:
        parent_pid = int(raw_parent_pid)
    except ValueError:
        logger.warning("Некорректный POWER_DIST_PARENT_PID=%r", raw_parent_pid)
        return
    if parent_pid <= 1:
        return

    def watchdog() -> None:
        while True:
            try:
                os.kill(parent_pid, 0)
            except ProcessLookupError:
                logger.error("Родительский процесс %s завершился. Останавливаю сервер.", parent_pid)
                os._exit(0)
            except PermissionError:
                pass
            time.sleep(1.0)

    threading.Thread(target=watchdog, daemon=True).start()


def _render_and_store(config: AppConfig, state: AppState, silent: bool = False) -> None:
    result = render_page(config.excel_path)
    state.set_html(result.html)
    if result.ok:
        if not silent:
            logger.info("HTML обновлен (%s KB)", len(state.get_html()) // 1024)
    else:
        logger.error("Ошибка генерации: %s", result.error)


def run(open_browser: bool | None = None) -> None:
    _start_parent_watchdog()
    config = AppConfig.from_env()
    state = AppState()

    logger.info("Генерирую начальный HTML...")
    _render_and_store(config, state)

    def on_change() -> None:
        logger.info("Excel изменился - пересчитываю...")
        _render_and_store(config, state)
        state.notify_reload()

    watcher = threading.Thread(
        target=watch_file,
        args=(Path(config.excel_path), config.watch_interval_seconds, on_change),
        daemon=True,
    )
    watcher.start()
    logger.info("Слежу за: %s", config.excel_path)

    handler_cls = type("AppHandler", (Handler,), {})
    handler_cls.config = config
    handler_cls.state = state

    selected_port = None
    server = None
    ports_to_try = [config.port] + [p for p in config.fallback_ports if p != config.port]
    for candidate_port in ports_to_try:
        try:
            server = ThreadingServer((config.bind_host, candidate_port), handler_cls)
            selected_port = candidate_port
            break
        except OSError as exc:
            if exc.errno in (errno.EADDRINUSE, errno.EACCES, errno.EPERM):
                logger.warning("Порт %s недоступен: %s", candidate_port, exc)
                continue
            raise

    if server is None or selected_port is None:
        tried = ", ".join(str(p) for p in ports_to_try)
        raise SystemExit(f"Не удалось запустить сервер. Проверенные порты: {tried}")

    url = f"http://{config.host}:{selected_port}"
    logger.info("Сервер запущен: %s (Ctrl+C для остановки)", url)

    should_open_browser = config.open_browser if open_browser is None else open_browser
    if should_open_browser:
        webbrowser.open(url)

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        logger.info("Сервер остановлен.")


if __name__ == "__main__":
    run()
