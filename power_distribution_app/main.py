from __future__ import annotations

import errno
import threading
import webbrowser
from pathlib import Path

from .config import AppConfig
from .renderer import render_page
from .server import Handler, ThreadingServer
from .state import AppState
from .watcher import watch_file


def _render_and_store(config: AppConfig, state: AppState, silent: bool = False) -> None:
    result = render_page(config.excel_path)
    state.set_html(result.html)
    if result.ok:
        if not silent:
            print(f"  HTML обновлен ({len(state.get_html()) // 1024} KB)")
    else:
        print(f"  Ошибка генерации: {result.error}")


def run() -> None:
    config = AppConfig.from_env()
    state = AppState()

    print("Генерирую начальный HTML...")
    _render_and_store(config, state)

    def on_change() -> None:
        print("\nExcel изменился - пересчитываю...")
        _render_and_store(config, state)
        state.notify_reload()

    watcher = threading.Thread(
        target=watch_file,
        args=(Path(config.excel_path), config.watch_interval_seconds, on_change),
        daemon=True,
    )
    watcher.start()
    print(f"Слежу за: {config.excel_path}")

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
                print(f"  Порт {candidate_port} недоступен: {exc}")
                continue
            raise

    if server is None or selected_port is None:
        tried = ", ".join(str(p) for p in ports_to_try)
        raise SystemExit(f"Не удалось запустить сервер. Проверенные порты: {tried}")

    url = f"http://{config.host}:{selected_port}"
    print(f"Сервер запущен: {url} (Ctrl+C для остановки)\n")

    if config.open_browser:
        webbrowser.open(url)

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nСервер остановлен.")


if __name__ == "__main__":
    run()
