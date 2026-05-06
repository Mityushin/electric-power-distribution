from __future__ import annotations

import http.server
import time
from socketserver import ThreadingMixIn

from .config import AppConfig
from .logging_utils import get_logger
from .state import AppState

logger = get_logger(__name__)


class ThreadingServer(ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True


class Handler(http.server.BaseHTTPRequestHandler):
    config: AppConfig
    state: AppState

    def do_GET(self) -> None:  # noqa: N802
        if self.path == "/events":
            self._handle_events()
            return

        data = self.state.get_html()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _handle_events(self) -> None:
        self.send_response(200)
        self.send_header("Content-Type", "text/event-stream")
        self.send_header("Cache-Control", "no-cache")
        self.send_header("Connection", "keep-alive")
        self.end_headers()

        queue: list[str] = []
        with self.state.queue_lock:
            self.state.queues.append(queue)

        try:
            last_heartbeat = time.time()
            while True:
                if queue:
                    self.wfile.write(b"data: reload\\n\\n")
                    self.wfile.flush()
                    queue.clear()
                elif time.time() - last_heartbeat > self.config.heartbeat_seconds:
                    self.wfile.write(b": heartbeat\\n\\n")
                    self.wfile.flush()
                    last_heartbeat = time.time()
                time.sleep(self.config.sse_poll_seconds)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            logger.debug("SSE client disconnected")
        except Exception:
            logger.exception("Unexpected SSE loop error")
        finally:
            with self.state.queue_lock:
                if queue in self.state.queues:
                    self.state.queues.remove(queue)

    def log_message(self, fmt: str, *args) -> None:
        return
