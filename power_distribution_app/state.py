from __future__ import annotations

import threading
from dataclasses import dataclass, field


@dataclass
class AppState:
    html: bytes = b""
    html_lock: threading.Lock = field(default_factory=threading.Lock)
    queues: list[list[str]] = field(default_factory=list)
    queue_lock: threading.Lock = field(default_factory=threading.Lock)

    def set_html(self, html: str) -> None:
        with self.html_lock:
            self.html = html.encode("utf-8")

    def get_html(self) -> bytes:
        with self.html_lock:
            return self.html

    def notify_reload(self) -> None:
        with self.queue_lock:
            for q in self.queues:
                q.append("reload")
