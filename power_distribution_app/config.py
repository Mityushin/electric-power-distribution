from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class AppConfig:
    base_dir: Path
    excel_path: Path
    host: str
    bind_host: str
    port: int
    fallback_ports: tuple[int, ...]
    heartbeat_seconds: float
    watch_interval_seconds: float
    sse_poll_seconds: float
    open_browser: bool

    def validate(self) -> "AppConfig":
        if not (1 <= self.port <= 65535):
            raise ValueError(f"PORT out of range: {self.port}")
        if any(p < 1 or p > 65535 for p in self.fallback_ports):
            raise ValueError(f"FALLBACK_PORTS contains invalid values: {self.fallback_ports}")
        if self.heartbeat_seconds <= 0:
            raise ValueError("HEARTBEAT_SECONDS must be > 0")
        if self.watch_interval_seconds <= 0:
            raise ValueError("WATCH_INTERVAL_SECONDS must be > 0")
        if self.sse_poll_seconds <= 0:
            raise ValueError("SSE_POLL_SECONDS must be > 0")
        return self

    @classmethod
    def from_env(cls) -> "AppConfig":
        base_dir = Path(__file__).resolve().parent.parent
        default_excel = base_dir / "Электрощиток ЧР41.xlsx"
        fallback_ports = tuple(
            int(p.strip())
            for p in os.getenv("FALLBACK_PORTS", "8000,8001,8002,8003,8004,8005").split(",")
            if p.strip()
        )
        return cls(
            base_dir=base_dir,
            excel_path=Path(os.getenv("EXCEL_PATH", str(default_excel))).expanduser().resolve(),
            host=os.getenv("HOST", "localhost"),
            bind_host=os.getenv("BIND_HOST", ""),
            port=int(os.getenv("PORT", "8080")),
            fallback_ports=fallback_ports,
            heartbeat_seconds=float(os.getenv("HEARTBEAT_SECONDS", "15")),
            watch_interval_seconds=float(os.getenv("WATCH_INTERVAL_SECONDS", "1")),
            sse_poll_seconds=float(os.getenv("SSE_POLL_SECONDS", "0.2")),
            open_browser=os.getenv("OPEN_BROWSER", "1") not in {"0", "false", "False"},
        ).validate()
