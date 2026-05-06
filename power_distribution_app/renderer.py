from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from .logging_utils import get_logger
from .viewer_core import build_html, load_data

logger = get_logger(__name__)

SSE_SCRIPT = """
<script>
(function() {
  const es = new EventSource('/events');
  es.onmessage = () => { console.log('Excel updated - reloading...'); location.reload(); };
  es.onerror = () => setTimeout(() => location.reload(), 2000);
})();
</script>
"""


@dataclass
class RenderResult:
    ok: bool
    html: str
    error: str | None = None


def render_page(excel_path: Path) -> RenderResult:
    try:
        devices, edges, metrics, headers = load_data(excel_path)
        html = build_html(devices, edges, metrics, headers)
        if "</body>" in html:
            html = html.replace("</body>", SSE_SCRIPT + "</body>", 1)
        else:
            html += SSE_SCRIPT
        return RenderResult(ok=True, html=html)
    except Exception as exc:  # noqa: BLE001
        logger.exception("Render failure for excel_path=%s", excel_path)
        fallback_html = f"""<!doctype html><html lang='ru'><meta charset='utf-8'>
<title>Ошибка рендера</title>
<body style='font-family:Arial,sans-serif;background:#111827;color:#e5e7eb;padding:24px'>
<h2>Не удалось перерендерить страницу</h2>
<pre style='white-space:pre-wrap'>{exc}</pre>
</body></html>"""
        return RenderResult(ok=False, html=fallback_html, error=str(exc))
