from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from .logging_utils import get_logger
from .viewer_core import MAIN_SHEET_NAMES, build_html, load_data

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
        import openpyxl as _opx
        _wb = _opx.load_workbook(excel_path, read_only=True)
        available = _wb.sheetnames
        _wb.close()

        loaded = []
        for sname in MAIN_SHEET_NAMES:
            if sname in available:
                loaded.append((sname, load_data(excel_path, sname)))
        if not loaded:
            data = load_data(excel_path)
            loaded.append((available[0], data))

        first_label, (devices, edges, headers) = loaded[0]
        extra_sheets = [
            {'label': sname, 'data': data}
            for sname, data in loaded[1:]
        ]
        html = build_html(devices, edges, headers, extra_sheets=extra_sheets or None)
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
