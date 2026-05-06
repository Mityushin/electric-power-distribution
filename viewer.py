#!/usr/bin/env python3
"""Совместимый фасад фронтенд-визуализатора.

Оставлен для обратной совместимости внешних скриптов, которые импортируют
`load_data`/`build_html` напрямую из `viewer.py`.
"""

from power_distribution_app.viewer_core import build_html, load_data, main

__all__ = ["build_html", "load_data", "main"]


if __name__ == "__main__":
    main()
