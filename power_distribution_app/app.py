from __future__ import annotations

import argparse

from .main import run as run_server
from .reloader import run_with_reload
from .viewer_core import main as build_static


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="power_distribution_app",
        description="Unified frontend/backend electric power distribution application.",
    )
    parser.add_argument(
        "mode",
        nargs="?",
        choices=("serve", "build"),
        default="serve",
        help="serve: run live backend, build: generate static panel.html",
    )
    parser.add_argument(
        "--reload",
        action="store_true",
        help="restart python process when project .py files change",
    )
    parser.add_argument(
        "--reload-interval",
        type=float,
        default=0.6,
        help="reload polling interval in seconds (default: 0.6)",
    )
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="do not open browser automatically",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if args.mode == "build":
        build_static()
        return
    if args.reload:
        run_with_reload(args.reload_interval, not args.no_browser)
        return
    run_server(open_browser=not args.no_browser)
