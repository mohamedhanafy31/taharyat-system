# -*- coding: utf-8 -*-
"""Main entry point for سيستم التحريات web application."""

import argparse
import threading
import webbrowser
from pathlib import Path
from typing import Optional

from sysapp.config import load_config
from sysapp.logging_setup import setup_logging
from sysapp.scheduler import MonthlyScheduler
from sysapp.server import create_server


def main(argv: Optional[list] = None) -> int:
    parser = argparse.ArgumentParser(description="سيستم التحريات - خادم الويب المحلي")
    parser.add_argument("--host", default=None, help="Bind host (default from config.json)")
    parser.add_argument("--port", type=int, default=None, help="Bind port (default from config.json)")
    parser.add_argument("--data-dir", default=None, help="Override data directory")
    parser.add_argument("--state-dir", default=None, help="Override state directory")
    parser.add_argument("--logs-dir", default=None, help="Override logs directory")
    parser.add_argument("--no-browser", action="store_true", help="Do not auto-open browser")
    parser.add_argument("--no-scheduler", action="store_true", help="Disable background monthly scheduler")
    args = parser.parse_args(argv)

    cfg = load_config(
        data_dir_override=Path(args.data_dir).resolve() if args.data_dir else None,
        state_dir_override=Path(args.state_dir).resolve() if args.state_dir else None,
        logs_dir_override=Path(args.logs_dir).resolve() if args.logs_dir else None,
    )
    logger = setup_logging(cfg.logs_dir, name="app")

    scheduler = None
    if not args.no_scheduler:
        scheduler = MonthlyScheduler(cfg, interval_seconds=1800)
        scheduler.start()

    srv = create_server(cfg, host=args.host, port=args.port)
    actual_host, actual_port = srv.server_address
    url = "http://%s:%d/" % (actual_host, actual_port)
    logger.info("Server listening on %s (data_dir=%s)", url, cfg.data_dir)
    print("سيستم التحريات يعمل الآن على: %s" % url)

    if cfg.auto_open_browser and not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()

    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        logger.info("Shutting down server...")
    finally:
        if scheduler is not None:
            scheduler.stop()
        srv.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
