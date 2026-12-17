# -*- coding: utf-8 -*-
"""Timestamped logging setup for سيستم التحريات."""

import logging
from datetime import datetime
from pathlib import Path
from typing import Optional


def setup_logging(logs_dir: Path, name: str = "app", level: int = logging.INFO) -> logging.Logger:
    """Configure root/app logger with a timestamped UTF-8 log file and console output."""
    logs_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = logs_dir / ("%s_%s.log" % (name, ts))

    logger = logging.getLogger("tahriyat")
    logger.setLevel(level)
    logger.propagate = False

    # Avoid duplicating handlers if called more than once in the same process
    if logger.handlers:
        return logger

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s (%(threadName)s): %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    fh = logging.FileHandler(str(log_path), encoding="utf-8")
    fh.setLevel(level)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    sh = logging.StreamHandler()
    sh.setLevel(level)
    sh.setFormatter(fmt)
    logger.addHandler(sh)

    logger.info("Logging initialized -> %s", log_path)
    return logger


def get_logger(subname: Optional[str] = None) -> logging.Logger:
    """Return the main logger or a child logger."""
    if subname:
        return logging.getLogger("tahriyat." + subname)
    return logging.getLogger("tahriyat")
