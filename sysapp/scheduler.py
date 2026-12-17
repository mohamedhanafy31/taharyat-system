# -*- coding: utf-8 -*-
"""Background scheduler to auto-generate missing current/next month password files."""

import calendar
import threading
from datetime import date
from typing import Tuple

from sysapp.config import AppConfig
from sysapp.docx_passwords import monthly_output_path, write_monthly_docx
from sysapp.logging_setup import get_logger
from sysapp.password_gen import compute_pool_health, generate_month_passwords
from sysapp.password_history import append_month_to_history, load_extra_words, load_or_scan_history

logger = get_logger("scheduler")

_GEN_LOCK = threading.Lock()


def next_year_month(year: int, month: int) -> Tuple[int, int]:
    if month == 12:
        return year + 1, 1
    return year, month + 1


def ensure_month_generated(config: AppConfig, year: int, month: int) -> bool:
    """Generate and save a month file if it does not already exist. Returns True if generated."""
    with _GEN_LOCK:
        target = monthly_output_path(config, year, month)
        if target.exists():
            return False
        entries = load_or_scan_history(config)
        extra_words = load_extra_words(config)
        if not entries and not extra_words:
            logger.warning("Cannot auto-generate %04d-%02d: password history/pool is empty.", year, month)
            return False
        health = compute_pool_health(entries, num_sites=len(config.sites), extra_words=extra_words)
        m_info = health["months"][month - 1]
        if m_info["level"] != "ok":
            logger.warning(
                "Pool health %s for %04d-%02d: free_strict=%d, needed=%d, years_left=%d, add_needed=%d",
                m_info["level"].upper(),
                year,
                month,
                m_info["free_strict"],
                m_info["needed"],
                m_info["years_left"],
                m_info["add_needed"],
            )
        generated = generate_month_passwords(
            entries, year, month, num_sites=len(config.sites), extra_words=extra_words
        )
        write_monthly_docx(config, generated, overwrite=False)
        append_month_to_history(config, year, month, generated["entries"])
        logger.info("Auto-generated monthly password file for %04d-%02d", year, month)
        return True


def check_and_generate_due_months(config: AppConfig, today: date = None) -> None:
    """Check current month (and next month if today is last day of month) and generate if missing."""
    if today is None:
        today = date.today()
    try:
        ensure_month_generated(config, today.year, today.month)
        last_day = calendar.monthrange(today.year, today.month)[1]
        if today.day >= last_day:
            ny, nm = next_year_month(today.year, today.month)
            ensure_month_generated(config, ny, nm)
    except Exception as exc:
        logger.exception("Error in scheduled password check: %s", exc)


class MonthlyScheduler(object):
    """Daemon thread checking every 30 minutes for due monthly password files."""

    def __init__(self, config: AppConfig, interval_seconds: int = 1800) -> None:
        self.config = config
        self.interval_seconds = interval_seconds
        self._stop_event = threading.Event()
        self._thread = threading.Thread(target=self._run, name="MonthlyScheduler", daemon=True)

    def start(self) -> None:
        self._thread.start()
        logger.info("MonthlyScheduler started (interval=%ds).", self.interval_seconds)

    def stop(self) -> None:
        self._stop_event.set()

    def _run(self) -> None:
        check_and_generate_due_months(self.config)
        while not self._stop_event.wait(self.interval_seconds):
            check_and_generate_due_months(self.config)
