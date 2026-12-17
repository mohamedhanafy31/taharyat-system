# -*- coding: utf-8 -*-
"""CLI tool to generate a monthly password .docx (suitable for Windows Task Scheduler)."""

import argparse
import sys
from datetime import date
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from sysapp.config import load_config  # noqa: E402
from sysapp.docx_passwords import monthly_output_path, write_monthly_docx  # noqa: E402
from sysapp.logging_setup import setup_logging  # noqa: E402
from sysapp.password_gen import compute_pool_health, generate_month_passwords  # noqa: E402
from sysapp.password_history import append_month_to_history, load_extra_words, load_or_scan_history  # noqa: E402
from sysapp.scheduler import next_year_month  # noqa: E402


def main(argv=None) -> int:
    today = date.today()
    def_year, def_month = next_year_month(today.year, today.month)

    parser = argparse.ArgumentParser(description="توليد ملف كلمة السر الشهري")
    parser.add_argument("--year", type=int, default=def_year, help="السنة (الافتراضي: الشهر القادم)")
    parser.add_argument("--month", type=int, default=def_month, help="الشهر 1..12 (الافتراضي: الشهر القادم)")
    parser.add_argument("--overwrite", action="store_true", help="استبدال الملف الموجود مع أرشفته")
    parser.add_argument("--data-dir", default=None, help="مسار مجلد البيانات")
    parser.add_argument("--state-dir", default=None, help="مسار مجلد الحالة")
    parser.add_argument("--logs-dir", default=None, help="مسار مجلد السجلات")
    args = parser.parse_args(argv)

    cfg = load_config(
        data_dir_override=Path(args.data_dir).resolve() if args.data_dir else None,
        state_dir_override=Path(args.state_dir).resolve() if args.state_dir else None,
        logs_dir_override=Path(args.logs_dir).resolve() if args.logs_dir else None,
    )
    logger = setup_logging(cfg.logs_dir, name="generate_month")

    target = monthly_output_path(cfg, args.year, args.month)
    if target.exists() and not args.overwrite:
        msg = "الملف موجود بالفعل: %s (استخدم --overwrite للأرشفة وإعادة التوليد)" % target
        logger.info(msg)
        print(msg)
        return 0

    entries = load_or_scan_history(cfg)
    extra_words = load_extra_words(cfg)
    health = compute_pool_health(entries, num_sites=len(cfg.sites), extra_words=extra_words)
    m_info = health["months"][args.month - 1]
    if m_info["level"] != "ok":
        logger.warning(
            "Pool health %s for %04d-%02d: free_strict=%d, needed=%d, years_left=%d, add_needed=%d",
            m_info["level"].upper(),
            args.year,
            args.month,
            m_info["free_strict"],
            m_info["needed"],
            m_info["years_left"],
            m_info["add_needed"],
        )
    generated = generate_month_passwords(
        entries, args.year, args.month, num_sites=len(cfg.sites), extra_words=extra_words
    )
    out_path = write_monthly_docx(cfg, generated, overwrite=args.overwrite)
    append_month_to_history(cfg, args.year, args.month, generated["entries"])

    print(
        "تم توليد الملف: %s | التزام صارم: %d | بدائل: %d | تحذيرات: %d"
        % (out_path, generated["strict_count"], generated["fallback_count"], len(generated["warnings"]))
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
