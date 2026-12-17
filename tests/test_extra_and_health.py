# -*- coding: utf-8 -*-
"""Unit tests for extra words pool management and pool health danger/warning levels."""

import shutil
import tempfile
import unittest
from datetime import date
from pathlib import Path

from sysapp.config import load_config
from sysapp.password_gen import build_word_pool, compute_pool_health, generate_month_passwords
from sysapp.password_history import (
    add_extra_words,
    delete_extra_word,
    load_extra_words,
    rescan_history,
    save_history,
)


class TestExtraWordsAndHealth(unittest.TestCase):
    def test_extra_words_merge_dedupe_delete_and_rescan(self):
        tmp = Path(tempfile.mkdtemp(prefix="tahriyat_extra_"))
        try:
            cfg = load_config(
                data_dir_override=tmp / "data",
                state_dir_override=tmp / "state",
                logs_dir_override=tmp / "logs",
            )
            hist_entries = [
                {"year": 2024, "month": 1, "day": 1, "site": 0, "word": "ألغام", "norm": "الغام"},
                {"year": 2024, "month": 1, "day": 2, "site": 0, "word": "موسى", "norm": "موسي"},
            ]
            save_history(cfg, hist_entries)

            # Add words: some new, some normalized duplicates, some invalid/too long
            long_word = "ا" * 31
            raw = "نسر, صقر، فجر\nألــغــام\nموسي\n12345\n%s\nنسر" % long_word
            res = add_extra_words(cfg, raw, entries=hist_entries)
            self.assertEqual(res["added"], ["نسر", "صقر", "فجر"])
            self.assertEqual(len(res["skipped_duplicates"]), 3)  # ألــغــام, موسي, second نسر
            self.assertEqual(len(res["rejected"]), 2)  # 12345, long_word

            extras = load_extra_words(cfg)
            self.assertEqual(len(extras), 3)

            # Pool merge
            pool = build_word_pool(hist_entries, extra_words=extras)
            self.assertEqual(len(pool), 5)
            self.assertIn("نسر", pool)

            # Rescan history must NOT wipe extra_words.json
            (cfg.passwords_root).mkdir(parents=True, exist_ok=True)
            rescan_history(cfg)
            self.assertEqual(len(load_extra_words(cfg)), 3)

            # Delete an extra word
            self.assertTrue(delete_extra_word(cfg, "صقر"))
            self.assertFalse(delete_extra_word(cfg, "الغام"))  # historical word cannot be deleted
            self.assertEqual(len(load_extra_words(cfg)), 2)

            # Generation uses merged pool
            gen = generate_month_passwords(hist_entries, 2027, 2, num_sites=1, extra_words=load_extra_words(cfg))
            self.assertEqual(gen["pool_size"], 4)
        finally:
            shutil.rmtree(str(tmp), ignore_errors=True)

    def test_health_levels_ok_warning_danger_and_low_days(self):
        # 1. OK level: 1000 words spread across 12 months (~83 used per month -> free >= 916 >= 837)
        entries_ok = [
            {"year": 2024, "month": (i % 12) + 1, "day": (i % 28) + 1, "site": 0, "word": "ك%d" % i, "norm": "ك%d" % i}
            for i in range(1000)
        ]
        h_ok = compute_pool_health(entries_ok, num_sites=9, ref_date=date(2026, 12, 17))
        self.assertEqual(h_ok["overall_level"], "ok")
        self.assertGreaterEqual(h_ok["min_years_left"], 3)
        self.assertEqual(h_ok["overall_add_needed"], 0)

        # 2. Warning level: 700 words, 100 used in Jan -> free=600 (needed=279 -> years_left=2 < 3, 600 >= 279*1.1)
        # Spread remaining 600 words across months 2..12 (~55 per month -> free >= 645)
        entries_warn = [
            {
                "year": 2024,
                "month": 1 if i < 100 else (2 + (i % 11)),
                "day": (i % 28) + 1,
                "site": 0,
                "word": "و%d" % i,
                "norm": "و%d" % i,
            }
            for i in range(700)
        ]
        h_warn = compute_pool_health(entries_warn, num_sites=9, ref_date=date(2026, 12, 17))
        self.assertEqual(h_warn["months"][0]["level"], "warning")
        self.assertEqual(h_warn["months"][0]["years_left"], 2)
        self.assertEqual(h_warn["months"][0]["add_needed"], 279 * 3 - 600)
        self.assertEqual(h_warn["overall_level"], "warning")

        # 3. Danger level + low_days: 300 words, 50 used in Jan, and 295 used on Jan 5 -> free_day=5 < 9
        entries_danger = []
        for i in range(300):
            m = 1 if i < 295 else 2
            d = 5 if i < 295 else 1
            entries_danger.append({"year": 2024, "month": m, "day": d, "site": 0, "word": "خ%d" % i, "norm": "خ%d" % i})
        h_danger = compute_pool_health(entries_danger, num_sites=9, ref_date=date(2026, 12, 17))
        jan = h_danger["months"][0]
        self.assertEqual(jan["level"], "danger")
        self.assertEqual(h_danger["overall_level"], "danger")
        self.assertTrue(any(ld["day"] == 5 and ld["free"] == 5 for ld in jan["low_days"]))
        self.assertGreater(h_danger["total_low_days"], 0)


if __name__ == "__main__":
    unittest.main()
