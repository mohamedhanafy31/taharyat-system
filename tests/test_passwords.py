# -*- coding: utf-8 -*-
"""Unit tests for monthly password history, generation constraints, and docx I/O."""

import shutil
import tempfile
import unittest
from pathlib import Path

import docx

from sysapp.config import load_config
from sysapp.docx_passwords import monthly_output_path, write_monthly_docx
from sysapp.password_gen import compute_pool_health, generate_month_passwords
from sysapp.password_history import parse_monthly_docx, scan_password_history
from sysapp.text_utils import normalize_arabic_word


class TestPasswordSystem(unittest.TestCase):
    def test_arabic_normalization(self):
        self.assertEqual(normalize_arabic_word("ألــغــام"), normalize_arabic_word("ألغام"))
        self.assertEqual(normalize_arabic_word("إسـتـقـلال"), normalize_arabic_word("استقلال"))
        self.assertEqual(normalize_arabic_word("موسى"), normalize_arabic_word("موسي"))

    def test_strict_r1_synthetic_history(self):
        # Build synthetic pool of 400 words, with 50 used in Jan 2024
        entries = []
        for i in range(400):
            w = "كلمة%d" % i
            m = 1 if i < 50 else 2
            d = (i % 28) + 1
            entries.append(
                {
                    "year": 2024,
                    "month": m,
                    "day": d,
                    "site": i % 9,
                    "word": w,
                    "norm": w,
                }
            )

        gen = generate_month_passwords(entries, 2027, 1, num_sites=9)
        self.assertEqual(gen["fallback_count"], 0)
        self.assertEqual(gen["strict_count"], 31 * 9)
        self.assertEqual(len(gen["warnings"]), 0)

        # Verify no word repeats within the generated month
        used_norms = [e["norm"] for e in gen["entries"]]
        self.assertEqual(len(used_norms), len(set(used_norms)))

        # Verify none of the 50 Jan-2024 words were used
        jan_2024 = set("كلمة%d" % i for i in range(50))
        self.assertTrue(jan_2024.isdisjoint(set(used_norms)))

    def test_fallback_when_pool_tight(self):
        # Pool of 280 words, 50 used in Jan 2024 -> 230 strictly free < 279 needed
        entries = []
        for i in range(280):
            w = "اختبار%d" % i
            m = 1 if i < 50 else 2
            y = 2023 if i < 25 else 2024
            d = (i % 28) + 1
            entries.append({"year": y, "month": m, "day": d, "site": 0, "word": w, "norm": w})

        gen = generate_month_passwords(entries, 2027, 1, num_sites=9)
        self.assertGreater(gen["fallback_count"], 0)
        self.assertEqual(gen["strict_count"] + gen["fallback_count"], 31 * 9)
        self.assertEqual(len(gen["warnings"]), gen["fallback_count"])
        # Still no duplicates within the same month-file since pool(280) >= 279
        used_norms = [e["norm"] for e in gen["entries"]]
        self.assertEqual(len(used_norms), len(set(used_norms)))

    def test_docx_roundtrip_and_archive(self):
        tmp = Path(tempfile.mkdtemp(prefix="tahriyat_pw_"))
        try:
            cfg = load_config(data_dir_override=tmp / "data", state_dir_override=tmp / "state", logs_dir_override=tmp / "logs")
            entries = [{"year": 2024, "month": 5, "day": 1, "site": 0, "word": "كلمة%d" % i, "norm": "كلمة%d" % i} for i in range(300)]
            gen = generate_month_passwords(entries, 2027, 2, num_sites=9)  # Feb 2027 (28 days)
            out = write_monthly_docx(cfg, gen, overwrite=False)
            self.assertTrue(out.exists())

            doc = docx.Document(str(out))
            self.assertEqual(len(doc.tables), 9)
            parsed = parse_monthly_docx(out, num_sites=9)
            self.assertEqual(len(parsed), 28 * 9)

            # Overwrite must archive old file
            with self.assertRaises(FileExistsError):
                write_monthly_docx(cfg, gen, overwrite=False)
            out2 = write_monthly_docx(cfg, gen, overwrite=True)
            self.assertTrue(out2.exists())
            arch_dir = monthly_output_path(cfg, 2027, 2).parent / "_archive"
            self.assertTrue(arch_dir.exists())
            self.assertEqual(len(list(arch_dir.glob("*.docx"))), 1)
        finally:
            shutil.rmtree(str(tmp), ignore_errors=True)

    def test_real_data_pool_health(self):
        cfg = load_config()
        if not cfg.passwords_root.exists():
            self.skipTest("Real data/كلمة السر not present")
        entries = scan_password_history(cfg)
        self.assertGreater(len(entries), 10000)
        health = compute_pool_health(entries, num_sites=9)
        print("\n[REAL POOL HEALTH] pool_size=%d total_entries=%d" % (health["pool_size"], health["total_entries"]))
        for m in health["months"]:
            print(
                "  Month %2d: needed=%d used_hist=%d free_strict=%d strict_ok=%s"
                % (m["month"], m["needed"], m["used_in_history"], m["free_strict"], m["strict_possible"])
            )


if __name__ == "__main__":
    unittest.main()
