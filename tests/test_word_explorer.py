# -*- coding: utf-8 -*-
"""Unit tests for Word Explorer aggregation, filtering, sorting, pagination, and CSV export."""

import csv
import io
import unittest

from sysapp.word_explorer import (
    build_word_explorer_index,
    export_words_csv,
    filter_word_records,
    paginate_records,
    sort_word_records,
)


def _sample_data():
    entries = [
        {"year": 2023, "month": 1, "day": 5, "site": 0, "word": "ألغام", "norm": "الغام"},
        {"year": 2024, "month": 1, "day": 6, "site": 2, "word": "ألــغــام", "norm": "الغام"},
        {"year": 2024, "month": 3, "day": 10, "site": 4, "word": "ألغام", "norm": "الغام"},
        {"year": 2025, "month": 2, "day": 1, "site": 1, "word": "برق", "norm": "برق"},
        {"year": 2025, "month": 4, "day": 2, "site": 1, "word": "إشارة", "norm": "اشارة"},
    ]
    extras = [
        {"word": "جبل", "norm": "جبل", "added_at": "2026-12-17T08:00:00"},
        {"word": 'كلمة, "خاصة"', "norm": 'كلمة, "خاصة"', "added_at": "2026-12-17T08:00:00"},
    ]
    return entries, extras


class TestWordExplorer(unittest.TestCase):
    def test_aggregation_correctness(self):
        entries, extras = _sample_data()
        recs = build_word_explorer_index(entries, extras, next_year=2027, next_month=1)
        by_norm = {r["norm"]: r for r in recs}

        self.assertEqual(len(recs), 5)
        g = by_norm["الغام"]
        self.assertEqual(g["source"], "historical")
        self.assertEqual(g["usage_count"], 3)
        self.assertEqual(g["distinct_months"], 2)  # Jan & Mar
        self.assertEqual(g["month_counts"][0], 2)
        self.assertEqual(g["month_counts"][2], 1)
        self.assertEqual(g["years"], [2023, 2024])
        self.assertEqual(g["first_date_str"], "5/1/2023")
        self.assertEqual(g["last_date_str"], "10/3/2024")
        self.assertEqual(g["distinct_sites"], 3)
        self.assertTrue(g["is_used"])
        self.assertFalse(g["avail_next_month"])  # used in month 1

        j = by_norm["جبل"]
        self.assertEqual(j["source"], "extra")
        self.assertEqual(j["usage_count"], 0)
        self.assertEqual(j["distinct_months"], 0)
        self.assertFalse(j["is_used"])
        self.assertTrue(j["avail_next_month"])

    def test_sorting_asc_desc_and_arabic_norm(self):
        entries, extras = _sample_data()
        recs = build_word_explorer_index(entries, extras, next_year=2027, next_month=1)

        # Normalized Arabic sort: اشارة (ا...) and الغام (ا...) sort before برق (ب...) and جبل (ج...)
        s_asc, sk, sd = sort_word_records(recs, "word", "asc")
        self.assertEqual(sk, "word")
        self.assertEqual(sd, "asc")
        self.assertEqual([r["norm"] for r in s_asc[:3]], ["اشارة", "الغام", "برق"])

        s_desc, _, _ = sort_word_records(recs, "word", "desc")
        self.assertEqual([r["norm"] for r in s_desc[-2:]], ["الغام", "اشارة"])

        # Usage desc -> الغام (3) first
        u_desc, _, _ = sort_word_records(recs, "usage", "desc")
        self.assertEqual(u_desc[0]["norm"], "الغام")

        # Month m1 desc -> الغام (2) first
        m1_desc, _, _ = sort_word_records(recs, "m1", "desc")
        self.assertEqual(m1_desc[0]["norm"], "الغام")

        # Bad sort key & dir fall back safely
        bad_s, sk2, sd2 = sort_word_records(recs, "zz_invalid", "sideways")
        self.assertEqual(sk2, "word")
        self.assertEqual(sd2, "asc")
        self.assertEqual(len(bad_s), len(recs))

    def test_filters_and_pagination_bounds(self):
        entries, extras = _sample_data()
        recs = build_word_explorer_index(entries, extras, next_year=2027, next_month=1)

        self.assertEqual(len(filter_word_records(recs, {"source": "extra"})), 2)
        self.assertEqual(len(filter_word_records(recs, {"source": "historical"})), 3)
        self.assertEqual(len(filter_word_records(recs, {"month": "1"})), 1)
        self.assertEqual(len(filter_word_records(recs, {"unused_month": "1"})), 4)
        self.assertEqual(len(filter_word_records(recs, {"year": "2023"})), 1)
        self.assertEqual(len(filter_word_records(recs, {"used": "never"})), 2)
        self.assertEqual(len(filter_word_records(recs, {"avail": "yes"})), 4)
        self.assertEqual(len(filter_word_records(recs, {"min": "2", "max": "5"})), 1)
        # Normalized substring search (ألف matches اشارة / الغام)
        self.assertEqual(len(filter_word_records(recs, {"q": "أش"})), 1)

        # Bad pagination params never crash and clamp cleanly
        p1 = paginate_records(recs, "abc", "invalid_per")
        self.assertEqual(p1["page"], 1)
        self.assertEqual(p1["per"], "100")
        self.assertEqual(len(p1["items"]), 5)

        p2 = paginate_records(recs, "-5", "50")
        self.assertEqual(p2["page"], 1)

        p3 = paginate_records(recs, "999", "50")
        self.assertEqual(p3["page"], 1)

    def test_csv_export_bom_and_quoting(self):
        entries, extras = _sample_data()
        recs = build_word_explorer_index(entries, extras, next_year=2027, next_month=1)
        csv_bytes = export_words_csv(recs)

        # UTF-8 BOM check
        self.assertTrue(csv_bytes.startswith(b"\xef\xbb\xbf"))

        text = csv_bytes.decode("utf-8-sig")
        rows = list(csv.reader(io.StringIO(text)))
        self.assertEqual(len(rows), 1 + len(recs))  # header + 5 words
        words_col = [r[0] for r in rows[1:]]
        self.assertIn('كلمة, "خاصة"', words_col)


if __name__ == "__main__":
    unittest.main()
