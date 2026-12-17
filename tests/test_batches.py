# -*- coding: utf-8 -*-
"""Unit tests for batch import parsing, governorate grouping, and docx/doc export."""

import shutil
import tempfile
import unittest
from pathlib import Path

import docx

from sysapp.batch_export import export_batch_import
from sysapp.config import load_config
from sysapp.text_utils import (
    KASHF_GENAI_FILENAME,
    KASHF_SEYASI_FILENAME,
    batch_ordinal_name,
    clean_governorate_display,
    governorate_group_key,
    sanitize_windows_name,
)
from tools.make_sample_import import make_sample_import


class TestBatchSystem(unittest.TestCase):
    def test_text_helpers(self):
        self.assertEqual(clean_governorate_display("محافظة اسيــــوط"), "اسيوط")
        self.assertEqual(clean_governorate_display("محافظه مطروح"), "مطروح")
        self.assertEqual(governorate_group_key("محافظة الجيزة"), governorate_group_key("محافظه الجيزه"))
        self.assertEqual(sanitize_windows_name('سوهاج<>:"/\\|?* '), "سوهاج_________")
        self.assertEqual(batch_ordinal_name(1), "مجمع اول")
        self.assertEqual(batch_ordinal_name(10), "مجمع عاشر")
        self.assertEqual(batch_ordinal_name(11), "مجمع 11")

    def test_sample_import_and_double_export(self):
        cfg_real = load_config()
        sample_src = cfg_real.data_dir / "كشف بقوة ادارة قوات امن السويس 2026-12-16 (1).docx"
        if not sample_src.exists():
            self.skipTest("Sample import docx not found")

        tmp = Path(tempfile.mkdtemp(prefix="tahriyat_batch_"))
        try:
            sample_filled = tmp / "sample_75.docx"
            make_sample_import(sample_src, sample_filled)
            raw_bytes = sample_filled.read_bytes()

            cfg = load_config(
                data_dir_override=tmp / "data",
                state_dir_override=tmp / "state",
                logs_dir_override=tmp / "logs",
            )

            res1 = export_batch_import(cfg, raw_bytes, "sample_75.docx", year=2027, batch_month=1)
            self.assertEqual(res1["mogama_name"], "مجمع اول")
            self.assertEqual(res1["total_people"], 75)
            self.assertEqual(len(res1["governorates"]), 5)

            res2 = export_batch_import(cfg, raw_bytes, "sample_75.docx", year=2027, batch_month=1)
            self.assertEqual(res2["mogama_name"], "مجمع ثاني")

            m1_dir = Path(res1["mogama_dir"])
            # Check أسيوط (25 people -> 26 rows in كشف)
            asyut_dir = m1_dir / "أسيوط"
            self.assertTrue(asyut_dir.is_dir())
            kashf_g = docx.Document(str(asyut_dir / KASHF_GENAI_FILENAME))
            self.assertEqual(len(kashf_g.tables[0].rows), 26)
            self.assertEqual(kashf_g.tables[0].rows[1].cells[0].text.strip(), "1")
            self.assertEqual(kashf_g.tables[0].rows[25].cells[0].text.strip(), "25")
            self.assertEqual(kashf_g.tables[0].rows[1].cells[4].text.strip(), "")  # تاريخ الميلاد blank

            # Check سوهاج (20 people -> 21 rows)
            sohag_dir = m1_dir / "سوهاج"
            kashf_s = docx.Document(str(sohag_dir / KASHF_SEYASI_FILENAME))
            self.assertEqual(len(kashf_s.tables[0].rows), 21)

            # Check مطروح (1 person -> 21 rows, 1 filled + 19 blank)
            matrouh_dir = m1_dir / "مطروح"
            kashf_m = docx.Document(str(matrouh_dir / KASHF_GENAI_FILENAME))
            self.assertEqual(len(kashf_m.tables[0].rows), 21)
            self.assertEqual(kashf_m.tables[0].rows[1].cells[0].text.strip(), "1")
            self.assertEqual(kashf_m.tables[0].rows[2].cells[1].text.strip(), "")

            # Check 4 files per governorate
            for gdir in [asyut_dir, sohag_dir, matrouh_dir]:
                files = sorted(f.name for f in gdir.iterdir() if f.is_file())
                self.assertEqual(len(files), 4)
        finally:
            shutil.rmtree(str(tmp), ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
