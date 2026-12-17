# -*- coding: utf-8 -*-
"""History cache must refresh itself when monthly password files change on disk."""

import shutil
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

from sysapp import password_history as ph
from sysapp.config import load_config

TEMPLATE = Path(__file__).resolve().parent.parent / "templates" / "كلمات_سر_شهري.docx"


@unittest.skipUnless(TEMPLATE.exists(), "monthly template not present")
class TestHistoryAutoReload(unittest.TestCase):
    def test_rescan_only_when_files_change(self):
        tmp = Path(tempfile.mkdtemp(prefix="tahriyat_hist_"))
        try:
            cfg = load_config(
                data_dir_override=tmp / "data",
                state_dir_override=tmp / "state",
                logs_dir_override=tmp / "logs",
            )
            year_dir = cfg.passwords_root / "2026"
            year_dir.mkdir(parents=True)
            shutil.copy(str(TEMPLATE), str(year_dir / "12كلمة سر ديسمبر 2026.docx"))

            first = ph.load_or_scan_history(cfg)
            self.assertTrue(first)

            with mock.patch.object(ph, "scan_password_history", wraps=ph.scan_password_history) as spy:
                ph.load_or_scan_history(cfg)
                self.assertEqual(spy.call_count, 0, "unchanged files must use the cache")

                time.sleep(1.1)
                shutil.copy(str(TEMPLATE), str(year_dir / "12كلمة سر ديسمبر 2026 معدلة.docx"))
                ph.load_or_scan_history(cfg)
                self.assertEqual(spy.call_count, 1, "new file must trigger a rescan")

                ph.load_or_scan_history(cfg)
                self.assertEqual(spy.call_count, 1, "second load must use the refreshed cache")

            # old cache files without a fingerprint are rescanned once
            import json
            data = json.loads(cfg.passwords_history_file.read_text(encoding="utf-8"))
            data.pop("fingerprint")
            cfg.passwords_history_file.write_text(json.dumps(data), encoding="utf-8")
            with mock.patch.object(ph, "scan_password_history", wraps=ph.scan_password_history) as spy2:
                ph.load_or_scan_history(cfg)
                self.assertEqual(spy2.call_count, 1)
        finally:
            shutil.rmtree(str(tmp), ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
