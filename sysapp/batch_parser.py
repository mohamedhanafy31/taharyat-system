# -*- coding: utf-8 -*-
"""Parse batch import .docx files and group recruits by governorate."""

from collections import OrderedDict
from pathlib import Path
from typing import Dict, List, Tuple

import docx

from sysapp.logging_setup import get_logger
from sysapp.text_utils import (
    clean_date_text,
    clean_governorate_display,
    governorate_group_key,
    normalize_arabic_word,
    sanitize_windows_name,
    strip_bidi_and_ws,
)

logger = get_logger("batch_parser")


def _unique_row_cells(row) -> List:
    """Return unique table cells in a row, handling horizontal merges (gridSpan)."""
    seen = set()
    uniq = []
    for cell in row.cells:
        tc_id = id(cell._tc)
        if tc_id not in seen:
            seen.add(tc_id)
            uniq.append(cell)
    return uniq


def parse_batch_import_docx(docx_path: Path) -> Dict:
    """Parse an import .docx into people records and skip statistics.

    Returns:
      {
        "people": [...],
        "groups": OrderedDict[gov_key, {"display": str, "folder": str, "people": [...]}],
        "stats": {"total_rows": int, "valid": int, "skipped_non_data": int, "skipped_empty": int, "skipped_header": int}
      }
    """
    doc = docx.Document(str(docx_path))
    people: List[Dict] = []
    stats = {
        "total_rows": 0,
        "valid": 0,
        "skipped_non_data": 0,
        "skipped_empty": 0,
        "skipped_header": 0,
    }

    for table in doc.tables:
        for row in table.rows:
            stats["total_rows"] += 1
            cells = _unique_row_cells(row)
            if len(cells) < 7:
                stats["skipped_non_data"] += 1
                continue

            c0 = strip_bidi_and_ws(cells[0].text)
            c1 = strip_bidi_and_ws(cells[1].text)
            # Header row check
            if normalize_arabic_word(c0) == "م" or normalize_arabic_word(c1) in ("الاسم", "اسم"):
                stats["skipped_header"] += 1
                continue

            if not c1:
                stats["skipped_empty"] += 1
                continue

            police_no = strip_bidi_and_ws(cells[2].text)
            enlist_date = clean_date_text(cells[3].text)
            discharge_date = clean_date_text(cells[4].text)
            raw_gov = strip_bidi_and_ws(cells[5].text)
            village = strip_bidi_and_ws(cells[6].text)

            gov_disp = clean_governorate_display(raw_gov) or "غير محدد"
            gov_key = governorate_group_key(raw_gov) or "غير محدد"

            people.append(
                {
                    "seq": c0,
                    "name": c1,
                    "police_no": police_no,
                    "enlist_date": enlist_date,
                    "discharge_date": discharge_date,
                    "raw_gov": raw_gov,
                    "gov_display": gov_disp,
                    "gov_key": gov_key,
                    "village": village,
                }
            )
            stats["valid"] += 1

    groups: "OrderedDict[str, Dict]" = OrderedDict()
    for p in people:
        gk = p["gov_key"]
        if gk not in groups:
            groups[gk] = {
                "gov_key": gk,
                "display": p["gov_display"],
                "folder": sanitize_windows_name(p["gov_display"]),
                "people": [],
            }
        groups[gk]["people"].append(p)

    logger.info(
        "Parsed batch import %s: valid=%d, govs=%d, skipped_empty=%d, skipped_non_data=%d, skipped_header=%d",
        docx_path.name,
        stats["valid"],
        len(groups),
        stats["skipped_empty"],
        stats["skipped_non_data"],
        stats["skipped_header"],
    )
    return {"people": people, "groups": groups, "stats": stats}
