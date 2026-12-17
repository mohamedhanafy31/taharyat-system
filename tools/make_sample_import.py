# -*- coding: utf-8 -*-
"""Create a filled sample batch import .docx (~75 fake recruits across 5 governorates)."""

import argparse
import sys
import tempfile
from pathlib import Path

import docx

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from sysapp.batch_parser import _unique_row_cells  # noqa: E402

FIRST_NAMES = [
    "محمد", "أحمد", "محمود", "عبدالرحمن", "مصطفى", "يوسف", "إبراهيم", "عمر", "كريم", "خالد",
    "حسن", "حسين", "طارق", "علي", "عمرو", "رامي", "وليد", "هاني", "سعيد", "باسم",
]
LAST_NAMES = [
    "السيد", "عبدالله", "حسن", "علي", "إبراهيم", "محمد", "منصور", "شوقي", "سليمان", "فتحى",
]

# 5 governorates: 25 (>20), 20 (==20), 15, 14, 1 (==1) => total 75
GOV_PLAN = [
    ("محافظة أسيوط", "مركز أسيوط", 25),
    ("محافظة سوهاج", "مركز جرجا", 20),
    ("محافظة المنيا", "مركز ملوي", 15),
    ("محافظة قنا", "مركز نجع حمادي", 14),
    ("محافظة مطروح", "قسم مطروح", 1),
]


def make_sample_import(source_template: Path, output_path: Path) -> Path:
    """Fill rows of source_template with 75 fake people and save to output_path."""
    doc = docx.Document(str(source_template))
    table = doc.tables[0]

    people = []
    idx = 1
    for gov, village, count in GOV_PLAN:
        for i in range(count):
            fn = FIRST_NAMES[(idx + i) % len(FIRST_NAMES)]
            mn = FIRST_NAMES[(idx * 3 + i) % len(FIRST_NAMES)]
            ln = LAST_NAMES[(idx + i * 2) % len(LAST_NAMES)]
            full_name = "%s %s %s %s" % (fn, mn, ln, FIRST_NAMES[(i + 5) % len(FIRST_NAMES)])
            police_no = str(120000 + idx)
            enlist = "\u200f23/\u200f10/\u200f2025"
            discharge = "\u200f01/\u200f12/\u200f2027"
            people.append((str(idx), full_name, police_no, enlist, discharge, gov, "%s %d" % (village, i + 1)))
            idx += 1

    # Collect fillable data rows (7 unique cells, not header)
    data_rows = []
    for row in table.rows:
        cells = _unique_row_cells(row)
        if len(cells) >= 7:
            c0 = cells[0].text.strip()
            if c0 != "م" and cells[1].text.strip() != "الاسم":
                data_rows.append(cells)

    for p_idx, cells in enumerate(data_rows):
        if p_idx < len(people):
            person = people[p_idx]
            for col_i, val in enumerate(person):
                cells[col_i].text = val
        else:
            for col_i in range(1, len(cells)):
                cells[col_i].text = ""

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Create filled sample import .docx")
    parser.add_argument(
        "--output",
        default=None,
        help="Output .docx path (default: temp directory)",
    )
    args = parser.parse_args()

    src = ROOT_DIR / "data" / "كشف بقوة ادارة قوات امن السويس 2026-12-16 (1).docx"
    if args.output:
        out = Path(args.output)
    else:
        out = Path(tempfile.gettempdir()) / "sample_import_75.docx"

    res = make_sample_import(src, out)
    print(str(res))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
