# -*- coding: utf-8 -*-
"""Export batch folders, filled كشف .docx and بحث .doc files, and browse/zip helpers."""

import copy
import io
import os
import re
import shutil
import uuid
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import docx
from docx.oxml.ns import qn

from sysapp.batch_parser import parse_batch_import_docx
from sysapp.config import AppConfig
from sysapp.doc_convert import convert_to_doc
from sysapp.logging_setup import get_logger
from sysapp.text_utils import (
    BAHTH_GENAI_BASENAME,
    BAHTH_SEYASI_BASENAME,
    BATCH_ORDINALS,
    KASHF_GENAI_FILENAME,
    KASHF_SEYASI_FILENAME,
    batch_ordinal_name,
)

logger = get_logger("batch_export")


def _set_cell_text_with_p_rpr(cell, text: str) -> None:
    """Write text into cell's first paragraph, preserving paragraph rPr formatting."""
    if not cell.paragraphs:
        cell.text = text
        return
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
        return

    run = p.add_run(text)
    # Copy pPr/rPr if present so bold/size/rtl are preserved explicitly on the run
    pPr = p._p.find(qn("w:pPr"))
    if pPr is not None:
        p_rPr = pPr.find(qn("w:rPr"))
        if p_rPr is not None:
            rPr_copy = copy.deepcopy(p_rPr)
            existing_rPr = run._r.find(qn("w:rPr"))
            if existing_rPr is not None:
                run._r.remove(existing_rPr)
            run._r.insert(0, rPr_copy)


def _replace_across_runs(paragraph, target: str, replacement: str) -> bool:
    """Replace target substring across paragraph runs while preserving run formatting."""
    runs = paragraph.runs
    if not runs:
        if target in paragraph.text:
            paragraph.text = paragraph.text.replace(target, replacement, 1)
            return True
        return False

    full = "".join(r.text for r in runs)
    idx = full.find(target)
    if idx == -1:
        return False

    end_idx = idx + len(target)
    pos = 0
    replaced = False
    for r in runs:
        r_len = len(r.text)
        r_start = pos
        r_end = pos + r_len
        pos = r_end

        if r_end <= idx or r_start >= end_idx:
            continue

        # Overlap between [r_start, r_end) and [idx, end_idx)
        local_start = max(0, idx - r_start)
        local_end = min(r_len, end_idx - r_start)
        if not replaced:
            r.text = r.text[:local_start] + replacement + r.text[local_end:]
            replaced = True
        else:
            r.text = r.text[:local_start] + r.text[local_end:]
    return replaced


def _append_to_paragraph_last_run(paragraph, suffix: str) -> None:
    """Append text to the last run of a paragraph, preserving its formatting."""
    if paragraph.runs:
        paragraph.runs[-1].text = paragraph.runs[-1].text + suffix
    else:
        paragraph.add_run(suffix)


def fill_kashf_docx(template_path: Path, output_path: Path, gov_display: str, people: List[Dict]) -> None:
    """Fill a كشف_جنائي or كشف_سياسي template for a single governorate."""
    doc = docx.Document(str(template_path))
    table = doc.tables[0]

    # Row 0 is header, rows 1..20 are 20 blank rows
    needed_rows = 1 + len(people)
    while len(table.rows) < needed_rows:
        new_tr = copy.deepcopy(table.rows[-1]._tr)
        table._tbl.append(new_tr)

    for idx, person in enumerate(people, start=1):
        row = table.rows[idx]
        _set_cell_text_with_p_rpr(row.cells[0], str(idx))
        _set_cell_text_with_p_rpr(row.cells[1], person["name"])
        _set_cell_text_with_p_rpr(row.cells[2], person["discharge_date"])
        _set_cell_text_with_p_rpr(row.cells[3], person["enlist_date"])
        _set_cell_text_with_p_rpr(row.cells[4], "")  # تاريخ الميلاد: left blank for manual fill
        _set_cell_text_with_p_rpr(row.cells[5], gov_display)
        _set_cell_text_with_p_rpr(row.cells[6], person["village"])
        _set_cell_text_with_p_rpr(row.cells[7], person["police_no"])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def fill_bahth_docx(template_path: Path, output_path: Path, gov_display: str, people: List[Dict]) -> None:
    """Fill a بحث_جنائي or بحث_سياسي template for a single governorate."""
    doc = docx.Document(str(template_path))
    first_name = people[0]["name"] if people else ""
    last_name = people[-1]["name"] if people else ""
    count_str = "( %d )" % len(people)
    gov_addressee = "ب" + gov_display

    for p in doc.paragraphs:
        txt = p.text
        if "بسوهاج" in txt:
            _replace_across_runs(p, "بسوهاج", gov_addressee)
        elif "( )" in txt:
            _replace_across_runs(p, "( )", count_str)
        elif txt.lstrip().startswith("أولهم"):
            _append_to_paragraph_last_run(p, first_name)
        elif txt.lstrip().startswith("أخرهم") or txt.lstrip().startswith("آخرهم"):
            _append_to_paragraph_last_run(p, last_name)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def _parse_mogama_index(folder_name: str) -> Optional[int]:
    if not folder_name.startswith("مجمع "):
        return None
    suffix = folder_name[len("مجمع "):].strip()
    if suffix in BATCH_ORDINALS:
        return BATCH_ORDINALS.index(suffix) + 1
    if suffix.isdigit():
        return int(suffix)
    return None


def next_mogama_dir(batch_dir: Path) -> Tuple[Path, str]:
    """Find the next free مجمع <ordinal> directory inside batch_dir."""
    used_indices = set()
    if batch_dir.exists():
        for child in batch_dir.iterdir():
            if child.is_dir():
                idx = _parse_mogama_index(child.name)
                if idx is not None:
                    used_indices.add(idx)
    next_idx = 1
    while next_idx in used_indices:
        next_idx += 1
    ord_name = batch_ordinal_name(next_idx)
    return batch_dir / ord_name, ord_name


def export_batch_import(
    config: AppConfig,
    uploaded_bytes: bytes,
    original_filename: str,
    year: int,
    batch_month: int,
) -> Dict:
    """Process an uploaded batch .docx and generate all governorate folders and files."""
    if batch_month not in (1, 4, 7, 10):
        raise ValueError("رقم الدفعة يجب أن يكون 1 أو 4 أو 7 أو 10")

    # Archive uploaded original in state/imports/
    config.imports_archive_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_orig = re.sub(r'[<>:"/\\|?*]', "_", Path(original_filename).name) or "import.docx"
    archived_import = config.imports_archive_dir / ("%04d_batch%d_%s_%s" % (year, batch_month, ts, safe_orig))
    with archived_import.open("wb") as f:
        f.write(uploaded_bytes)

    parsed = parse_batch_import_docx(archived_import)
    groups = parsed["groups"]
    if not groups:
        raise ValueError("لم يتم العثور على أي مجندين صالحين في الملف المرفوع.")

    batch_dir = config.data_dir / str(year) / ("دفعة %d-%d سيستم" % (batch_month, year))
    mogama_dir, mogama_name = next_mogama_dir(batch_dir)
    mogama_dir.mkdir(parents=True, exist_ok=True)

    tpl_kashf_genai = config.templates_dir / "كشف_جنائي.docx"
    tpl_kashf_seyasi = config.templates_dir / "كشف_سياسي.docx"
    tpl_bahth_genai = config.templates_dir / "بحث_جنائي.docx"
    tpl_bahth_seyasi = config.templates_dir / "بحث_سياسي.docx"

    tmp_work_dir = config.state_dir / "tmp_convert" / uuid.uuid4().hex[:10]
    tmp_work_dir.mkdir(parents=True, exist_ok=True)

    gov_results: List[Dict] = []
    converters_used = set()
    warnings: List[str] = []

    try:
        for gk, ginfo in groups.items():
            gov_display = ginfo["display"]
            gov_folder = ginfo["folder"]
            people = ginfo["people"]
            gov_dir = mogama_dir / gov_folder
            gov_dir.mkdir(parents=True, exist_ok=True)

            # 1. Two كشف .docx files
            fill_kashf_docx(tpl_kashf_genai, gov_dir / KASHF_GENAI_FILENAME, gov_display, people)
            fill_kashf_docx(tpl_kashf_seyasi, gov_dir / KASHF_SEYASI_FILENAME, gov_display, people)

            # 2. Two بحث .doc files (filled as temp .docx then converted)
            tmp_bg = tmp_work_dir / ("%s_%s.docx" % (gov_folder, BAHTH_GENAI_BASENAME))
            tmp_bs = tmp_work_dir / ("%s_%s.docx" % (gov_folder, BAHTH_SEYASI_BASENAME))
            fill_bahth_docx(tpl_bahth_genai, tmp_bg, gov_display, people)
            fill_bahth_docx(tpl_bahth_seyasi, tmp_bs, gov_display, people)

            p_bg, conv_bg, warn_bg = convert_to_doc(tmp_bg, gov_dir / (BAHTH_GENAI_BASENAME + ".doc"))
            p_bs, conv_bs, warn_bs = convert_to_doc(tmp_bs, gov_dir / (BAHTH_SEYASI_BASENAME + ".doc"))
            converters_used.add(conv_bg)
            converters_used.add(conv_bs)
            if warn_bg and warn_bg not in warnings:
                warnings.append(warn_bg)
            if warn_bs and warn_bs not in warnings:
                warnings.append(warn_bs)

            gov_results.append(
                {
                    "gov_display": gov_display,
                    "gov_folder": gov_folder,
                    "count": len(people),
                    "path": str(gov_dir),
                    "files": [KASHF_GENAI_FILENAME, KASHF_SEYASI_FILENAME, p_bg.name, p_bs.name],
                }
            )
    finally:
        shutil.rmtree(str(tmp_work_dir), ignore_errors=True)

    logger.info(
        "Batch export complete: %s (%d governorates, %d people, converters=%s)",
        mogama_dir,
        len(gov_results),
        parsed["stats"]["valid"],
        ", ".join(sorted(converters_used)),
    )

    return {
        "year": year,
        "batch_month": batch_month,
        "mogama_name": mogama_name,
        "mogama_dir": str(mogama_dir),
        "rel_mogama_dir": str(mogama_dir.relative_to(config.data_dir)),
        "total_people": parsed["stats"]["valid"],
        "stats": parsed["stats"],
        "governorates": gov_results,
        "converters_used": sorted(converters_used),
        "warnings": warnings,
        "archived_import": str(archived_import),
    }


def list_batches(config: AppConfig) -> List[Dict]:
    """Scan data_dir for years -> دفعة -> مجمع -> governorates."""
    results: List[Dict] = []
    if not config.data_dir.exists():
        return results

    year_dirs = sorted(
        [d for d in config.data_dir.iterdir() if d.is_dir() and d.name.isdigit()],
        key=lambda p: int(p.name),
        reverse=True,
    )
    for ydir in year_dirs:
        year = int(ydir.name)
        batch_dirs = sorted(
            [d for d in ydir.iterdir() if d.is_dir() and d.name.startswith("دفعة ")],
            key=lambda p: p.name,
        )
        for bdir in batch_dirs:
            mogama_dirs = sorted(
                [d for d in bdir.iterdir() if d.is_dir() and d.name.startswith("مجمع ")],
                key=lambda p: (_parse_mogama_index(p.name) or 9999, p.name),
            )
            mogamas = []
            for mdir in mogama_dirs:
                govs = []
                for gdir in sorted([d for d in mdir.iterdir() if d.is_dir()], key=lambda p: p.name):
                    files = [f.name for f in sorted(gdir.iterdir()) if f.is_file()]
                    govs.append(
                        {
                            "name": gdir.name,
                            "rel_path": str(gdir.relative_to(config.data_dir)).replace("\\", "/"),
                            "file_count": len(files),
                        }
                    )
                mogamas.append(
                    {
                        "name": mdir.name,
                        "rel_path": str(mdir.relative_to(config.data_dir)).replace("\\", "/"),
                        "gov_count": len(govs),
                        "governorates": govs,
                    }
                )
            results.append(
                {
                    "year": year,
                    "batch_name": bdir.name,
                    "mogamas": mogamas,
                }
            )
    return results


def create_zip_bytes(folder: Path) -> bytes:
    """Zip all files inside folder (preserving relative structure) into memory."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for root, _dirs, files in os.walk(str(folder)):
            for fn in sorted(files):
                fpath = Path(root) / fn
                arcname = str(fpath.relative_to(folder.parent)).replace("\\", "/")
                zf.write(str(fpath), arcname=arcname)
    return buf.getvalue()
