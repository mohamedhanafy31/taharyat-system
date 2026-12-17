# -*- coding: utf-8 -*-
"""Read and write monthly password .docx files preserving template formatting."""

import shutil
from datetime import datetime
from pathlib import Path
from typing import Dict, Optional

import docx

from sysapp.config import AppConfig
from sysapp.logging_setup import get_logger
from sysapp.text_utils import monthly_password_filename

logger = get_logger("docx_passwords")


def _set_cell_text_preserve_format(cell, text: str) -> None:
    """Set text in the first paragraph's first run (preserving formatting) and clear extra runs."""
    if not cell.paragraphs:
        cell.text = text
        return
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for extra in p.runs[1:]:
            extra.text = ""
    else:
        p.add_run(text)
    for extra_p in cell.paragraphs[1:]:
        for r in extra_p.runs:
            r.text = ""


def monthly_output_path(config: AppConfig, year: int, month: int) -> Path:
    """Return target .docx path for a given year/month."""
    return config.passwords_root / str(year) / monthly_password_filename(year, month)


def archive_existing_monthly_file(target_path: Path) -> Optional[Path]:
    """Move an existing monthly .docx file to _archive subfolder with timestamp suffix."""
    if not target_path.exists():
        return None
    archive_dir = target_path.parent / "_archive"
    archive_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    archived = archive_dir / ("%s_%s%s" % (target_path.stem, ts, target_path.suffix))
    shutil.move(str(target_path), str(archived))
    logger.info("Archived existing monthly file %s -> %s", target_path, archived)
    return archived


def write_monthly_docx(
    config: AppConfig,
    generated: Dict,
    overwrite: bool = False,
) -> Path:
    """Write generated month passwords into a copy of templates/كلمات_سر_شهري.docx."""
    year = int(generated["year"])
    month = int(generated["month"])
    days_in_month = int(generated["days_in_month"])
    grid: Dict[int, Dict[int, str]] = generated["grid"]

    target = monthly_output_path(config, year, month)
    if target.exists():
        if not overwrite:
            raise FileExistsError("Monthly file already exists: %s" % target)
        archive_existing_monthly_file(target)

    target.parent.mkdir(parents=True, exist_ok=True)
    template_path = config.templates_dir / "كلمات_سر_شهري.docx"
    doc = docx.Document(str(template_path))

    num_sites = len(config.sites)
    for site_idx, table in enumerate(doc.tables[:num_sites]):
        site_days = grid.get(site_idx, {})
        # Row 0 is header. Rows 1..16: left half days 1..16, right half days 17..31 (row 16 right half is blank)
        for row_idx in range(1, min(17, len(table.rows))):
            row = table.rows[row_idx]
            day_left = row_idx
            day_right = row_idx + 16

            # Left half (cols 0, 1): days 1..16
            if day_left <= days_in_month:
                _set_cell_text_preserve_format(row.cells[0], "%d/%d/%d" % (day_left, month, year))
                _set_cell_text_preserve_format(row.cells[1], site_days.get(day_left, ""))
            else:
                _set_cell_text_preserve_format(row.cells[0], "")
                _set_cell_text_preserve_format(row.cells[1], "")

            # Right half (cols 2, 3): days 17..31
            if len(row.cells) >= 4:
                if day_right <= days_in_month:
                    _set_cell_text_preserve_format(row.cells[2], "%d/%d/%d" % (day_right, month, year))
                    _set_cell_text_preserve_format(row.cells[3], site_days.get(day_right, ""))
                else:
                    _set_cell_text_preserve_format(row.cells[2], "")
                    _set_cell_text_preserve_format(row.cells[3], "")

    doc.save(str(target))
    logger.info("Wrote monthly password file: %s", target)
    return target
