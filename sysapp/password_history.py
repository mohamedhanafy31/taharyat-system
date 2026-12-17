# -*- coding: utf-8 -*-
"""Parse and persist historical monthly password files."""

import hashlib
import json
import os
import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import docx

from sysapp.config import AppConfig
from sysapp.logging_setup import get_logger
from sysapp.text_utils import clean_date_text, normalize_arabic_word, strip_bidi_and_ws

logger = get_logger("password_history")

_DATE_RE = re.compile(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})$")
_DIGITS_ONLY_RE = re.compile(r"^\d+$")
_HEADER_NORMS = set(["التاريخ", "الكلمة", "الكلمه", "تاريخ", "كلمة", "كلمه"])


def _is_valid_word(raw_word: str) -> bool:
    cleaned = strip_bidi_and_ws(raw_word)
    if not cleaned:
        return False
    if _DIGITS_ONLY_RE.match(cleaned):
        return False
    if _DATE_RE.match(clean_date_text(cleaned)):
        return False
    norm = normalize_arabic_word(cleaned)
    if not norm or norm in _HEADER_NORMS:
        return False
    return True


def _parse_date(raw_date: str) -> Optional[Tuple[int, int, int]]:
    dstr = clean_date_text(raw_date)
    m = _DATE_RE.match(dstr)
    if not m:
        return None
    day = int(m.group(1))
    month = int(m.group(2))
    year = int(m.group(3))
    try:
        datetime(year, month, day)
    except ValueError:
        return None
    return year, month, day


def parse_monthly_docx(path: Path, num_sites: int = 9) -> List[Dict]:
    """Parse a single monthly password .docx into a list of entry dicts."""
    doc = docx.Document(str(path))
    entries: List[Dict] = []
    for site_idx, table in enumerate(doc.tables[:num_sites]):
        for row in table.rows:
            cells = row.cells
            pairs = []
            if len(cells) >= 2:
                pairs.append((0, 1))
            if len(cells) >= 4:
                pairs.append((2, 3))
            for di, wi in pairs:
                parsed_date = _parse_date(cells[di].text)
                if parsed_date is None:
                    continue
                raw_word = strip_bidi_and_ws(cells[wi].text)
                if not _is_valid_word(raw_word):
                    continue
                year, month, day = parsed_date
                entries.append(
                    {
                        "year": year,
                        "month": month,
                        "day": day,
                        "site": site_idx,
                        "word": raw_word,
                        "norm": normalize_arabic_word(raw_word),
                    }
                )
    return entries


def _list_candidate_files(root: Path) -> List[Path]:
    """Monthly password .docx files that take part in the history (stable order)."""
    candidate_files: List[Path] = []
    for dirpath, dirnames, filenames in os.walk(str(root)):
        # Ignore New Folder, _archive, hidden/temp folders
        dirnames[:] = sorted(
            d for d in dirnames if d != "New Folder" and not d.startswith("_") and not d.startswith(".")
        )
        for fn in sorted(filenames):
            if not fn.lower().endswith(".docx"):
                continue
            if fn.startswith("~$") or fn == "يومية كلمة سر.docx":
                continue
            candidate_files.append(Path(dirpath) / fn)
    return candidate_files


def compute_files_fingerprint(config: AppConfig) -> str:
    """Cheap fingerprint (relative path + size + mtime) of the files the history is built from."""
    root = config.passwords_root
    if not root.exists():
        return "none"
    h = hashlib.sha1()
    for fpath in _list_candidate_files(root):
        try:
            st = fpath.stat()
        except OSError:
            continue
        rel = str(fpath.relative_to(root)).replace("\\", "/")
        h.update(("%s|%d|%d\n" % (rel, st.st_size, int(st.st_mtime))).encode("utf-8"))
    h.update(("sites=%d" % len(config.sites)).encode("utf-8"))
    return h.hexdigest()


def scan_password_history(config: AppConfig) -> List[Dict]:
    """Scan all historical monthly password .docx files under passwords_root."""
    root = config.passwords_root
    if not root.exists():
        logger.warning("Passwords root does not exist: %s", root)
        return []

    candidate_files = _list_candidate_files(root)

    # Group parsed results by primary (year, month) to resolve duplicates (e.g. معدلة)
    by_ym: Dict[Tuple[int, int], List[Tuple[Path, List[Dict]]]] = {}
    for fpath in candidate_files:
        try:
            parsed = parse_monthly_docx(fpath, num_sites=len(config.sites))
        except Exception as exc:
            logger.error("Failed to parse %s: %s", fpath, exc)
            continue
        if not parsed:
            logger.warning("No entries parsed from %s", fpath)
            continue
        ym_counts = Counter((e["year"], e["month"]) for e in parsed)
        primary_ym = ym_counts.most_common(1)[0][0]
        by_ym.setdefault(primary_ym, []).append((fpath, parsed))

    all_entries: List[Dict] = []
    for ym in sorted(by_ym.keys()):
        items = by_ym[ym]
        chosen_path, chosen_entries = items[0]
        if len(items) > 1:
            # Prefer file whose name contains 'معدلة'
            modified = [it for it in items if "معدلة" in it[0].name]
            if modified:
                chosen_path, chosen_entries = modified[-1]
            else:
                # Prefer the one with more entries
                chosen_path, chosen_entries = max(items, key=lambda it: len(it[1]))
            logger.info(
                "Duplicate files for %04d-%02d: chose %s (from %d files)",
                ym[0],
                ym[1],
                chosen_path.name,
                len(items),
            )
        all_entries.extend(chosen_entries)

    logger.info("Scanned %d files, collected %d password entries.", len(candidate_files), len(all_entries))
    return all_entries


def save_history(config: AppConfig, entries: List[Dict]) -> None:
    """Persist password history JSON to state_dir."""
    config.state_dir.mkdir(parents=True, exist_ok=True)
    payload = {
        "version": 1,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
        "count": len(entries),
        "fingerprint": compute_files_fingerprint(config),
        "entries": entries,
    }
    tmp_path = config.passwords_history_file.with_suffix(".json.tmp")
    with tmp_path.open("w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    tmp_path.replace(config.passwords_history_file)
    logger.info("Saved %d history entries to %s", len(entries), config.passwords_history_file)


def load_or_scan_history(config: AppConfig) -> List[Dict]:
    """Load passwords_history.json if present, otherwise scan docx files and save."""
    hfile = config.passwords_history_file
    if hfile.exists():
        try:
            with hfile.open("r", encoding="utf-8") as f:
                data = json.load(f)
            entries = data.get("entries", [])
            if isinstance(entries, list):
                if data.get("fingerprint") == compute_files_fingerprint(config):
                    return entries
                logger.info("Password files changed on disk since last scan; rescanning history.")
        except Exception as exc:
            logger.warning("Failed to read %s (%s); rescanning.", hfile, exc)
    entries = scan_password_history(config)
    save_history(config, entries)
    return entries


def rescan_history(config: AppConfig) -> List[Dict]:
    """Force rescan of historical docx files and update passwords_history.json."""
    entries = scan_password_history(config)
    save_history(config, entries)
    return entries


def append_month_to_history(config: AppConfig, year: int, month: int, new_entries: List[Dict]) -> List[Dict]:
    """Replace any existing entries for (year, month) and append new_entries."""
    existing = load_or_scan_history(config)
    filtered = [e for e in existing if not (e["year"] == year and e["month"] == month)]
    filtered.extend(new_entries)
    save_history(config, filtered)
    return filtered


def load_extra_words(config: AppConfig) -> List[Dict]:
    """Load persistent user-added extra words from state/extra_words.json."""
    efile = config.extra_words_file
    if not efile.exists():
        return []
    try:
        with efile.open("r", encoding="utf-8") as f:
            data = json.load(f)
        words = data.get("words", [])
        if isinstance(words, list):
            return [w for w in words if isinstance(w, dict) and w.get("word")]
    except Exception as exc:
        logger.warning("Failed to read %s (%s)", efile, exc)
    return []


def save_extra_words(config: AppConfig, words: List[Dict]) -> None:
    """Persist extra words list to state/extra_words.json."""
    config.state_dir.mkdir(parents=True, exist_ok=True)
    payload = {
        "version": 1,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
        "count": len(words),
        "words": words,
    }
    tmp_path = config.extra_words_file.with_suffix(".json.tmp")
    with tmp_path.open("w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    tmp_path.replace(config.extra_words_file)
    logger.info("Saved %d extra words to %s", len(words), config.extra_words_file)


def add_extra_words(config: AppConfig, raw_text: str, entries: Optional[List[Dict]] = None) -> Dict:
    """Parse bulk text of words, deduplicate against full pool + extras, and persist."""
    if entries is None:
        entries = load_or_scan_history(config)
    hist_norms = set()
    for e in entries:
        nw = e.get("norm") or normalize_arabic_word(e.get("word", ""))
        if nw:
            hist_norms.add(nw)

    extras = load_extra_words(config)
    extra_norms = set()
    for w in extras:
        nw = w.get("norm") or normalize_arabic_word(w.get("word", ""))
        if nw:
            extra_norms.add(nw)

    tokens = re.split(r"[\s,،]+", raw_text or "")
    added: List[str] = []
    skipped_duplicates: List[str] = []
    rejected: List[str] = []
    now_str = datetime.now().isoformat(timespec="seconds")

    for raw_tok in tokens:
        tok = strip_bidi_and_ws(raw_tok)
        if not tok:
            continue
        if len(tok) > 30:
            rejected.append("%s (أطول من 30 حرف)" % tok[:20])
            continue
        if not _is_valid_word(tok):
            rejected.append("%s (غير صالحة)" % tok)
            continue
        nw = normalize_arabic_word(tok)
        if not nw:
            rejected.append("%s (فارغة بعد التطبيع)" % tok)
            continue
        if nw in hist_norms or nw in extra_norms:
            skipped_duplicates.append(tok)
            continue
        extra_norms.add(nw)
        extras.append({"word": tok, "norm": nw, "added_at": now_str})
        added.append(tok)

    if added:
        save_extra_words(config, extras)

    return {
        "added": added,
        "skipped_duplicates": skipped_duplicates,
        "rejected": rejected,
        "total_extras": len(extras),
    }


def delete_extra_word(config: AppConfig, norm: str) -> bool:
    """Delete an extra word by normalized key. Never touches historical words."""
    target_norm = normalize_arabic_word(norm)
    extras = load_extra_words(config)
    new_extras = [
        w for w in extras
        if (w.get("norm") or normalize_arabic_word(w.get("word", ""))) != target_norm
    ]
    if len(new_extras) == len(extras):
        return False
    save_extra_words(config, new_extras)
    logger.info("Deleted extra word norm=%s", target_norm)
    return True
