# -*- coding: utf-8 -*-
"""Word Explorer: single-pass aggregation, filtering, sorting, pagination, and CSV export."""

import csv
import io
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from sysapp.config import AppConfig
from sysapp.password_gen import build_word_pool, get_strictly_available_words
from sysapp.text_utils import month_arabic_name, normalize_arabic_word

# In-memory cache keyed by (hist_mtime_ns, extra_mtime_ns, next_ym)
_INDEX_CACHE: Dict[Tuple, List[Dict]] = {}


def _file_mtime_ns(path: Path) -> int:
    try:
        return path.stat().st_mtime_ns
    except OSError:
        return -1


def build_word_explorer_index(
    entries: List[Dict],
    extra_words: Optional[List[Dict]],
    next_year: int,
    next_month: int,
) -> List[Dict]:
    """Aggregate per-word usage statistics in a single pass over entries."""
    pool = build_word_pool(entries, extra_words=extra_words)
    avail_set = get_strictly_available_words(entries, next_year, next_month, extra_words=extra_words)

    hist_norms: Set[str] = set()
    stats: Dict[str, Dict[str, Any]] = {}

    for e in entries:
        nw = e.get("norm") or normalize_arabic_word(e.get("word", ""))
        if not nw or nw not in pool:
            continue
        hist_norms.add(nw)
        st = stats.get(nw)
        if st is None:
            st = {
                "usage_count": 0,
                "month_counts": [0] * 12,
                "years": set(),
                "sites": set(),
                "first_date": None,
                "last_date": None,
            }
            stats[nw] = st

        y = int(e["year"])
        m = int(e["month"])
        d = int(e["day"])
        site = int(e["site"])

        st["usage_count"] += 1
        if 1 <= m <= 12:
            st["month_counts"][m - 1] += 1
        st["years"].add(y)
        st["sites"].add(site)
        dt = (y, m, d)
        if st["first_date"] is None or dt < st["first_date"]:
            st["first_date"] = dt
        if st["last_date"] is None or dt > st["last_date"]:
            st["last_date"] = dt

    records: List[Dict] = []
    for nw, disp in pool.items():
        st = stats.get(nw)
        is_hist = nw in hist_norms
        source = "historical" if is_hist else "extra"
        source_ar = "تاريخية" if is_hist else "مضافة"

        if st is not None:
            m_counts = st["month_counts"]
            years_sorted = sorted(st["years"])
            fd = st["first_date"]
            ld = st["last_date"]
            usage_count = st["usage_count"]
            distinct_months = sum(1 for c in m_counts if c > 0)
            distinct_sites = len(st["sites"])
        else:
            m_counts = [0] * 12
            years_sorted = []
            fd = None
            ld = None
            usage_count = 0
            distinct_months = 0
            distinct_sites = 0

        is_used = usage_count > 0
        is_avail = nw in avail_set
        records.append(
            {
                "norm": nw,
                "word": disp,
                "source": source,
                "source_ar": source_ar,
                "usage_count": usage_count,
                "month_counts": m_counts,
                "distinct_months": distinct_months,
                "years": years_sorted,
                "years_str": ", ".join(str(y) for y in years_sorted) if years_sorted else "-",
                "first_date": fd,
                "first_date_str": ("%d/%d/%d" % (fd[2], fd[1], fd[0])) if fd else "-",
                "last_date": ld,
                "last_date_str": ("%d/%d/%d" % (ld[2], ld[1], ld[0])) if ld else "-",
                "distinct_sites": distinct_sites,
                "is_used": is_used,
                "status_ar": "مستخدمة" if is_used else "لم تستخدم",
                "avail_next_month": is_avail,
                "avail_ar": "متاحة" if is_avail else "غير متاحة",
            }
        )
    return records


def get_cached_word_explorer_index(
    config: AppConfig,
    entries: List[Dict],
    extra_words: List[Dict],
    next_year: int,
    next_month: int,
) -> List[Dict]:
    """Return cached word explorer index keyed by history + extra_words mtimes."""
    key = (
        str(config.passwords_history_file),
        _file_mtime_ns(config.passwords_history_file),
        str(config.extra_words_file),
        _file_mtime_ns(config.extra_words_file),
        next_year,
        next_month,
    )
    cached = _INDEX_CACHE.get(key)
    if cached is not None:
        return cached
    records = build_word_explorer_index(entries, extra_words, next_year, next_month)
    if len(_INDEX_CACHE) > 4:
        _INDEX_CACHE.clear()
    _INDEX_CACHE[key] = records
    return records


def _safe_int(val: Any, default: Optional[int] = None) -> Optional[int]:
    if val is None or val == "":
        return default
    try:
        return int(val)
    except (ValueError, TypeError):
        return default


def filter_word_records(records: List[Dict], params: Dict[str, str]) -> List[Dict]:
    """Filter word records based on validated GET parameters."""
    q_raw = (params.get("q") or "").strip()
    q_norm = normalize_arabic_word(q_raw)

    source = params.get("source", "all")
    if source not in ("all", "historical", "extra"):
        source = "all"

    used_month = _safe_int(params.get("month"), 0) or 0
    if not (1 <= used_month <= 12):
        used_month = 0

    unused_month = _safe_int(params.get("unused_month"), 0) or 0
    if not (1 <= unused_month <= 12):
        unused_month = 0

    year_f = _safe_int(params.get("year"), 0) or 0
    if year_f < 1900 or year_f > 2200:
        year_f = 0

    used_f = params.get("used", "all")
    if used_f not in ("all", "used", "never"):
        used_f = "all"

    avail_f = params.get("avail", "all")
    if avail_f not in ("all", "yes", "no"):
        avail_f = "all"

    min_u = _safe_int(params.get("min"), None)
    if min_u is not None and min_u < 0:
        min_u = None
    max_u = _safe_int(params.get("max"), None)
    if max_u is not None and max_u < 0:
        max_u = None

    out: List[Dict] = []
    for r in records:
        if q_raw:
            if q_norm:
                if q_norm not in r["norm"] and q_raw not in r["word"]:
                    continue
            elif q_raw not in r["word"]:
                continue
        if source != "all" and r["source"] != source:
            continue
        if used_month and r["month_counts"][used_month - 1] == 0:
            continue
        if unused_month and r["month_counts"][unused_month - 1] > 0:
            continue
        if year_f and year_f not in r["years"]:
            continue
        if used_f == "used" and not r["is_used"]:
            continue
        if used_f == "never" and r["is_used"]:
            continue
        if avail_f == "yes" and not r["avail_next_month"]:
            continue
        if avail_f == "no" and r["avail_next_month"]:
            continue
        if min_u is not None and r["usage_count"] < min_u:
            continue
        if max_u is not None and r["usage_count"] > max_u:
            continue
        out.append(r)
    return out


_VALID_SORT_KEYS = set(
    ["word", "source", "usage", "nmonths", "years", "first", "last", "sites", "status", "avail"]
    + ["m%d" % i for i in range(1, 13)]
)


def sort_word_records(records: List[Dict], sort_key: str, sort_dir: str) -> Tuple[List[Dict], str, str]:
    """Sort records stably by sort_key/sort_dir with normalized Arabic tie-break."""
    if sort_key not in _VALID_SORT_KEYS:
        sort_key = "word"
    if sort_dir not in ("asc", "desc"):
        sort_dir = "asc"

    res = list(records)
    # Secondary tie-break: normalized Arabic word ascending
    res.sort(key=lambda r: r["norm"])

    reverse = sort_dir == "desc"
    if sort_key == "word":
        if reverse:
            res.reverse()
        return res, sort_key, sort_dir

    if sort_key.startswith("m") and sort_key[1:].isdigit():
        idx = int(sort_key[1:]) - 1
        res.sort(key=lambda r: r["month_counts"][idx], reverse=reverse)
        return res, sort_key, sort_dir

    key_funcs = {
        "source": lambda r: r["source_ar"],
        "usage": lambda r: r["usage_count"],
        "nmonths": lambda r: r["distinct_months"],
        "years": lambda r: (len(r["years"]), r["years"][0] if r["years"] else 0),
        "first": lambda r: r["first_date"] or (0, 0, 0),
        "last": lambda r: r["last_date"] or (0, 0, 0),
        "sites": lambda r: r["distinct_sites"],
        "status": lambda r: (1 if r["is_used"] else 0, r["usage_count"]),
        "avail": lambda r: 1 if r["avail_next_month"] else 0,
    }
    res.sort(key=key_funcs[sort_key], reverse=reverse)
    return res, sort_key, sort_dir


def paginate_records(records: List[Dict], page_raw: str, per_raw: str) -> Dict[str, Any]:
    """Paginate records safely, clamping bad page/per values to defaults."""
    per_str = per_raw if per_raw in ("50", "100", "250", "all") else "100"
    total = len(records)
    if per_str == "all":
        return {
            "items": records,
            "page": 1,
            "per": "all",
            "total": total,
            "total_pages": 1,
            "start_idx": 1 if total else 0,
            "end_idx": total,
        }

    per_n = int(per_str)
    total_pages = max(1, (total + per_n - 1) // per_n)
    page = _safe_int(page_raw, 1) or 1
    if page < 1:
        page = 1
    if page > total_pages:
        page = total_pages

    start = (page - 1) * per_n
    end = min(total, start + per_n)
    return {
        "items": records[start:end],
        "page": page,
        "per": per_str,
        "total": total,
        "total_pages": total_pages,
        "start_idx": (start + 1) if total else 0,
        "end_idx": end,
    }


def export_words_csv(records: List[Dict]) -> bytes:
    """Export filtered/sorted word records as UTF-8 with BOM CSV for Excel."""
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    month_headers = ["شهر %d (%s)" % (m, month_arabic_name(m)) for m in range(1, 13)]
    writer.writerow(
        ["الكلمة", "المصدر", "عدد مرات الاستخدام", "عدد الشهور"]
        + month_headers
        + ["السنوات", "أول استخدام", "آخر استخدام", "عدد المواقع", "الحالة", "متاحة للشهر القادم"]
    )
    for r in records:
        writer.writerow(
            [r["word"], r["source_ar"], r["usage_count"], r["distinct_months"]]
            + list(r["month_counts"])
            + [
                r["years_str"],
                r["first_date_str"],
                r["last_date_str"],
                r["distinct_sites"],
                r["status_ar"],
                r["avail_ar"],
            ]
        )
    return buf.getvalue().encode("utf-8-sig")
