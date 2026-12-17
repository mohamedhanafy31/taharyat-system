# -*- coding: utf-8 -*-
"""Monthly password generator with strict constraints and least-recently-used fallback."""

import calendar
import secrets
from collections import Counter
from datetime import date
from typing import Dict, List, Optional, Set, Tuple

from sysapp.logging_setup import get_logger
from sysapp.text_utils import normalize_arabic_word

logger = get_logger("password_gen")


def build_word_pool(entries: List[Dict], extra_words: Optional[List[Dict]] = None) -> Dict[str, str]:
    """Build {norm_word: preferred_display_word} from historical entries + user extra words."""
    by_norm: Dict[str, Counter] = {}
    for e in entries:
        norm = e.get("norm") or normalize_arabic_word(e.get("word", ""))
        word = (e.get("word") or "").strip()
        if not norm or not word:
            continue
        if norm not in by_norm:
            by_norm[norm] = Counter()
        by_norm[norm][word] += 1

    pool: Dict[str, str] = {}
    for norm, counts in by_norm.items():
        # Most frequent display spelling; tie-break by shorter string (fewer tatweels)
        best = sorted(counts.items(), key=lambda kv: (-kv[1], len(kv[0]), kv[0]))[0][0]
        pool[norm] = best

    if extra_words:
        for w in extra_words:
            word = (w.get("word") or "").strip()
            norm = w.get("norm") or normalize_arabic_word(word)
            if norm and word and norm not in pool:
                pool[norm] = word
    return pool


def get_strictly_available_words(
    entries: List[Dict],
    year: int,
    month: int,
    extra_words: Optional[List[Dict]] = None,
) -> Set[str]:
    """Return set of normalized words strictly allowed for (year, month) by generator rules."""
    pool = build_word_pool(entries, extra_words=extra_words)
    used_in_month: Set[str] = set()
    for e in entries:
        if int(e["year"]) == year and int(e["month"]) == month:
            continue
        if int(e["month"]) == month:
            nw = e.get("norm") or normalize_arabic_word(e.get("word", ""))
            if nw:
                used_in_month.add(nw)
    return set(nw for nw in pool.keys() if nw not in used_in_month)


def generate_month_passwords(
    entries: List[Dict],
    year: int,
    month: int,
    num_sites: int = 9,
    rng: Optional[secrets.SystemRandom] = None,
    extra_words: Optional[List[Dict]] = None,
) -> Dict:
    """Generate a full month of passwords (num_sites x days_in_month).

    Returns a dict with:
      - year, month, days_in_month, num_sites
      - grid: Dict[site_idx, Dict[day, str]] (display words)
      - entries: List[Dict] ready for history persistence
      - strict_count, fallback_count, warnings: List[str]
    """
    if rng is None:
        rng = secrets.SystemRandom()

    pool = build_word_pool(entries, extra_words=extra_words)
    if not pool:
        raise ValueError("Word pool is empty; cannot generate passwords.")

    days_in_month = calendar.monthrange(year, month)[1]
    all_norms = list(pool.keys())

    # Exclude entries from the target (year, month) itself if regenerating
    prior = [e for e in entries if not (e["year"] == year and e["month"] == month)]

    used_on_md: Dict[Tuple[int, int], Set[str]] = {}
    used_in_month: Dict[int, Set[str]] = {}
    last_used: Dict[str, Tuple[int, int, int]] = {}

    for e in prior:
        nw = e.get("norm") or normalize_arabic_word(e.get("word", ""))
        if not nw:
            continue
        ey, em, ed = int(e["year"]), int(e["month"]), int(e["day"])
        used_on_md.setdefault((em, ed), set()).add(nw)
        used_in_month.setdefault(em, set()).add(nw)
        prev_d = last_used.get(nw, (0, 0, 0))
        if (ey, em, ed) > prev_d:
            last_used[nw] = (ey, em, ed)

    month_forbidden = used_in_month.get(month, set())
    month_used: Set[str] = set()
    grid: Dict[int, Dict[int, str]] = {s: {} for s in range(num_sites)}
    out_entries: List[Dict] = []
    warnings: List[str] = []
    strict_count = 0
    fallback_count = 0

    def _pick_oldest(candidates: List[str]) -> str:
        # Group by oldest last_used date, then pick randomly among ties
        min_date = min(last_used.get(c, (0, 0, 0)) for c in candidates)
        tied = [c for c in candidates if last_used.get(c, (0, 0, 0)) == min_date]
        return rng.choice(tied)

    for day in range(1, days_in_month + 1):
        day_used: Set[str] = set()
        day_forbidden = used_on_md.get((month, day), set())
        for site_idx in range(num_sites):
            # Tier 1: Strict R1 (not used on same (month, day), not used in same month across years, not used in this month)
            cands = [
                w
                for w in all_norms
                if w not in day_forbidden and w not in month_forbidden and w not in month_used
            ]
            if cands:
                chosen_norm = rng.choice(cands)
                strict_count += 1
            else:
                fallback_count += 1
                # Tier 2: Not used on exact (month, day), not used in this month-file
                cands2 = [w for w in all_norms if w not in day_forbidden and w not in month_used]
                if cands2:
                    chosen_norm = _pick_oldest(cands2)
                    lu = last_used.get(chosen_norm, (0, 0, 0))
                    warnings.append(
                        "يوم %d/%d موقع %d: استُخدمت الكلمة '%s' (بديل: سبق استخدامها في نفس الشهر سنة %d)"
                        % (day, month, site_idx + 1, pool[chosen_norm], lu[0])
                    )
                else:
                    # Tier 3: Not used in this month-file (even if used on same (month, day) in another year)
                    cands3 = [w for w in all_norms if w not in month_used]
                    if cands3:
                        chosen_norm = _pick_oldest(cands3)
                        lu = last_used.get(chosen_norm, (0, 0, 0))
                        warnings.append(
                            "يوم %d/%d موقع %d: استُخدمت الكلمة '%s' (بديل: سبق استخدامها في هذا اليوم %d/%d/%d)"
                            % (day, month, site_idx + 1, pool[chosen_norm], lu[2], lu[1], lu[0])
                        )
                    else:
                        # Tier 4: Pool smaller than month slots; avoid same-day duplicate
                        cands4 = [w for w in all_norms if w not in day_used]
                        if not cands4:
                            cands4 = list(all_norms)
                        chosen_norm = _pick_oldest(cands4)
                        warnings.append(
                            "يوم %d/%d موقع %d: تكرار اضطراري داخل نفس الشهر للكلمة '%s' (حجم القاموس %d)"
                            % (day, month, site_idx + 1, pool[chosen_norm], len(all_norms))
                        )

            month_used.add(chosen_norm)
            day_used.add(chosen_norm)
            disp_word = pool[chosen_norm]
            grid[site_idx][day] = disp_word
            out_entries.append(
                {
                    "year": year,
                    "month": month,
                    "day": day,
                    "site": site_idx,
                    "word": disp_word,
                    "norm": chosen_norm,
                }
            )

    logger.info(
        "Generated %04d-%02d: %d slots (strict=%d, fallback=%d, warnings=%d)",
        year,
        month,
        len(out_entries),
        strict_count,
        fallback_count,
        len(warnings),
    )

    return {
        "year": year,
        "month": month,
        "days_in_month": days_in_month,
        "num_sites": num_sites,
        "grid": grid,
        "entries": out_entries,
        "strict_count": strict_count,
        "fallback_count": fallback_count,
        "warnings": warnings,
        "pool_size": len(pool),
    }


def compute_pool_health(
    entries: List[Dict],
    num_sites: int = 9,
    extra_words: Optional[List[Dict]] = None,
    ref_date: Optional[date] = None,
) -> Dict:
    """Compute pool statistics, strict availability, years_left, and danger/warning levels."""
    hist_pool = build_word_pool(entries)
    pool = build_word_pool(entries, extra_words=extra_words)
    pool_size = len(pool)
    historical_count = len(hist_pool)
    extra_count = max(0, pool_size - historical_count)

    used_in_month: Dict[int, Set[str]] = {m: set() for m in range(1, 13)}
    used_on_md: Dict[Tuple[int, int], Set[str]] = {}

    for e in entries:
        nw = e.get("norm") or normalize_arabic_word(e.get("word", ""))
        if not nw:
            continue
        em = int(e["month"])
        ed = int(e["day"])
        if 1 <= em <= 12:
            used_in_month[em].add(nw)
            used_on_md.setdefault((em, ed), set()).add(nw)

    if ref_date is None:
        ref_date = date.today()

    months_info = []
    for m in range(1, 13):
        next_year = ref_date.year if m >= ref_date.month else (ref_date.year + 1)
        days = calendar.monthrange(next_year, m)[1]
        needed = days * num_sites
        used_m = len(used_in_month[m])
        free_m = max(0, pool_size - used_m)
        years_left = free_m // needed if needed > 0 else 0

        if free_m < needed * 1.1:
            level = "danger"
        elif years_left < 3:
            level = "warning"
        else:
            level = "ok"

        add_needed = max(0, needed * 3 - free_m)

        low_days = []
        for d in range(1, days + 1):
            free_day = max(0, pool_size - len(used_on_md.get((m, d), set())))
            if free_day < num_sites:
                low_days.append({"day": d, "free": free_day})

        months_info.append(
            {
                "month": m,
                "next_year": next_year,
                "days": days,
                "needed": needed,
                "used_in_history": used_m,
                "free_strict": free_m,
                "years_left": years_left,
                "level": level,
                "add_needed": add_needed,
                "low_days": low_days,
                "strict_possible": free_m >= needed,
            }
        )

    levels = [m["level"] for m in months_info]
    if "danger" in levels:
        overall_level = "danger"
    elif "warning" in levels:
        overall_level = "warning"
    else:
        overall_level = "ok"

    min_years_left = min(m["years_left"] for m in months_info) if months_info else 0
    worst_months = [m["month"] for m in months_info if m["level"] == overall_level]
    overall_add_needed = max(m["add_needed"] for m in months_info) if months_info else 0
    total_low_days = sum(len(m["low_days"]) for m in months_info)

    return {
        "pool_size": pool_size,
        "historical_count": historical_count,
        "extra_count": extra_count,
        "total_entries": len(entries),
        "months": months_info,
        "overall_level": overall_level,
        "min_years_left": min_years_left,
        "worst_months": worst_months,
        "overall_add_needed": overall_add_needed,
        "total_low_days": total_low_days,
    }
