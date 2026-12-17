# -*- coding: utf-8 -*-
"""Arabic text normalization, sanitization, and constants."""

import re
from typing import Dict, List

EGYPTIAN_MONTHS: Dict[int, str] = {
    1: "يناير",
    2: "فبراير",
    3: "مارس",
    4: "ابريل",
    5: "مايو",
    6: "يونيو",
    7: "يوليو",
    8: "اغسطس",
    9: "سبتمبر",
    10: "اكتوبر",
    11: "نوفمبر",
    12: "ديسمبر",
}

BATCH_ORDINALS: List[str] = [
    "اول",
    "ثاني",
    "ثالث",
    "رابع",
    "خامس",
    "سادس",
    "سابع",
    "ثامن",
    "تاسع",
    "عاشر",
]

# Exact reference output file names (byte-for-byte from sample folder)
KASHF_GENAI_FILENAME = "جنائى كشف.docx"
KASHF_SEYASI_FILENAME = "سياسي كشف.docx"
BAHTH_GENAI_BASENAME = "جنائي بحث"
BAHTH_SEYASI_BASENAME = "سياسي بحث"

_BIDI_RE = re.compile(r"[\u200e\u200f\u202a-\u202e\ufeff]")
_TATWEEL_DIACRITICS_RE = re.compile(r"[\u0640\u064b-\u065f\u0670\u06d6-\u06ed]")
_WS_RE = re.compile(r"\s+")
_WIN_ILLEGAL_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def strip_bidi_and_ws(text: str) -> str:
    """Remove directional marks (U+200E/U+200F/etc.) and normalize outer/inner whitespace."""
    cleaned = _BIDI_RE.sub("", text or "")
    return _WS_RE.sub(" ", cleaned).strip()


def clean_date_text(text: str) -> str:
    """Strip directional marks and whitespace from a date string."""
    return _BIDI_RE.sub("", text or "").strip()


def normalize_arabic_word(word: str) -> str:
    """Normalize Arabic password word for comparison/deduplication.

    Strips tatweel (U+0640) and diacritics, unifies أ/إ/آ -> ا and ى -> ي,
    and collapses whitespace.
    """
    s = strip_bidi_and_ws(word)
    s = _TATWEEL_DIACRITICS_RE.sub("", s)
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    s = s.replace("ى", "ي")
    return _WS_RE.sub(" ", s).strip()


def clean_governorate_display(raw_gov: str) -> str:
    """Return clean governorate display name without leading 'محافظة'/'محافظه'."""
    s = strip_bidi_and_ws(raw_gov)
    s = _TATWEEL_DIACRITICS_RE.sub("", s)
    s = _WS_RE.sub(" ", s).strip()
    # Strip leading محافظة or محافظه
    s = re.sub(r"^(?:محافظة|محافظه)\s+", "", s)
    return s.strip()


def governorate_group_key(raw_gov: str) -> str:
    """Return normalized grouping key for a governorate (unifies ة/ه, أ/إ/آ, ى/ي)."""
    disp = clean_governorate_display(raw_gov)
    s = disp.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    s = s.replace("ى", "ي").replace("ة", "ه")
    return _WS_RE.sub(" ", s).strip()


def sanitize_windows_name(name: str, fallback: str = "غير_محدد") -> str:
    """Sanitize a folder/file name component for Windows while keeping Arabic intact."""
    s = strip_bidi_and_ws(name)
    s = _WIN_ILLEGAL_RE.sub("_", s)
    s = s.rstrip(". ")
    if not s or s in (".", ".."):
        return fallback
    return s


def batch_ordinal_name(index_1_based: int) -> str:
    """Return 'مجمع اول', ..., 'مجمع عاشر', 'مجمع 11', ..."""
    if 1 <= index_1_based <= len(BATCH_ORDINALS):
        return "مجمع %s" % BATCH_ORDINALS[index_1_based - 1]
    return "مجمع %d" % index_1_based


def month_arabic_name(month: int) -> str:
    """Return Egyptian Arabic month name for 1..12."""
    return EGYPTIAN_MONTHS[month]


def monthly_password_filename(year: int, month: int) -> str:
    """Return output filename like '1كلمة سر يناير 2027.docx'."""
    return "%dكلمة سر %s %d.docx" % (month, month_arabic_name(month), year)
