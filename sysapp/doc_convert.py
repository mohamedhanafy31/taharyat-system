# -*- coding: utf-8 -*-
"""Convert .docx files to legacy binary .doc (Word 97-2003)."""

import os
import shutil
import tempfile
import subprocess
import uuid
from pathlib import Path
from typing import Optional, Tuple

from sysapp.logging_setup import get_logger

logger = get_logger("doc_convert")


def _find_libreoffice() -> Optional[str]:
    """Locate soffice / libreoffice binary across Linux and Windows."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    candidates = [
        "/snap/bin/libreoffice",
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if Path(c).exists():
            return c
    return None


def _convert_via_word_com(docx_path: Path, doc_target_path: Path) -> bool:
    """Try converting via Microsoft Word COM on Windows (lazy pywin32 import)."""
    if os.name != "nt":
        return False
    try:
        import win32com.client  # type: ignore
    except ImportError:
        return False

    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path.resolve()))
        # wdFormatDocument = 0 (Word 97-2003 .doc)
        doc.SaveAs2(str(doc_target_path.resolve()), FileFormat=0)
        doc.Close(False)
        doc = None
        return doc_target_path.exists() and doc_target_path.stat().st_size > 0
    except Exception as exc:
        logger.warning("Word COM conversion failed for %s: %s", docx_path, exc)
        return False
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass


def _run_libreoffice_convert(lo_bin: str, src_docx: Path, out_dir: Path) -> Optional[Path]:
    """Run LibreOffice headless conversion to .doc in out_dir."""
    cmd = [
        lo_bin,
        "--headless",
        "--convert-to",
        "doc:MS Word 97",
        "--outdir",
        str(out_dir),
        str(src_docx),
    ]
    try:
        res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)
    except Exception as exc:
        logger.warning("LibreOffice subprocess error: %s", exc)
        return None

    expected = out_dir / (src_docx.stem + ".doc")
    if res.returncode == 0 and expected.exists() and expected.stat().st_size > 0:
        return expected

    logger.warning(
        "LibreOffice returned code=%s for %s: stderr=%s",
        res.returncode,
        src_docx,
        res.stderr.decode("utf-8", errors="replace").strip(),
    )
    return None


def convert_to_doc(docx_path: Path, doc_target_path: Path) -> Tuple[Path, str, Optional[str]]:
    """Convert docx_path to legacy .doc at doc_target_path.

    Returns (actual_saved_path, converter_used, warning_or_none).
    Never raises on missing converter; falls back to saving .docx with warning.
    """
    doc_target_path.parent.mkdir(parents=True, exist_ok=True)

    # 1. Try Windows Word COM
    if _convert_via_word_com(docx_path, doc_target_path):
        logger.info("Converted %s -> %s using Word COM", docx_path.name, doc_target_path)
        return doc_target_path, "Microsoft Word COM", None

    # 2. Try LibreOffice. Always convert using a plain ASCII file name inside a
    #    private work dir (non-ASCII names and sandboxed LibreOffice builds such as
    #    snap can fail to load the source); try the system temp dir, then HOME.
    lo_bin = _find_libreoffice()
    if lo_bin:
        # snap LibreOffice cannot read hidden dirs or /tmp, so try a visible HOME dir first
        bases = [Path.home() / "tahriyat_lo_tmp", Path(tempfile.gettempdir())]
        for base in bases:
            work = base / ("tahriyat_" + uuid.uuid4().hex[:10])
            try:
                work.mkdir(parents=True, exist_ok=True)
                tmp_src = work / "in.docx"
                shutil.copy2(str(docx_path), str(tmp_src))
                out = _run_libreoffice_convert(lo_bin, tmp_src, work)
                if out is not None:
                    shutil.move(str(out), str(doc_target_path))
                    logger.info("Converted %s -> %s using LibreOffice", docx_path.name, doc_target_path)
                    return doc_target_path, "LibreOffice", None
            except Exception as exc:
                logger.warning("LibreOffice attempt in %s failed: %s", base, exc)
            finally:
                shutil.rmtree(str(work), ignore_errors=True)

    # 3. Fallback: save .docx with the same base name + warning
    fallback_path = doc_target_path.with_suffix(".docx")
    shutil.copy2(str(docx_path), str(fallback_path))
    warn = (
        "تعذر التحويل إلى صيغة .doc لعدم توفر Microsoft Word أو LibreOffice؛ "
        "تم حفظ ملفات البحث بصيغة .docx. يرجى تثبيت LibreOffice أو Word للحصول على ملفات .doc."
    )
    logger.warning("No .doc converter available; saved fallback .docx at %s", fallback_path)
    return fallback_path, "none (fallback .docx)", warn
