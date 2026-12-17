# -*- coding: utf-8 -*-
"""Offline HTTP server and HTML UI handlers for سيستم التحريات."""

import calendar
import html
import os
import re
import uuid
from datetime import date
from email import policy
from email.parser import BytesParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import parse_qs, quote, unquote, urlencode, urlparse

import docx

from sysapp.batch_export import create_zip_bytes, export_batch_import, list_batches
from sysapp.config import AppConfig
from sysapp.docx_passwords import monthly_output_path, write_monthly_docx
from sysapp.logging_setup import get_logger
from sysapp.password_gen import build_word_pool, compute_pool_health, generate_month_passwords
from sysapp.password_history import (
    add_extra_words,
    append_month_to_history,
    delete_extra_word,
    load_extra_words,
    load_or_scan_history,
    rescan_history,
)
from sysapp.scheduler import next_year_month
from sysapp.text_utils import month_arabic_name, normalize_arabic_word
from sysapp.word_explorer import (
    export_words_csv,
    filter_word_records,
    get_cached_word_explorer_index,
    paginate_records,
    sort_word_records,
)

logger = get_logger("server")

# In-memory cache of generated previews keyed by token so Save writes the exact previewed table
_PREVIEW_CACHE: Dict[str, Dict] = {}


def _h(text: object) -> str:
    return html.escape(str(text), quote=True)


def _safe_resolve_under(root: Path, rel_path: str) -> Optional[Path]:
    """Resolve rel_path under root, rejecting any path traversal."""
    if not rel_path:
        return None
    clean = unquote(rel_path).replace("\\", "/").lstrip("/")
    if ".." in Path(clean).parts:
        return None
    try:
        candidate = (root / clean).resolve()
        root_resolved = root.resolve()
        if candidate == root_resolved or root_resolved in candidate.parents:
            return candidate
    except Exception:
        return None
    return None


def _parse_multipart(content_type: str, body: bytes) -> Tuple[Dict[str, str], Dict[str, Tuple[str, bytes]]]:
    """Parse multipart/form-data without deprecated cgi module (works on Python 3.8 and 3.14)."""
    fields: Dict[str, str] = {}
    files: Dict[str, Tuple[str, bytes]] = {}

    raw_msg = b"Content-Type: " + content_type.encode("utf-8", errors="replace") + b"\r\nMIME-Version: 1.0\r\n\r\n" + body
    msg = BytesParser(policy=policy.default).parsebytes(raw_msg)
    if not msg.is_multipart():
        return fields, files

    for part in msg.iter_parts():
        name = part.get_param("name", header="content-disposition")
        if not name:
            continue
        filename = part.get_filename()
        payload = part.get_payload(decode=True) or b""
        if filename is not None:
            files[name] = (filename, payload)
        else:
            charset = part.get_content_charset() or "utf-8"
            fields[name] = payload.decode(charset, errors="replace")
    return fields, files


def _render_page(
    config: AppConfig,
    title: str,
    content_html: str,
    active_nav: str = "",
    flash_html: str = "",
) -> bytes:
    base_path = config.base_dir / "web" / "base.html"
    tpl = base_path.read_text(encoding="utf-8")
    nav_keys = {
        "NAV_HOME": "active" if active_nav == "home" else "",
        "NAV_PASSWORDS": "active" if active_nav == "passwords" else "",
        "NAV_PASSWORDS_WORDS": "active" if active_nav == "passwords_words" else "",
        "NAV_PASSWORDS_ALL": "active" if active_nav == "passwords_all" else "",
        "NAV_PASSWORDS_GEN": "active" if active_nav == "passwords_gen" else "",
        "NAV_BATCHES": "active" if active_nav == "batches" else "",
        "NAV_BATCHES_IMPORT": "active" if active_nav == "batches_import" else "",
    }
    out = tpl.replace("{{TITLE}}", _h(title))
    out = out.replace("{{FLASH}}", flash_html)
    out = out.replace("{{CONTENT}}", content_html)
    for k, v in nav_keys.items():
        out = out.replace("{{" + k + "}}", v)
    return out.encode("utf-8")



def _fmt_years(years, fallback: str = "-") -> str:
    """Compact year list: 2021-2026 when contiguous, else comma separated."""
    ys = sorted(set(int(y) for y in years)) if years else []
    if not ys:
        return fallback or "-"
    if len(ys) >= 3 and ys[-1] - ys[0] == len(ys) - 1:
        return "%d\u2013%d" % (ys[0], ys[-1])
    return "\u060c ".join(str(y) for y in ys)


def _level_badge(level: str) -> str:
    if level == "danger":
        return '<span class="badge badge-danger">خطر</span>'
    if level == "warning":
        return '<span class="badge badge-warn">تحذير</span>'
    return '<span class="badge badge-ok">آمن</span>'


def _render_health_banner(health: Dict) -> str:
    lvl = health["overall_level"]
    worst_names = "، ".join(month_arabic_name(m) for m in health["worst_months"])
    if lvl == "danger":
        title = "تنبيه خطر: القاموس غير كافٍ قريباً لقواعد عدم التكرار!"
    elif lvl == "warning":
        title = "تحذير: احتياطي القاموس أقل من 3 سنوات لبعض الشهور."
    else:
        title = "حالة القاموس ممتازة وآمنة لجميع الشهور."

    low_days_note = ""
    if health["total_low_days"] > 0:
        low_days_note = " | أيام تحت الحد الأدنى (9 كلمات): <strong>%d يوم</strong>" % health["total_low_days"]

    add_note = ""
    if health["overall_add_needed"] > 0:
        add_note = " | مطلوب إضافة <strong>%d كلمة</strong> للوصول لأمان 3 سنوات." % health["overall_add_needed"]

    return """
    <div class="banner banner-%s">
      <div>
        <strong>%s</strong><br>
        <span>أقل سنوات متبقية بدون تكرار: <strong>%d سنة</strong> | الشهور الأقل: <strong>%s</strong>%s%s</span>
      </div>
      <div>
        <a class="btn" href="/passwords/words">+ إضافة كلمات للقاموس</a>
      </div>
    </div>
    """ % (_h(lvl), _h(title), health["min_years_left"], _h(worst_names), add_note, low_days_note)


def _render_health_table(health: Dict) -> str:
    rows = []
    for m_info in health["months"]:
        m = m_info["month"]
        low_txt = "-"
        if m_info["low_days"]:
            low_txt = ", ".join("%d (%d)" % (ld["day"], ld["free"]) for ld in m_info["low_days"][:6])
            if len(m_info["low_days"]) > 6:
                low_txt += " ..."
        rows.append(
            "<tr><td>%s (%d)</td><td>%d</td><td>%d</td><td>%d</td><td>%d</td><td>%s</td><td>%d</td><td>%s</td></tr>"
            % (
                _h(month_arabic_name(m)),
                m,
                m_info["needed"],
                m_info["used_in_history"],
                m_info["free_strict"],
                m_info["years_left"],
                _level_badge(m_info["level"]),
                m_info["add_needed"],
                _h(low_txt),
            )
        )
    strip = "".join(
        '<div class="month-cell lvl-%s" title="%s: متاح %d من %d"><div class="m-name">%s</div>'
        '<div class="m-years">%d</div><div class="m-unit">سنة</div></div>'
        % (
            _h(mi["level"]),
            _h(month_arabic_name(mi["month"])),
            mi["free_strict"],
            mi["needed"],
            _h(month_arabic_name(mi["month"])),
            mi["years_left"],
        )
        for mi in health["months"]
    )
    return """
    <div class="card">
      <h2>صحة قاموس كلمات السر</h2>
      <div class="month-strip">""" + strip + """</div>
      <div class="strip-caption">الرقم = عدد السنين القادمة التي يمكن توليد الشهر فيها بدون تكرار.</div>
      <h3>التفاصيل — بدون تكرار في نفس الشهر واليوم</h3>
      <div style="overflow-x:auto;">
        <table>
          <thead>
            <tr>
              <th>الشهر</th>
              <th>المطلوب (9 مواقع)</th>
              <th>المستخدم تاريخياً</th>
              <th>المتاح بدون تكرار</th>
              <th>سنوات متبقية</th>
              <th>المستوى</th>
              <th>مطلوب إضافته (لأمان 3 سنوات)</th>
              <th>أيام أقل من 9 متاح</th>
            </tr>
          </thead>
          <tbody>%s</tbody>
        </table>
      </div>
    </div>
    """ % "".join(rows)


def _flash(kind: str, msg: str) -> str:
    return '<div class="flash flash-%s">%s</div>' % (_h(kind), _h(msg))


def _list_monthly_files(config: AppConfig) -> List[Dict]:
    """List all monthly password .docx files grouped/sorted by year desc."""
    root = config.passwords_root
    items: List[Dict] = []
    if not root.exists():
        return items
    for dirpath, dirnames, filenames in os.walk(str(root)):
        dirnames[:] = sorted(
            d for d in dirnames if d != "New Folder" and not d.startswith("_") and not d.startswith(".")
        )
        for fn in sorted(filenames):
            if not fn.lower().endswith(".docx") or fn.startswith("~$") or fn == "يومية كلمة سر.docx":
                continue
            fpath = Path(dirpath) / fn
            rel = str(fpath.relative_to(root)).replace("\\", "/")
            year_guess = fpath.parent.name if fpath.parent.name.isdigit() else ""
            m_num = re.match(r"^(\d{1,2})", fn)
            month_guess = int(m_num.group(1)) if m_num else 0
            items.append(
                {
                    "year": year_guess,
                    "month": month_guess,
                    "filename": fn,
                    "rel_path": rel,
                    "size_kb": max(1, int(fpath.stat().st_size / 1024)),
                }
            )
    items.sort(key=lambda x: (x["year"], x["month"], x["filename"]), reverse=True)
    return items


class TahriyatHandler(BaseHTTPRequestHandler):
    """HTTP request handler for سيستم التحريات."""

    server_version = "TahriyatHTTP/1.0"

    @property
    def cfg(self) -> AppConfig:
        return self.server.app_config  # type: ignore

    def log_message(self, format: str, *args) -> None:
        logger.info("%s - %s", self.address_string(), format % args)

    def _send_html(self, status: int, body: bytes) -> None:
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(
        self,
        status: int,
        content_type: str,
        data: bytes,
        download_name: Optional[str] = None,
        ascii_fallback: Optional[str] = None,
    ) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        if download_name:
            encoded = quote(download_name)
            if ascii_fallback:
                self.send_header(
                    "Content-Disposition",
                    'attachment; filename="%s"; filename*=UTF-8\'\'%s' % (ascii_fallback, encoded),
                )
            else:
                self.send_header("Content-Disposition", "attachment; filename*=UTF-8''%s" % encoded)
        self.end_headers()
        self.wfile.write(data)

    def _redirect(self, location: str) -> None:
        self.send_response(303)
        self.send_header("Location", location)
        self.end_headers()

    def _read_body(self) -> bytes:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length <= 0:
            return b""
        return self.rfile.read(length)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        try:
            if path == "/static/style.css":
                css_path = self.cfg.base_dir / "web" / "style.css"
                self._send_bytes(200, "text/css; charset=utf-8", css_path.read_bytes())
                return
            if path == "/":
                self._handle_dashboard(qs)
                return
            if path == "/passwords":
                self._handle_passwords_list(qs)
                return
            if path == "/passwords/words":
                self._handle_passwords_words_get(qs)
                return
            if path == "/passwords/words/all":
                self._handle_passwords_words_all(qs)
                return
            if path == "/passwords/words/detail":
                self._handle_passwords_words_detail(qs)
                return
            if path == "/passwords/words/export.csv":
                self._handle_passwords_words_export(qs)
                return
            if path == "/passwords/generate":
                self._handle_passwords_generate_get(qs)
                return
            if path == "/passwords/view":
                self._handle_passwords_view(qs)
                return
            if path == "/passwords/download":
                self._handle_passwords_download(qs)
                return
            if path == "/batches":
                self._handle_batches_list(qs)
                return
            if path == "/batches/import":
                self._handle_batches_import_get(qs)
                return
            if path == "/batches/download-zip":
                self._handle_batches_download_zip(qs)
                return
            self._send_html(
                404,
                _render_page(self.cfg, "غير موجود", '<div class="card"><h2>الصفحة غير موجودة (404)</h2></div>'),
            )
        except Exception as exc:
            logger.exception("GET %s failed: %s", path, exc)
            self._send_html(
                500,
                _render_page(
                    self.cfg,
                    "خطأ",
                    '<div class="card"><h2>حدث خطأ غير متوقع</h2><p>%s</p></div>' % _h(exc),
                ),
            )

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        try:
            if path == "/passwords/rescan":
                entries = rescan_history(self.cfg)
                self._redirect("/passwords?msg=" + quote("تم إعادة فحص السجلات بنجاح (%d سجل)" % len(entries)))
                return
            if path == "/passwords/words":
                self._handle_passwords_words_post()
                return
            if path == "/passwords/generate":
                self._handle_passwords_generate_post()
                return
            if path == "/batches/import":
                self._handle_batches_import_post()
                return
            if path == "/api/open-folder":
                self._handle_open_folder()
                return
            self._send_html(404, _render_page(self.cfg, "غير موجود", '<div class="card"><h2>404</h2></div>'))
        except Exception as exc:
            logger.exception("POST %s failed: %s", path, exc)
            self._send_html(
                500,
                _render_page(
                    self.cfg,
                    "خطأ",
                    '<div class="card"><h2>حدث خطأ أثناء التنفيذ</h2><p>%s</p></div>' % _h(exc),
                ),
            )

    def _handle_dashboard(self, qs: Dict) -> None:
        today = date.today()
        ny, nm = next_year_month(today.year, today.month)
        cur_exists = monthly_output_path(self.cfg, today.year, today.month).exists()
        next_exists = monthly_output_path(self.cfg, ny, nm).exists()

        entries = load_or_scan_history(self.cfg)
        extra_words = load_extra_words(self.cfg)
        health = compute_pool_health(entries, num_sites=len(self.cfg.sites), extra_words=extra_words)
        batches = list_batches(self.cfg)

        cur_badge = '<span class="badge badge-ok">موجود</span>' if cur_exists else '<span class="badge badge-missing">غير مولد</span>'
        next_badge = '<span class="badge badge-ok">موجود</span>' if next_exists else '<span class="badge badge-warn">غير مولد</span>'

        cur_action = (
            '<a class="btn btn-sm btn-secondary" href="/passwords/view?year=%d&month=%d">عرض</a>' % (today.year, today.month)
            if cur_exists
            else '<a class="btn btn-sm" href="/passwords/generate?year=%d&month=%d">توليد الآن</a>' % (today.year, today.month)
        )
        next_action = (
            '<a class="btn btn-sm btn-secondary" href="/passwords/view?year=%d&month=%d">عرض</a>' % (ny, nm)
            if next_exists
            else '<a class="btn btn-sm" href="/passwords/generate?year=%d&month=%d">توليد للشهر القادم</a>' % (ny, nm)
        )

        body = """
        <h1 class="page-title">لوحة التحكم الرئيسية</h1>
        %s
        <div class="grid-2">
          <div class="card">
            <h2>حالة كلمات السر الشهرية</h2>
            <table>
              <tr><th>الشهر</th><th>الحالة</th><th>إجراء</th></tr>
              <tr><td>الشهر الحالي: %s %d</td><td>%s</td><td>%s</td></tr>
              <tr><td>الشهر القادم: %s %d</td><td>%s</td><td>%s</td></tr>
            </table>
            <p style="margin-top:12px;">
              <a class="btn" href="/passwords/generate">توليد شهر مخصص</a>
              <a class="btn btn-secondary" href="/passwords">سجل كلمات السر</a>
              <a class="btn btn-secondary" href="/passwords/words">قاموس الكلمات</a>
            </p>
          </div>
          <div class="card">
            <h2>ملخص الدفعات والنظام</h2>
            <div class="stats-row">
              <div class="stat-box"><div class="num">%d</div><div class="lbl">إجمالي القاموس (تاريخي %d + مضاف %d)</div></div>
              <div class="stat-box"><div class="num">%d</div><div class="lbl">إجمالي السجلات التاريخية</div></div>
              <div class="stat-box"><div class="num">%d</div><div class="lbl">عدد الدفعات المسجلة</div></div>
            </div>
            <p>
              <a class="btn" href="/batches/import">استيراد كشف قوة جديد</a>
              <a class="btn btn-secondary" href="/batches">تصفح الدفعات</a>
            </p>
          </div>
        </div>
        %s
        """ % (
            _render_health_banner(health),
            _h(month_arabic_name(today.month)),
            today.year,
            cur_badge,
            cur_action,
            _h(month_arabic_name(nm)),
            ny,
            next_badge,
            next_action,
            health["pool_size"],
            health["historical_count"],
            health["extra_count"],
            health["total_entries"],
            len(batches),
            _render_health_table(health),
        )
        self._send_html(200, _render_page(self.cfg, "الرئيسية", body, active_nav="home"))

    def _handle_passwords_list(self, qs: Dict) -> None:
        flash_html = _flash("success", qs["msg"][0]) if "msg" in qs and qs["msg"] else ""
        entries = load_or_scan_history(self.cfg)
        extra_words = load_extra_words(self.cfg)
        health = compute_pool_health(entries, num_sites=len(self.cfg.sites), extra_words=extra_words)
        files = _list_monthly_files(self.cfg)
        rows = []
        for it in files:
            rel_q = quote(it["rel_path"])
            rows.append(
                '<tr><td>%s</td><td>%s</td><td>%d KB</td>'
                '<td><a class="btn btn-sm btn-secondary" href="/passwords/view?rel=%s">عرض</a> '
                '<a class="btn btn-sm" href="/passwords/download?rel=%s">تحميل</a></td></tr>'
                % (_h(it["year"] or "-"), _h(Path(it["filename"]).stem), it["size_kb"], rel_q, rel_q)
            )
        body = """
        <h1 class="page-title">أرشيف كلمات السر الشهرية</h1>
        %s
        <div class="card">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
            <form method="post" action="/passwords/rescan" style="margin:0;">
              <button type="submit" class="btn btn-secondary">إعادة فحص السجلات من الملفات</button>
            </form>
            <div style="display:flex;gap:8px;flex-wrap:wrap;">
              <a class="btn btn-secondary" href="/passwords/words">+ قاموس الكلمات</a>
              <a class="btn" href="/passwords/generate">+ توليد شهر جديد</a>
            </div>
          </div>
          <table>
            <thead><tr><th>السنة</th><th>اسم الملف</th><th>الحجم</th><th>إجراءات</th></tr></thead>
            <tbody>%s</tbody>
          </table>
        </div>
        %s
        """ % (
            _render_health_banner(health),
            "".join(rows) if rows else '<tr><td colspan="4">لا توجد ملفات مسجلة.</td></tr>',
            _render_health_table(health),
        )
        self._send_html(200, _render_page(self.cfg, "كلمات السر", body, active_nav="passwords", flash_html=flash_html))

    def _render_words_page(
        self,
        query: str = "",
        flash_html: str = "",
        add_result_html: str = "",
    ) -> bytes:
        entries = load_or_scan_history(self.cfg)
        extras = load_extra_words(self.cfg)
        hist_pool = build_word_pool(entries)
        full_pool = build_word_pool(entries, extra_words=extras)

        search_html = ""
        if query.strip():
            qn = normalize_arabic_word(query)
            exact_in_hist = qn in hist_pool
            extra_norms = set(
                (w.get("norm") or normalize_arabic_word(w.get("word", ""))) for w in extras
            )
            exact_in_extra = qn in extra_norms
            if exact_in_hist:
                search_html = _flash("warning", "الكلمة '%s' موجودة بالفعل في القاموس التاريخي (%s)." % (query.strip(), hist_pool[qn]))
            elif exact_in_extra:
                search_html = _flash("warning", "الكلمة '%s' موجودة بالفعل في الكلمات المضافة." % query.strip())
            else:
                matches = [disp for nw, disp in full_pool.items() if qn and qn in nw][:15]
                hint = (" كلمات مشابهة: " + "، ".join(matches)) if matches else ""
                search_html = _flash("success", "الكلمة '%s' غير موجودة في القاموس ويمكن إضافتها.%s" % (query.strip(), hint))

        extra_rows = []
        for idx, w in enumerate(extras, start=1):
            nw = w.get("norm") or normalize_arabic_word(w.get("word", ""))
            extra_rows.append(
                '<tr><td>%d</td><td>%s</td><td>%s</td>'
                '<td><form method="post" action="/passwords/words" style="margin:0;">'
                '<input type="hidden" name="action" value="delete">'
                '<input type="hidden" name="norm" value="%s">'
                '<button type="submit" class="btn btn-sm btn-danger">حذف</button>'
                '</form></td></tr>'
                % (idx, _h(w.get("word", "")), _h(w.get("added_at", "")), _h(nw))
            )

        body = """
        <h1 class="page-title">قاموس كلمات السر وإضافة كلمات جديدة</h1>
        <div class="toolbar">
          <a class="btn" href="/passwords/words/all">استعراض كل الكلمات (%d كلمة) — بحث وفرز وتصدير</a>
        </div>
        <div class="card">
          <div class="stats-row">
            <div class="stat-box"><div class="num">%d</div><div class="lbl">إجمالي القاموس</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">كلمات تاريخية</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">كلمات مضافة يدوياً</div></div>
          </div>
          <form method="get" action="/passwords/words">
            <div class="form-row">
              <div class="form-group" style="flex:1;min-width:220px;">
                <label>بحث في القاموس (تأكد هل الكلمة موجودة مسبقاً)</label>
                <input type="text" name="q" value="%s" placeholder="اكتب كلمة للبحث...">
              </div>
              <div class="form-group">
                <button type="submit" class="btn btn-secondary">بحث</button>
              </div>
            </div>
          </form>
          %s
        </div>

        <div class="card">
          <h2>إضافة كلمات جديدة للقاموس</h2>
          <p>اكتب كلمة في كل سطر، أو افصل بين الكلمات بمسافات أو فواصل (، أو ,). يتم تجاهل الكلمات المكررة أو الأرقام أو الأطول من 30 حرفاً تلقائياً.</p>
          %s
          <form method="post" action="/passwords/words">
            <input type="hidden" name="action" value="add">
            <div class="form-group" style="margin-bottom:12px;">
              <textarea name="words_text" rows="5" placeholder="مثال:&#10;نسر&#10;صقر&#10;فجر"></textarea>
            </div>
            <button type="submit" class="btn">إضافة الكلمات للقاموس</button>
          </form>
        </div>

        <div class="card">
          <h2>الكلمات المضافة يدوياً (%d)</h2>
          <p>يمكن حذف الكلمات المضافة يدوياً فقط؛ الكلمات المستخرجة من السجلات التاريخية لا يمكن حذفها من هنا.</p>
          <table>
            <thead><tr><th>#</th><th>الكلمة</th><th>تاريخ الإضافة</th><th>حذف</th></tr></thead>
            <tbody>%s</tbody>
          </table>
        </div>
        """ % (
            len(full_pool),
            len(full_pool),
            len(hist_pool),
            len(extras),
            _h(query),
            search_html,
            add_result_html,
            len(extras),
            "".join(extra_rows) if extra_rows else '<tr><td colspan="4">لا توجد كلمات مضافة يدوياً بعد.</td></tr>',
        )
        return _render_page(self.cfg, "قاموس الكلمات", body, active_nav="passwords_words", flash_html=flash_html)

    def _handle_passwords_words_get(self, qs: Dict) -> None:
        query = qs.get("q", [""])[0]
        flash_html = _flash("success", qs["msg"][0]) if "msg" in qs and qs["msg"] else ""
        self._send_html(200, self._render_words_page(query=query, flash_html=flash_html))

    def _handle_passwords_words_post(self) -> None:
        raw = self._read_body().decode("utf-8", errors="replace")
        form = parse_qs(raw)
        action = form.get("action", ["add"])[0]

        if action == "delete":
            norm = form.get("norm", [""])[0]
            ok = delete_extra_word(self.cfg, norm)
            msg = "تم حذف الكلمة من القائمة المضافة." if ok else "الكلمة غير موجودة."
            self._redirect("/passwords/words?msg=" + quote(msg))
            return

        words_text = form.get("words_text", [""])[0]
        entries = load_or_scan_history(self.cfg)
        res = add_extra_words(self.cfg, words_text, entries=entries)
        parts = []
        if res["added"]:
            parts.append(_flash("success", "تمت إضافة %d كلمة جديدة بنجاح: %s" % (len(res["added"]), "، ".join(res["added"][:30]))))
        else:
            parts.append(_flash("warning", "لم تتم إضافة أي كلمة جديدة."))
        if res["skipped_duplicates"]:
            parts.append(_flash("warning", "تم تخطي %d كلمة مكررة: %s" % (len(res["skipped_duplicates"]), "، ".join(res["skipped_duplicates"][:30]))))
        if res["rejected"]:
            parts.append(_flash("error", "تم رفض %d مدخل غير صالح: %s" % (len(res["rejected"]), "، ".join(res["rejected"][:20]))))
        self._send_html(200, self._render_words_page(add_result_html="".join(parts)))

    def _extract_explorer_params(self, qs: Dict) -> Dict[str, str]:
        keys = ("q", "source", "month", "unused_month", "year", "used", "avail", "min", "max", "sort", "dir", "per", "page")
        out: Dict[str, str] = {}
        for k in keys:
            if k in qs and qs[k]:
                out[k] = qs[k][0]
        return out

    def _get_explorer_records(self, params: Dict[str, str]) -> Tuple[List[Dict], List[Dict], str, str, int, int]:
        today = date.today()
        ny, nm = next_year_month(today.year, today.month)
        entries = load_or_scan_history(self.cfg)
        extras = load_extra_words(self.cfg)
        all_records = get_cached_word_explorer_index(self.cfg, entries, extras, ny, nm)
        filtered = filter_word_records(all_records, params)
        sorted_recs, sort_key, sort_dir = sort_word_records(
            filtered, params.get("sort", "word"), params.get("dir", "asc")
        )
        return all_records, sorted_recs, sort_key, sort_dir, ny, nm

    def _handle_passwords_words_all(self, qs: Dict) -> None:
        params = self._extract_explorer_params(qs)
        all_records, sorted_recs, sort_key, sort_dir, ny, nm = self._get_explorer_records(params)
        paged = paginate_records(sorted_recs, params.get("page", "1"), params.get("per", "100"))

        # Available years in history for year filter dropdown
        years_avail = sorted(set(y for r in all_records for y in r["years"]), reverse=True)

        base_params = {
            k: v for k, v in params.items()
            if k not in ("sort", "dir", "page") and v != ""
        }
        base_params["per"] = paged["per"]

        def _url_with(**overrides: object) -> str:
            p = dict(base_params)
            p["sort"] = sort_key
            p["dir"] = sort_dir
            p["page"] = str(paged["page"])
            for ok, ov in overrides.items():
                if ov is None or ov == "":
                    p.pop(ok, None)
                else:
                    p[ok] = str(ov)
            return "/passwords/words/all?" + urlencode(p)

        def _sort_th(col_key: str, label: str) -> str:
            next_dir = "desc" if (sort_key == col_key and sort_dir == "asc") else "asc"
            arrow = ""
            if sort_key == col_key:
                arrow = " ▲" if sort_dir == "asc" else " ▼"
            href = _url_with(sort=col_key, dir=next_dir, page="1")
            return '<th><a class="sort-link" href="%s">%s%s</a></th>' % (_h(href), _h(label), arrow)

        month_sort_opts = "".join(
            '<option value="m%d"%s>شهر %d (%s)</option>'
            % (m, " selected" if sort_key == ("m%d" % m) else "", m, _h(month_arabic_name(m)))
            for m in range(1, 13)
        )
        month_opts_used = "".join(
            '<option value="%d"%s>%d - %s</option>'
            % (m, " selected" if params.get("month", "") == str(m) else "", m, _h(month_arabic_name(m)))
            for m in range(1, 13)
        )
        month_opts_unused = "".join(
            '<option value="%d"%s>%d - %s</option>'
            % (m, " selected" if params.get("unused_month", "") == str(m) else "", m, _h(month_arabic_name(m)))
            for m in range(1, 13)
        )
        year_opts = "".join(
            '<option value="%d"%s>%d</option>'
            % (y, " selected" if params.get("year", "") == str(y) else "", y)
            for y in years_avail
        )
        per_opts = "".join(
            '<option value="%s"%s>%s</option>'
            % (pv, " selected" if paged["per"] == pv else "", "الكل" if pv == "all" else pv)
            for pv in ("50", "100", "250", "all")
        )

        current_full_url = _url_with()
        rows_html = []
        for r in paged["items"]:
            chips = []
            for mi in range(12):
                cnt = r["month_counts"][mi]
                cls = "m-chip used" if cnt > 0 else "m-chip"
                tip = "%s: %d" % (month_arabic_name(mi + 1), cnt)
                chips.append('<span class="%s" title="%s">%s</span>' % (cls, _h(tip), str(cnt) if cnt > 0 else "-"))
            strip_html = '<div class="mini-months">%s</div>' % "".join(chips)

            src_badge = (
                '<span class="badge badge-ok">تاريخية</span>'
                if r["source"] == "historical"
                else '<span class="badge badge-warn">مضافة</span>'
            )
            status_badge = (
                '<span class="badge badge-ok">مستخدمة</span>'
                if r["is_used"]
                else '<span class="badge badge-warn">لم تستخدم</span>'
            )
            avail_badge = (
                '<span class="badge badge-ok">متاحة</span>'
                if r["avail_next_month"]
                else '<span class="badge badge-missing">غير متاحة</span>'
            )
            detail_href = "/passwords/words/detail?" + urlencode({"w": r["norm"], "back": current_full_url})

            rows_html.append(
                '<tr>'
                '<td><a href="%s"><strong><bdi>%s</bdi></strong></a></td>'
                '<td>%s</td>'
                '<td>%d</td>'
                '<td>%d</td>'
                '<td>%s</td>'
                '<td>%s</td>'
                '<td>%s</td>'
                '<td>%s</td>'
                '<td>%d</td>'
                '<td>%s</td>'
                '<td>%s</td>'
                '</tr>'
                % (
                    _h(detail_href),
                    _h(r["word"]),
                    src_badge,
                    r["usage_count"],
                    r["distinct_months"],
                    strip_html,
                    _h(_fmt_years(r["years"], r["years_str"])),
                    _h(r["first_date_str"]),
                    _h(r["last_date_str"]),
                    r["distinct_sites"],
                    status_badge,
                    avail_badge,
                )
            )

        # Pagination links
        pag_links = []
        if paged["total_pages"] > 1:
            if paged["page"] > 1:
                pag_links.append('<a class="page-link" href="%s">السابق</a>' % _h(_url_with(page=paged["page"] - 1)))
            start_p = max(1, paged["page"] - 3)
            end_p = min(paged["total_pages"], paged["page"] + 3)
            for p_num in range(start_p, end_p + 1):
                cls = "page-link active" if p_num == paged["page"] else "page-link"
                pag_links.append('<a class="%s" href="%s">%d</a>' % (cls, _h(_url_with(page=p_num)), p_num))
            if paged["page"] < paged["total_pages"]:
                pag_links.append('<a class="page-link" href="%s">التالي</a>' % _h(_url_with(page=paged["page"] + 1)))

        export_params = dict(base_params)
        export_params["sort"] = sort_key
        export_params["dir"] = sort_dir
        export_url = "/passwords/words/export.csv?" + urlencode(export_params)

        count_summary = "يعرض %d من %d كلمة" % (len(paged["items"]), paged["total"])
        if paged["total"] != len(all_records):
            count_summary += " (من أصل %d في القاموس)" % len(all_records)

        body = """
        <h1 class="page-title">مستكشف كلمات السر (%d كلمة)</h1>
        <div class="card">
          <form method="get" action="/passwords/words/all">
            <input type="hidden" name="dir" value="%s">
            <div class="filter-grid">
              <div class="form-group">
                <label>بحث (كلمة/جزء)</label>
                <input type="text" name="q" value="%s" placeholder="بحث...">
              </div>
              <div class="form-group">
                <label>المصدر</label>
                <select name="source">
                  <option value="all"%s>الكل</option>
                  <option value="historical"%s>تاريخية</option>
                  <option value="extra"%s>مضافة</option>
                </select>
              </div>
              <div class="form-group">
                <label>ذُكرت في شهر</label>
                <select name="month"><option value="">الكل</option>%s</select>
              </div>
              <div class="form-group">
                <label>لم تُذكر في شهر</label>
                <select name="unused_month"><option value="">الكل</option>%s</select>
              </div>
              <div class="form-group">
                <label>السنة</label>
                <select name="year"><option value="">الكل</option>%s</select>
              </div>
              <div class="form-group">
                <label>الاستخدام</label>
                <select name="used">
                  <option value="all"%s>الكل</option>
                  <option value="used"%s>مستخدمة</option>
                  <option value="never"%s>لم تستخدم</option>
                </select>
              </div>
              <div class="form-group">
                <label>الشهر القادم (%s %d)</label>
                <select name="avail">
                  <option value="all"%s>الكل</option>
                  <option value="yes"%s>متاحة فقط</option>
                  <option value="no"%s>غير متاحة</option>
                </select>
              </div>
              <div class="form-group">
                <label>أدنى تكرار</label>
                <input type="number" name="min" value="%s" min="0" placeholder="0">
              </div>
              <div class="form-group">
                <label>أقصى تكرار</label>
                <input type="number" name="max" value="%s" min="0" placeholder="">
              </div>
              <div class="form-group">
                <label>فرز إضافي بالشهر</label>
                <select name="sort">
                  <option value="%s">حسب العمود (%s)</option>
                  %s
                </select>
              </div>
              <div class="form-group">
                <label>عدد النتائج</label>
                <select name="per">%s</select>
              </div>
            </div>
            <div class="form-actions">
              <button type="submit" class="btn">تطبيق التصفية</button>
              <a class="btn btn-secondary" href="/passwords/words/all">مسح الفلاتر</a>
              <a class="btn btn-secondary" href="%s">تصدير CSV (Excel)</a>
              <a class="btn btn-secondary" href="/passwords/words">+ إضافة كلمات</a>
            </div>
          </form>
        </div>

        <div class="card">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;margin-bottom:10px;">
            <strong>%s</strong>
            <span class="muted">اضغط على أي عمود للفرز، أو على الكلمة لعرض سجل استخدامها الكامل</span>
          </div>
          <div class="table-scroll sticky-head">
            <table>
              <thead>
                <tr>
                  %s %s %s %s
                  <th>الشهور (1..12)</th>
                  %s %s %s %s %s %s
                </tr>
              </thead>
              <tbody>%s</tbody>
            </table>
          </div>
          <div class="pagination">%s</div>
        </div>
        """ % (
            len(all_records),
            _h(sort_dir),
            _h(params.get("q", "")),
            " selected" if params.get("source", "all") == "all" else "",
            " selected" if params.get("source") == "historical" else "",
            " selected" if params.get("source") == "extra" else "",
            month_opts_used,
            month_opts_unused,
            year_opts,
            " selected" if params.get("used", "all") == "all" else "",
            " selected" if params.get("used") == "used" else "",
            " selected" if params.get("used") == "never" else "",
            _h(month_arabic_name(nm)),
            ny,
            " selected" if params.get("avail", "all") == "all" else "",
            " selected" if params.get("avail") == "yes" else "",
            " selected" if params.get("avail") == "no" else "",
            _h(params.get("min", "")),
            _h(params.get("max", "")),
            _h(sort_key),
            _h(sort_key),
            month_sort_opts,
            per_opts,
            _h(export_url),
            _h(count_summary),
            _sort_th("word", "الكلمة"),
            _sort_th("source", "المصدر"),
            _sort_th("usage", "مرات الاستخدام"),
            _sort_th("nmonths", "عدد الشهور"),
            _sort_th("years", "السنوات"),
            _sort_th("first", "أول استخدام"),
            _sort_th("last", "آخر استخدام"),
            _sort_th("sites", "المواقع"),
            _sort_th("status", "الحالة"),
            _sort_th("avail", "الشهر القادم"),
            "".join(rows_html) if rows_html else '<tr><td colspan="11">لا توجد كلمات مطابقة للتصفية الحالية.</td></tr>',
            "".join(pag_links),
        )
        self._send_html(200, _render_page(self.cfg, "كل الكلمات", body, active_nav="passwords_all"))

    def _handle_passwords_words_export(self, qs: Dict) -> None:
        params = self._extract_explorer_params(qs)
        _all, sorted_recs, _sk, _sd, _ny, _nm = self._get_explorer_records(params)
        csv_bytes = export_words_csv(sorted_recs)
        self._send_bytes(
            200,
            "text/csv; charset=utf-8",
            csv_bytes,
            download_name="كلمات_السر.csv",
            ascii_fallback="words_export.csv",
        )

    def _handle_passwords_words_detail(self, qs: Dict) -> None:
        w_raw = qs.get("w", [""])[0]
        target_norm = normalize_arabic_word(w_raw)
        back_raw = qs.get("back", ["/passwords/words/all"])[0]
        if not back_raw.startswith("/passwords/words"):
            back_raw = "/passwords/words/all"

        today = date.today()
        ny, nm = next_year_month(today.year, today.month)
        entries = load_or_scan_history(self.cfg)
        extras = load_extra_words(self.cfg)
        all_records = get_cached_word_explorer_index(self.cfg, entries, extras, ny, nm)
        rec = next((r for r in all_records if r["norm"] == target_norm), None)

        if rec is None:
            self._send_html(
                404,
                _render_page(
                    self.cfg,
                    "كلمة غير موجودة",
                    '<div class="card"><h2>الكلمة غير موجودة في القاموس</h2>'
                    '<p><a class="btn" href="%s">العودة لكل الكلمات</a></p></div>' % _h(back_raw),
                    active_nav="passwords_all",
                ),
            )
            return

        usages = [
            e for e in entries
            if (e.get("norm") or normalize_arabic_word(e.get("word", ""))) == target_norm
        ]
        usages.sort(key=lambda e: (int(e["year"]), int(e["month"]), int(e["day"]), int(e["site"])))

        chips = []
        for mi in range(12):
            cnt = rec["month_counts"][mi]
            cls = "m-chip used" if cnt > 0 else "m-chip"
            chips.append(
                '<span class="%s" title="%s: %d">%s</span>'
                % (cls, _h(month_arabic_name(mi + 1)), cnt, str(cnt) if cnt > 0 else "-")
            )
        strip_html = '<div class="mini-months">%s</div>' % "".join(chips)

        usage_rows = []
        for idx, u in enumerate(usages, start=1):
            s_idx = int(u["site"])
            site_name = self.cfg.sites[s_idx] if 0 <= s_idx < len(self.cfg.sites) else ("موقع %d" % (s_idx + 1))
            usage_rows.append(
                "<tr><td>%d</td><td>%d/%d/%d</td><td>%s</td><td>%s</td><td><bdi>%s</bdi></td></tr>"
                % (
                    idx,
                    int(u["day"]),
                    int(u["month"]),
                    int(u["year"]),
                    _h(month_arabic_name(int(u["month"]))),
                    _h(site_name),
                    _h(u.get("word", "")),
                )
            )

        delete_btn = ""
        if rec["source"] == "extra":
            delete_btn = (
                '<form method="post" action="/passwords/words" style="margin:0;">'
                '<input type="hidden" name="action" value="delete">'
                '<input type="hidden" name="norm" value="%s">'
                '<button type="submit" class="btn btn-danger">حذف الكلمة من المضاف</button>'
                '</form>' % _h(rec["norm"])
            )

        body = """
        <h1 class="page-title">تفاصيل الكلمة: <bdi>%s</bdi></h1>
        <div class="toolbar">
          <a class="btn btn-secondary" href="%s">العودة لقائمة كل الكلمات</a>
          %s
        </div>
        <div class="card">
          <div class="stats-row">
            <div class="stat-box"><div class="num">%s</div><div class="lbl">المصدر</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">مرات الاستخدام</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">عدد الشهور</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">عدد المواقع</div></div>
            <div class="stat-box"><div class="num">%s</div><div class="lbl">الشهر القادم (%s %d)</div></div>
          </div>
          <p><strong>توزيع الشهور (1..12):</strong> %s</p>
          <p><strong>السنوات:</strong> %s | <strong>أول استخدام:</strong> %s | <strong>آخر استخدام:</strong> %s</p>
        </div>
        <div class="card">
          <h2>سجل الاستخدام التفصيلي (%d)</h2>
          <table>
            <thead><tr><th>#</th><th>التاريخ</th><th>الشهر</th><th>الموقع</th><th>الصيغة المسجلة</th></tr></thead>
            <tbody>%s</tbody>
          </table>
        </div>
        """ % (
            _h(rec["word"]),
            _h(back_raw),
            delete_btn,
            _h(rec["source_ar"]),
            rec["usage_count"],
            rec["distinct_months"],
            rec["distinct_sites"],
            _h(rec["avail_ar"]),
            _h(month_arabic_name(nm)),
            ny,
            strip_html,
            _h(_fmt_years(rec["years"], rec["years_str"])),
            _h(rec["first_date_str"]),
            _h(rec["last_date_str"]),
            len(usages),
            "".join(usage_rows) if usage_rows else '<tr><td colspan="5">لم تُستخدم هذه الكلمة في السجلات التاريخية بعد.</td></tr>',
        )
        self._send_html(200, _render_page(self.cfg, rec["word"], body, active_nav="passwords_all"))

    def _render_generate_form(
        self,
        year: int,
        month: int,
        preview: Optional[Dict] = None,
        token: Optional[str] = None,
        flash_html: str = "",
    ) -> bytes:
        month_opts = "".join(
            '<option value="%d"%s>%d - %s</option>'
            % (m, " selected" if m == month else "", m, _h(month_arabic_name(m)))
            for m in range(1, 13)
        )
        exists = monthly_output_path(self.cfg, year, month).exists()
        exists_note = (
            '<div class="flash flash-warning">تنبيه: يوجد ملف مسبق لهذا الشهر. عند الحفظ سيتم أرشفة الملف القديم في مجلد <span class="mono">_archive</span>.</div>'
            if exists
            else ""
        )

        entries_h = load_or_scan_history(self.cfg)
        extras_h = load_extra_words(self.cfg)
        health = compute_pool_health(entries_h, num_sites=len(self.cfg.sites), extra_words=extras_h)
        m_info = health["months"][month - 1]
        health_note = ""
        if m_info["level"] != "ok":
            bkind = "danger" if m_info["level"] == "danger" else "warning"
            lvl_ar = "خطر" if m_info["level"] == "danger" else "تحذير"
            low_txt = (
                " | أيام أقل من 9 كلمات متاحة: %d يوم" % len(m_info["low_days"])
                if m_info["low_days"]
                else ""
            )
            health_note = (
                '<div class="banner banner-%s"><div>'
                '<strong>%s لشهر %s:</strong> المتاح بدون تكرار <strong>%d</strong> كلمة مقابل المطلوب <strong>%d</strong> '
                '(متبقي <strong>%d</strong> سنة؛ يُنصح بإضافة <strong>%d</strong> كلمة).%s'
                '</div><div><a class="btn btn-sm" href="/passwords/words">+ إضافة كلمات</a></div></div>'
                % (
                    bkind,
                    lvl_ar,
                    _h(month_arabic_name(month)),
                    m_info["free_strict"],
                    m_info["needed"],
                    m_info["years_left"],
                    m_info["add_needed"],
                    low_txt,
                )
            )

        preview_html = ""
        if preview is not None and token is not None:
            warn_html = ""
            if preview["warnings"]:
                w_items = "".join("<li>%s</li>" % _h(w) for w in preview["warnings"][:50])
                extra = (
                    "<li>... و %d تحذيرات أخرى</li>" % (len(preview["warnings"]) - 50)
                    if len(preview["warnings"]) > 50
                    else ""
                )
                warn_html = (
                    '<div class="flash flash-warning"><strong>تحذيرات البدائل (%d):</strong><ul>%s%s</ul></div>'
                    % (len(preview["warnings"]), w_items, extra)
                )

            # Build preview table: rows = days 1..days_in_month, cols = 9 sites
            headers = "".join("<th>%s</th>" % _h(s) for s in self.cfg.sites)
            day_rows = []
            for d in range(1, preview["days_in_month"] + 1):
                cells = "".join("<td>%s</td>" % _h(preview["grid"][si][d]) for si in range(len(self.cfg.sites)))
                day_rows.append("<tr><td><strong>%d/%d/%d</strong></td>%s</tr>" % (d, month, year, cells))

            overwrite_checkbox = (
                '<label style="display:flex;align-items:center;gap:6px;margin-bottom:10px;font-weight:bold;" class="danger-text">'
                '<input type="checkbox" name="confirm_overwrite" value="1" required> '
                'أؤكد استبدال الملف الحالي مع أرشفته في _archive</label>'
                if exists
                else ""
            )

            preview_html = """
            <div class="card">
              <h2>معاينة كلمات السر: %s %d</h2>
              <div class="stats-row">
                <div class="stat-box"><div class="num">%d</div><div class="lbl">التزام صارم (Strict)</div></div>
                <div class="stat-box"><div class="num">%d</div><div class="lbl">بدائل (Fallback)</div></div>
                <div class="stat-box"><div class="num">%d</div><div class="lbl">حجم القاموس</div></div>
              </div>
              %s
              <form method="post" action="/passwords/generate" style="margin-bottom:14px;">
                <input type="hidden" name="action" value="save">
                <input type="hidden" name="year" value="%d">
                <input type="hidden" name="month" value="%d">
                <input type="hidden" name="token" value="%s">
                %s
                <button type="submit" class="btn">تأكيد وحفظ ملف الشهر (.docx)</button>
              </form>
              <div style="overflow-x:auto;">
                <table>
                  <thead><tr><th>التاريخ</th>%s</tr></thead>
                  <tbody>%s</tbody>
                </table>
              </div>
            </div>
            """ % (
                _h(month_arabic_name(month)),
                year,
                preview["strict_count"],
                preview["fallback_count"],
                preview["pool_size"],
                warn_html,
                year,
                month,
                _h(token),
                overwrite_checkbox,
                headers,
                "".join(day_rows),
            )

        body = """
        <h1 class="page-title">توليد كلمات السر الشهرية</h1>
        %s
        %s
        <div class="card">
          <form method="post" action="/passwords/generate">
            <input type="hidden" name="action" value="preview">
            <div class="form-row">
              <div class="form-group">
                <label>السنة</label>
                <input type="number" name="year" value="%d" min="2020" max="2100" required>
              </div>
              <div class="form-group">
                <label>الشهر</label>
                <select name="month">%s</select>
              </div>
              <div class="form-group">
                <button type="submit" class="btn">معاينة التوليد</button>
              </div>
            </div>
          </form>
        </div>
        %s
        """ % (health_note, exists_note, year, month_opts, preview_html)
        return _render_page(self.cfg, "توليد شهر", body, active_nav="passwords_gen", flash_html=flash_html)

    def _handle_passwords_generate_get(self, qs: Dict) -> None:
        today = date.today()
        ny, nm = next_year_month(today.year, today.month)
        year = int(qs.get("year", [str(ny)])[0])
        month = int(qs.get("month", [str(nm)])[0])
        self._send_html(200, self._render_generate_form(year, month))

    def _handle_passwords_generate_post(self) -> None:
        raw = self._read_body().decode("utf-8", errors="replace")
        form = parse_qs(raw)
        action = form.get("action", ["preview"])[0]
        year = int(form.get("year", [str(date.today().year)])[0])
        month = int(form.get("month", [str(date.today().month)])[0])

        if action == "preview":
            entries = load_or_scan_history(self.cfg)
            extra_words = load_extra_words(self.cfg)
            preview = generate_month_passwords(
                entries, year, month, num_sites=len(self.cfg.sites), extra_words=extra_words
            )
            token = uuid.uuid4().hex
            _PREVIEW_CACHE[token] = preview
            if len(_PREVIEW_CACHE) > 20:
                oldest_key = next(iter(_PREVIEW_CACHE))
                _PREVIEW_CACHE.pop(oldest_key, None)
            self._send_html(200, self._render_generate_form(year, month, preview=preview, token=token))
            return

        if action == "save":
            token = form.get("token", [""])[0]
            preview = _PREVIEW_CACHE.get(token)
            if preview is None or preview["year"] != year or preview["month"] != month:
                entries = load_or_scan_history(self.cfg)
                extra_words = load_extra_words(self.cfg)
                preview = generate_month_passwords(
                    entries, year, month, num_sites=len(self.cfg.sites), extra_words=extra_words
                )

            target = monthly_output_path(self.cfg, year, month)
            confirm_overwrite = form.get("confirm_overwrite", ["0"])[0] == "1"
            if target.exists() and not confirm_overwrite:
                self._send_html(
                    400,
                    self._render_generate_form(
                        year,
                        month,
                        preview=preview,
                        token=token,
                        flash_html=_flash("error", "الملف موجود بالفعل؛ يجب تأكيد الاستبدال والأرشفة أولاً."),
                    ),
                )
                return

            write_monthly_docx(self.cfg, preview, overwrite=confirm_overwrite)
            append_month_to_history(self.cfg, year, month, preview["entries"])
            _PREVIEW_CACHE.pop(token, None)
            self._redirect("/passwords/view?year=%d&month=%d&saved=1" % (year, month))
            return

    def _handle_passwords_view(self, qs: Dict) -> None:
        fpath: Optional[Path] = None
        rel_str = ""
        if "rel" in qs and qs["rel"]:
            fpath = _safe_resolve_under(self.cfg.passwords_root, qs["rel"][0])
            rel_str = qs["rel"][0]
        elif "year" in qs and "month" in qs:
            y = int(qs["year"][0])
            m = int(qs["month"][0])
            fpath = monthly_output_path(self.cfg, y, m)
            if fpath.exists():
                rel_str = str(fpath.relative_to(self.cfg.passwords_root)).replace("\\", "/")

        if fpath is None or not fpath.exists():
            self._send_html(404, _render_page(self.cfg, "غير موجود", '<div class="card"><h2>الملف غير موجود</h2></div>', active_nav="passwords"))
            return

        flash_html = _flash("success", "تم حفظ ملف الشهر وتحديث السجلات بنجاح.") if qs.get("saved", ["0"])[0] == "1" else ""
        doc = docx.Document(str(fpath))
        tables_html = []
        for idx, t in enumerate(doc.tables):
            site_name = self.cfg.sites[idx] if idx < len(self.cfg.sites) else ("موقع %d" % (idx + 1))
            rows_html = []
            for ri, r in enumerate(t.rows):
                tag = "th" if ri == 0 else "td"
                cells = "".join("<%s>%s</%s>" % (tag, _h(c.text.strip()), tag) for c in r.cells[:4])
                rows_html.append("<tr>%s</tr>" % cells)
            tables_html.append(
                '<div class="card sheet"><h3>%d. %s</h3><div class="table-scroll"><table class="sheet-table">%s</table></div></div>'
                % (idx + 1, _h(site_name), "".join(rows_html))
            )

        body = """
        <h1 class="page-title">%s</h1>
        <div class="toolbar">
          <a class="btn" href="/passwords/download?rel=%s">تحميل الملف (docx)</a>
          <a class="btn btn-secondary" href="/passwords">العودة للأرشيف</a>
        </div>
        <div class="sheet-grid">%s</div>
        """ % (_h(fpath.stem.lstrip("0123456789 -")), quote(rel_str), "".join(tables_html))
        self._send_html(200, _render_page(self.cfg, fpath.name, body, active_nav="passwords", flash_html=flash_html))

    def _handle_passwords_download(self, qs: Dict) -> None:
        rel = qs.get("rel", [""])[0]
        fpath = _safe_resolve_under(self.cfg.passwords_root, rel)
        if fpath is None or not fpath.is_file():
            self._send_html(404, _render_page(self.cfg, "غير موجود", '<div class="card"><h2>الملف غير موجود</h2></div>'))
            return
        self._send_bytes(
            200,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            fpath.read_bytes(),
            download_name=fpath.name,
        )

    def _handle_batches_list(self, qs: Dict) -> None:
        flash_html = _flash("success", qs["msg"][0]) if "msg" in qs and qs["msg"] else ""
        batches = list_batches(self.cfg)
        cards = []
        for b in batches:
            mogama_blocks = []
            for m in b["mogamas"]:
                gov_rows = []
                for g in m["governorates"]:
                    gov_rows.append(
                        '<tr><td>%s</td><td>%d ملفات</td><td><a class="btn btn-sm btn-secondary" href="/batches/download-zip?rel=%s">تحميل ZIP</a></td></tr>'
                        % (_h(g["name"]), g["file_count"], quote(g["rel_path"]))
                    )
                mogama_blocks.append(
                    """
                    <section class="mogama">
                      <div class="mogama-head">
                        <h3>%s <span class="muted">(%d محافظة)</span></h3>
                        <a class="btn btn-sm" href="/batches/download-zip?rel=%s">تحميل المجمع كامل (ZIP)</a>
                      </div>
                      <table>
                        <thead><tr><th>المحافظة</th><th>الملفات</th><th>تحميل</th></tr></thead>
                        <tbody>%s</tbody>
                      </table>
                    </section>
                    """
                    % (_h(m["name"]), m["gov_count"], quote(m["rel_path"]), "".join(gov_rows))
                )
            cards.append(
                '<div class="card"><h2>%d — %s</h2>%s</div>'
                % (b["year"], _h(b["batch_name"]), "".join(mogama_blocks) or "<p>لا توجد مجمعات.</p>")
            )

        body = """
        <h1 class="page-title">الدفعات والمجمعات</h1>
        <div class="toolbar"><a class="btn" href="/batches/import">استيراد كشف قوة جديد</a></div>
        %s
        """ % ("".join(cards) if cards else '<div class="card"><p>لا توجد دفعات مسجلة بعد.</p></div>')
        self._send_html(200, _render_page(self.cfg, "الدفعات", body, active_nav="batches", flash_html=flash_html))

    def _handle_batches_import_get(self, qs: Dict, flash_html: str = "") -> None:
        today = date.today()
        body = """
        <h1 class="page-title">استيراد كشف قوة وتوزيع المحافظات</h1>
        <div class="card">
          <form method="post" action="/batches/import" enctype="multipart/form-data">
            <div class="form-row">
              <div class="form-group">
                <label>السنة</label>
                <input type="number" name="year" value="%d" min="2020" max="2100" required>
              </div>
              <div class="form-group">
                <label>الدفعة</label>
                <select name="batch_month">
                  <option value="1">دفعة 1 (يناير)</option>
                  <option value="4">دفعة 4 (ابريل)</option>
                  <option value="7">دفعة 7 (يوليو)</option>
                  <option value="10" selected>دفعة 10 (اكتوبر)</option>
                </select>
              </div>
            </div>
            <label class="dropzone" id="dz" for="docx_file">
              <span class="dz-title" id="dz-title">اختر ملف الكشف</span>
              <span class="dz-hint" id="dz-hint">اضغط هنا أو اسحب الملف (.docx) إلى هذا المربع</span>
              <input type="file" id="docx_file" name="docx_file" accept=".docx" required>
            </label>
            <div class="form-actions">
              <button type="submit" class="btn btn-lg">استيراد وإنشاء الملفات</button>
              <span class="muted">سيتم إنشاء مجمع جديد داخل الدفعة، ولن يتم تعديل أي مجمع سابق.</span>
            </div>
            <script>
            (function () {
              var inp = document.getElementById('docx_file');
              var dz = document.getElementById('dz');
              var t = document.getElementById('dz-title');
              var h = document.getElementById('dz-hint');
              inp.addEventListener('change', function () {
                if (inp.files && inp.files.length) {
                  t.textContent = inp.files[0].name;
                  h.textContent = 'تم اختيار الملف — اضغط للتغيير';
                  dz.className = 'dropzone has-file';
                }
              });
            })();
            </script>
          </form>
        </div>
        """ % today.year
        self._send_html(200, _render_page(self.cfg, "استيراد دفعة", body, active_nav="batches_import", flash_html=flash_html))

    def _handle_batches_import_post(self) -> None:
        ctype = self.headers.get("Content-Type", "")
        raw_body = self._read_body()
        fields, files = _parse_multipart(ctype, raw_body)

        year = int(fields.get("year", str(date.today().year)))
        batch_month = int(fields.get("batch_month", "10"))
        if "docx_file" not in files or not files["docx_file"][1]:
            self._handle_batches_import_get({}, flash_html=_flash("error", "يرجى اختيار ملف .docx صالح."))
            return

        orig_name, file_bytes = files["docx_file"]
        result = export_batch_import(self.cfg, file_bytes, orig_name, year, batch_month)

        warn_html = "".join(_flash("warning", w) for w in result["warnings"])
        gov_rows = "".join(
            "<tr><td>%s</td><td>%d</td><td>%s</td></tr>"
            % (_h(g["gov_display"]), g["count"], _h(" ، ".join(g["files"])))
            for g in result["governorates"]
        )
        rel_q = quote(result["rel_mogama_dir"].replace("\\", "/"))
        st = result["stats"]

        body = """
        <h1 class="page-title">تم استيراد الدفعة بنجاح</h1>
        %s
        <div class="card">
          <h2>ملخص النتيجة — %s</h2>
          <p><strong>مسار المجلد الجديد:</strong> <span class="mono">%s</span></p>
          <p><strong>المحول المستخدم لملفات البحث:</strong> %s</p>
          <div class="stats-row">
            <div class="stat-box"><div class="num">%d</div><div class="lbl">إجمالي المجندين</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">عدد المحافظات</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">صفوف فارغة متجاهلة</div></div>
            <div class="stat-box"><div class="num">%d</div><div class="lbl">عناوين/فواصل متجاهلة</div></div>
          </div>
          <div style="display:flex;gap:10px;flex-wrap:wrap;">
            <a class="btn" href="/batches/download-zip?rel=%s">تحميل المجمع كامل (ZIP)</a>
            <form method="post" action="/api/open-folder" style="margin:0;">
              <input type="hidden" name="rel" value="%s">
              <button type="submit" class="btn btn-secondary">فتح المجلد (ويندوز)</button>
            </form>
            <a class="btn btn-secondary" href="/batches">العودة للدفعات</a>
          </div>
        </div>
        <div class="card">
          <h2>توزيع المحافظات</h2>
          <table>
            <thead><tr><th>المحافظة</th><th>العدد</th><th>الملفات المنشأة</th></tr></thead>
            <tbody>%s</tbody>
          </table>
        </div>
        """ % (
            warn_html,
            _h(result["mogama_name"]),
            _h(result["mogama_dir"]),
            _h("، ".join(result["converters_used"])),
            result["total_people"],
            len(result["governorates"]),
            st["skipped_empty"],
            st["skipped_non_data"] + st["skipped_header"],
            rel_q,
            _h(result["rel_mogama_dir"].replace("\\", "/")),
            gov_rows,
        )
        self._send_html(200, _render_page(self.cfg, "نتيجة الاستيراد", body, active_nav="batches"))

    def _handle_batches_download_zip(self, qs: Dict) -> None:
        rel = qs.get("rel", [""])[0]
        folder = _safe_resolve_under(self.cfg.data_dir, rel)
        if folder is None or not folder.is_dir():
            self._send_html(404, _render_page(self.cfg, "غير موجود", '<div class="card"><h2>المجلد غير موجود</h2></div>'))
            return
        zbytes = create_zip_bytes(folder)
        self._send_bytes(200, "application/zip", zbytes, download_name=folder.name + ".zip")

    def _handle_open_folder(self) -> None:
        raw = self._read_body().decode("utf-8", errors="replace")
        form = parse_qs(raw)
        rel = form.get("rel", [""])[0]
        folder = _safe_resolve_under(self.cfg.data_dir, rel)
        if folder is not None and folder.is_dir() and hasattr(os, "startfile"):
            try:
                os.startfile(str(folder))  # type: ignore
                self._redirect("/batches?msg=" + quote("تم فتح المجلد"))
                return
            except Exception as exc:
                logger.warning("os.startfile failed: %s", exc)
        self._redirect("/batches?msg=" + quote("فتح المجلد متاح على نظام ويندوز فقط. المسار: %s" % (folder or "")))


def create_server(config: AppConfig, host: Optional[str] = None, port: Optional[int] = None) -> ThreadingHTTPServer:
    """Create configured ThreadingHTTPServer."""
    bind_host = host if host is not None else config.host
    bind_port = port if port is not None else config.port
    srv = ThreadingHTTPServer((bind_host, bind_port), TahriyatHandler)
    srv.app_config = config  # type: ignore
    return srv
