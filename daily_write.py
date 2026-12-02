"""
daily_write.py
==============
Event Details page processing for the MTA Supplier Portal automation.

Called by mta_bid_scraper.py AFTER bid_package_downloader.download_bid_package()
has finished and the browser is back on the Event Details page:

    from daily_write import process_event_details
    summary = process_event_details(page=page, event_id=event_id, close_date=close_date,
                                    download_result=download_result, grid_meta=g,
                                    assigned_to=AGENT_NAME)

What it does (and the ONLY module that writes to Google Sheets):
    1. Reads event metadata (ID, start/end date, close time, status, line count).
    2. Reads every row of the Lines grid (description, quantity, UOM).
    3. For every line: opens the "Comments and Attachments" popup, reads the
       complete comment text, lists attachments, downloads each one into the
       event's FORMS folder, closes the popup / PDF tab.
    4. Verifies all lines were processed, then batch-appends one row per line to
       'Daily-Events' (skipping Event ID + Line No. pairs that already exist).

Framework: Playwright (sync API) - the same `page` object the scraper and
bid_package_downloader already use.  No second browser, no second login.
Download primitives (click-and-observe, PDF viewer saving, validation,
no-overwrite finalize, tab cleanup) are imported from bid_package_downloader.
"""
from __future__ import annotations

import datetime as dt
import logging
import re
import time
import uuid
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Optional

import gspread
from playwright.sync_api import Page

import bid_package_downloader as bpd
from bid_package_downloader import (
    DEFAULT_DOWNLOAD_ROOT,
    Attachment,
    _CLOSE_SELECTORS,
    _JS_ROWS,
    _JS_SCROLL,
    _click_and_observe,
    _finalize,
    _frames,
    _locate_link,
    _network_download,
    _restore,
    _short,
    _close_stray_tabs,
    _unlink,
    _validate_file,
    _viewer_button_download,
    _wait_viewer_ready,
    normalize_close_date,
    normalize_event_id,
    sanitize_name,
    _file_ext,
)

# ---------------------------------------------------------------- CONFIG ----
SHEET_ID = 
UPDATE_TAB = "Daily-Events"
SERVICE_ACCOUNT_JSON = "service_account.json"
AGENT_NAME = ""                       # default for 'Assigned To' (scraper passes its own AGENT_NAME)

HAS_ATTACHMENTS_YES = "Yes"           # change to "YES"/"NO" if your sheet uses upper case
HAS_ATTACHMENTS_NO = "No"

# Order used to save PDFs opened in Chrome's viewer.
#   "network": take the PDF bytes from the viewer's response / authenticated re-request
#   "button" : click the viewer's Download button (can pop a native "Save As" dialog
#              that Playwright cannot see, so it is the fallback here)
LINE_PDF_STRATEGY = ("network", "button")

MAX_LINE_RETRIES = 2                  # extra attempts for opening/reading a line popup
MAX_DOWNLOAD_RETRIES = 2              # extra attempts per attachment
POPUP_TIMEOUT_S = 25
# If any line cannot be processed: False -> write nothing for the event (it is
# retried on the next run because its ID never reaches the sheet);
# True -> write the lines that did succeed.
WRITE_PARTIAL = False
# ---------------------------------------------------------------------------

log = logging.getLogger("daily_write")
if not logging.getLogger().handlers:
    logging.basicConfig(level=logging.INFO, format="[%(levelname)s] %(message)s")

SHEET_COLUMNS = ["Status", "Assigned To", "Open Date", "Closing date", "Close Time",
                 "EVENT ID", "EVENT Line No.", "Has Attachments", "Item Description",
                 "Quantity", "UOM", "COMMENTS"]

_HEADER_ALIASES = {
    "status": "Status", "assignedto": "Assigned To", "agent": "Assigned To",
    "opendate": "Open Date", "closingdate": "Closing date", "closetime": "Close Time",
    "eventid": "EVENT ID", "eventlineno": "EVENT Line No.",
    "hasattachments": "Has Attachments", "itemdescription": "Item Description",
    "quantity": "Quantity", "uom": "UOM", "uomunitofmeasure": "UOM",
    "comments": "COMMENTS",
}


class EventPageLost(RuntimeError):
    """The Event Details page could not be re-acquired; stop processing this event."""


@dataclass
class _EventCtx:
    event_id: str
    event_folder: Path
    forms_folder: Path
    initial_pages: list
    written: set = field(default_factory=set)


# ================================================ BROWSER-SIDE JAVASCRIPT ====
# Reads the Lines grid and tags each row's Comments-and-Attachments icon with
# data-dw-line="<line number>" so it can be re-located from scratch any time.
_JS_LINES = r"""
(scrollLast) => {
  const norm = s => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();
  const cands = [...document.querySelectorAll('table')].filter(t => {
    const cells = [...t.querySelectorAll('th,td')].map(c => norm(c.innerText));
    return cells.includes('line number') && cells.some(c => c.startsWith('item description'));
  });
  const tbl = cands.filter(t => !cands.some(o => o !== t && t.contains(o)))[0];
  if (!tbl) return null;
  const hdrRow = [...tbl.querySelectorAll('tr')]
      .find(tr => [...tr.children].some(c => norm(c.innerText) === 'line number'));
  const hdr = hdrRow ? [...hdrRow.children].map(c => norm(c.innerText)) : [];
  const idx = (pred, d) => { const i = hdr.findIndex(pred); return i >= 0 ? i : d; };
  const iLine = idx(h => h === 'line number', 0);
  const iBid  = idx(h => h.startsWith('bid mandatory'), 1);
  const iDesc = idx(h => h.startsWith('item description'), 2);
  const iQty  = idx(h => h.startsWith('requested quantity'), 3);
  const iCom  = idx(h => h.startsWith('comments and attachments'), 4);
  const need = Math.max(iLine, iBid, iDesc, iQty, iCom);
  const clickable = 'a, button, [role="button"], input[type="image"], input[type="button"], img';
  const out = []; let last = null;
  [...document.querySelectorAll('tr')].forEach(tr => {
    if (tr === hdrRow) return;
    const cells = [...tr.children];
    if (cells.length <= need) return;
    const num = (cells[iLine].innerText || '').trim();
    if (!/^\d+$/.test(num)) return;
    const icon = cells[iCom].querySelector(clickable) || cells[iCom].querySelector('svg, i, span, div');
    if (icon) icon.setAttribute('data-dw-line', num);
    last = tr;
    out.push({
      line: parseInt(num, 10),
      bidMandatory: (cells[iBid].innerText || '').trim(),
      desc: (cells[iDesc].innerText || '').replace(/\s+/g, ' ').trim(),
      qtyRaw: (cells[iQty].innerText || '').trim(),
      hasIcon: !!icon
    });
  });
  if (scrollLast && last) last.scrollIntoView({block: 'end'});
  return out;
}
"""

# True for the frame that holds the "Line Comments and Attachments" popup content.
_JS_POPUP = r"""
() => {
  const t = (document.body && document.body.innerText) || '';
  const lines = t.split('\n').map(s => s.trim());
  if (lines.includes('Bidding Event Information')) return false;
  return lines.includes('Comments') || lines.includes('Attachments');
}
"""


# ================================================================ HELPERS ====
def _clean_qty(text: str):
    t = (text or "").replace(",", "").strip()
    try:
        d = Decimal(t)
    except InvalidOperation:
        return text.strip()
    return int(d) if d == d.to_integral_value() else float(d)


def _split_qty_uom(raw: str):
    """'660.0000\\nfoot' -> (660, 'foot').  Quantity and UOM are handled independently."""
    parts = [p.strip() for p in re.split(r"[\r\n]+", raw or "") if p.strip()]
    if not parts:
        return "", ""
    qty_txt, uom = parts[0], " ".join(parts[1:])
    if len(parts) == 1:
        m = re.match(r"^([\d,]*\.?\d+)\s+(.+)$", qty_txt)
        if m:
            qty_txt, uom = m.group(1), m.group(2)
    return _clean_qty(qty_txt), uom


def _norm_header(h: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (h or "").lower())


def _id_key(value) -> str:
    return normalize_event_id(str(value).strip().lstrip("'"))


def _line_key(value) -> str:
    digits = re.sub(r"\D", "", str(value))
    return digits.lstrip("0") or "0"


def _fmt_time(t: str) -> str:
    return re.sub(r"^0", "", re.sub(r"\s+", " ", t or "").strip())


# ======================================================= EVENT DIRECTORIES ===
def create_event_directories(event_id, close_date, download_root=DEFAULT_DOWNLOAD_ROOT):
    """Create/locate  <root>/MM-DD-YYYY-EVENTID/MM-DD-YYYY-EVENTID-FORMS  (same rule as the downloader)."""
    eid = normalize_event_id(event_id)
    cd = normalize_close_date(close_date)
    base = sanitize_name(f"{cd}-{eid}")
    event_folder = Path(download_root) / base
    forms_folder = event_folder / sanitize_name(f"{base}-FORMS")
    forms_folder.mkdir(parents=True, exist_ok=True)
    return event_folder, forms_folder


# ============================================================ PAGE SCOPES ====
def _find_lines_scope(page: Page, timeout_s: float = 15.0, scroll_last: bool = False):
    """(frame, rows) for the frame showing the Lines grid, else (None, None).  Also re-tags icons."""
    end = time.time() + timeout_s
    while True:
        for f in _frames(page):
            try:
                rows = f.evaluate(_JS_LINES, scroll_last)
            except Exception:
                continue
            if rows is not None:
                return f, rows
        if time.time() >= end:
            return None, None
        page.wait_for_timeout(400)


def _find_popup_scope(page: Page, timeout_s: float = 1.0):
    """The visible frame that currently shows the Line Comments and Attachments popup, else None."""
    end = time.time() + timeout_s
    while True:
        for f in _frames(page):
            try:
                if f != page.main_frame and not f.frame_element().is_visible():
                    continue
                if f.evaluate(_JS_POPUP):
                    return f
            except Exception:
                continue
        if time.time() >= end:
            return None
        page.wait_for_timeout(400)


# ===================================================== EVENT METADATA ========
def extract_event_metadata(page: Page, grid_meta: Optional[dict] = None) -> dict:
    """Event Name, Event ID, start/end date, close time, status and line count from the Event Details page."""
    scope, rows = _find_lines_scope(page, 20)
    if scope is None:
        raise EventPageLost("Event Details page (Lines grid) not found")
    body = scope.locator("body").inner_text()
    grid_meta = grid_meta or {}

    def rx(pattern, flags=0):
        m = re.search(pattern, body, flags)
        return m

    m_id = rx(r"Event ID[\s:]*([0-9]{10})\b")
    m_s = rx(r"Event Start Date[\s:]*(\d{2}/\d{2}/\d{4})(?:\s+(\d{1,2}:\d{2}\s*[AP]M))?")
    m_e = rx(r"Event End Date[\s:]*(\d{2}/\d{2}/\d{4})(?:\s+(\d{1,2}:\d{2}\s*[AP]M))?")
    m_st = rx(r"Event Status[ \t:]*\n?[ \t]*([^\n\t]+)")
    m_name = rx(r"Event Name[ \t:]*\n?[ \t]*([^\n\t]+)")
    m_rows = rx(r"\b(\d+)\s+rows?\b", re.I)

    meta = {
        "event_id": m_id.group(1) if m_id else "",
        "start_date": m_s.group(1) if m_s else grid_meta.get("start", ""),
        "end_date": m_e.group(1) if m_e else grid_meta.get("end", ""),
        "close_time": _fmt_time(m_e.group(2)) if (m_e and m_e.group(2)) else grid_meta.get("close_time", ""),
        "event_name": re.sub(r"\s+", " ", m_name.group(1)).strip() if m_name else "",
        "event_status": m_st.group(1).strip() if m_st else "",
        "declared_lines": int(m_rows.group(1)) if m_rows else None,
    }
    for key in ("start_date", "end_date", "close_time", "event_name"):
        if not meta[key]:
            log.warning("Metadata field %s not found on the page or in grid data", key)
    return meta


# ======================================================== LINE EXTRACTION ====
def extract_line_items(page: Page) -> list:
    """Scroll the Lines grid until stable and return every row (dynamic count)."""
    seen, stable = {}, 0
    for _ in range(40):
        scope, rows = _find_lines_scope(page, 15, scroll_last=True)
        if scope is None:
            raise EventPageLost("Lines grid disappeared while reading it")
        before = len(seen)
        for r in rows:
            seen.setdefault(r["line"], r)
        stable = stable + 1 if len(seen) == before else 0
        page.wait_for_timeout(500)
        if seen and stable >= 2:
            break
    out = []
    for n in sorted(seen):
        r = seen[n]
        qty, uom = _split_qty_uom(r["qtyRaw"])
        out.append({"line": n, "desc": r["desc"], "qty": qty, "uom": uom,
                    "has_icon": bool(r["hasIcon"])})
    if out and not any(x["has_icon"] for x in out):
        log.warning("No Comments/Attachments icon was found on ANY line - verify the icon selector")
    return out


# ================================================= POPUP: COMMENTS + FILES ===
def _read_popup(page: Page, scope) -> dict:
    body = scope.locator("body").inner_text().replace("\r\n", "\n")
    raw_lines = body.split("\n")
    stripped = [l.strip() for l in raw_lines]

    comments = ""
    if "Comments" in stripped:
        i = stripped.index("Comments")
        comments = "\n".join(l.rstrip() for l in raw_lines[i + 1:]).strip()
        comments = re.sub(r"\n{3,}", "\n\n", comments)

    m = re.search(r"^Description[ \t]*(?:\n[ \t]*)?(\S[^\n]*)$", body, re.M)
    popup_desc = m.group(1).strip() if m else ""

    rows = {}
    if "Filename" in body:                       # attachments grid present
        stable = 0
        for _ in range(30):
            try:
                data = scope.evaluate(_JS_ROWS) or []
            except Exception:
                data = []
            before = len(rows)
            for r in data:
                rows.setdefault(r["row"], r)
            stable = stable + 1 if len(rows) == before else 0
            try:
                at_bottom = bool(scope.evaluate(_JS_SCROLL))
            except Exception:
                at_bottom = True
            page.wait_for_timeout(300)
            if rows and (stable >= 2 or (at_bottom and stable >= 1)):
                break
    return {"comments": comments, "popup_description": popup_desc,
            "rows": [rows[k] for k in sorted(rows)]}


def _ensure_line_popup(page: Page, line_no: int):
    """Return the popup scope for `line_no`, (re)opening it from the Lines grid if needed."""
    scope = _find_popup_scope(page, 0.8)
    if scope is not None:
        return scope
    for attempt in range(1, 4):
        fs, _ = _find_lines_scope(page, 15)
        if fs is None:
            raise EventPageLost("Event Details page not available to open the line popup")
        loc = fs.locator(f'[data-dw-line="{line_no}"]')
        if loc.count() == 0:
            log.info("Line %s has no Comments/Attachments popup control; treating as empty", line_no)
            return None
        loc = loc.first
        try:
            loc.scroll_into_view_if_needed(timeout=10000)
            loc.click(timeout=15000)
        except Exception as e:
            log.info("Line %s popup control unavailable (%s); treating as empty", line_no, _short(e))
            return None
        scope = _find_popup_scope(page, POPUP_TIMEOUT_S)
        if scope is not None:
            page.wait_for_timeout(500)
            return scope
        log.warning("Line %s popup did not open (attempt %s/3)", line_no, attempt)
    log.info("Line %s has no popup to display; treating comments/attachments as empty", line_no)
    return None


def _close_line_popup(page: Page) -> bool:
    """Close the popup (not the Event Details page) and wait for the Lines grid again."""
    if _find_popup_scope(page, 0.8) is not None:
        closed = False
        for f in _frames(page):
            for sel in _CLOSE_SELECTORS:
                try:
                    loc = f.locator(sel)
                    for i in range(min(loc.count(), 3)):
                        if loc.nth(i).is_visible():
                            loc.nth(i).click(timeout=5000)
                            if _find_popup_scope(page, 2.5) is None:
                                closed = True
                                break
                except Exception:
                    continue
                if closed:
                    break
            if closed:
                break
        if not closed:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            closed = _find_popup_scope(page, 2.5) is None
        if not closed:
            return False
    fs, _ = _find_lines_scope(page, 10)
    return fs is not None


def extract_comments_and_attachments(page: Page, line_number: int, folders: Optional[_EventCtx] = None) -> dict:
    """
    Open the popup for `line_number` (if not already open) and return
    {"comments", "popup_description", "attachments": [Attachment, ...]}.
    `folders` supplies the destination FORMS folder for the Attachment objects.
    """
    scope = _ensure_line_popup(page, line_number)
    if scope is None:
        return {"comments": "EMPTY", "popup_description": "", "attachments": []}
    info = _read_popup(page, scope)
    atts, seen = [], {}
    for i, r in enumerate(info["rows"], 1):
        fn, desc = r["filename"], r["description"]
        if not fn:
            log.warning("Line %s: attachment row %s has no filename - skipped", line_number, i)
            continue
        occ = seen.get(fn, 0)
        seen[fn] = occ + 1
        ext = _file_ext(fn)
        dest = folders.forms_folder if folders else Path(".")
        atts.append(Attachment(i, fn, desc, occ, ext, ext.lstrip(".").upper() or "UNKNOWN",
                               False, dest, "FORMS", sanitize_name(fn)))
    info["attachments"] = atts
    return info


# ================================================== ATTACHMENT DOWNLOADS =====
def _save_pdf(viewer: Page, responses: list, tmp: Path, ext: str) -> str:
    errors = []
    for strategy in LINE_PDF_STRATEGY:
        try:
            if strategy == "network":
                _network_download(viewer, responses, tmp)
                _validate_file(tmp, ext)
                return "network capture"
            if strategy == "button":
                if bpd._BUTTON_STATS["fail"] >= 2 and bpd._BUTTON_STATS["ok"] == 0:
                    errors.append("button: skipped (not usable in this browser)")
                    continue
                try:
                    _viewer_button_download(viewer, tmp)
                    _validate_file(tmp, ext)
                except Exception:
                    bpd._BUTTON_STATS["fail"] += 1
                    raise
                bpd._BUTTON_STATS["ok"] += 1
                return "PDF viewer download button"
        except Exception as e:
            errors.append(f"{strategy}: {_short(e, 110)}")
            _unlink(tmp)
    raise RuntimeError("could not save PDF -> " + " | ".join(errors))


def _attempt_line(page: Page, line_no: int, att: Attachment, ctx: _EventCtx):
    tmp = att.dest_dir / f".dl-{uuid.uuid4().hex[:8]}.part"
    bpd._assert_inside(tmp, ctx.event_folder)
    outcome = None
    try:
        scope = _ensure_line_popup(page, line_no)          # re-opens THIS line if the popup was lost
        link = _locate_link(scope, att)
        outcome = _click_and_observe(page, link)

        if outcome.kind == "download":                     # XLSX / XLS / DOCX / DOC / ...
            dl = outcome.download
            err = dl.failure()
            if err:
                raise RuntimeError(f"browser download failed: {err}")
            dl.save_as(tmp)                                # waits for the download to finish
            sug = sanitize_name(dl.suggested_filename or "")
            if att.ext == ".pdf" and Path(sug).suffix.lower() == ".pdf":
                name = att.target_name
            elif Path(sug).suffix:
                name = sug
            else:
                name = att.target_name
            method = "direct download"
        elif outcome.kind in ("popup", "navigated"):       # PDF viewer
            viewer = outcome.viewer
            _wait_viewer_ready(viewer)
            method = _save_pdf(viewer, outcome.responses, tmp, Path(att.target_name).suffix)
            name = att.target_name
        else:
            raise RuntimeError("click produced no download, new tab or navigation")

        final, reused = _finalize(tmp, att.dest_dir, name, ctx.written, ctx.event_folder)
        if final.suffix.lower() in (".crdownload", ".part", ".tmp"):
            raise RuntimeError(f"temporary extension left on final file: {final.name}")
        if final.stat().st_size <= 0:
            raise RuntimeError("saved file is empty")
        return final, reused, method
    finally:
        _unlink(tmp)
        _restore(page, ctx.initial_pages, outcome)         # close PDF tab / go back from same-tab PDF


def download_line_attachments(page: Page, line_no: int, attachments: list, ctx: _EventCtx) -> dict:
    """Download every attachment of one line into the FORMS folder. Never raises per-file."""
    res = {"downloaded": [], "failed": []}
    total = len(attachments)
    for att in attachments:
        log.info("Line %s attachment [%s/%s]: %s", line_no, att.index, total, att.filename)
        ok, err = False, ""
        for attempt in range(1, MAX_DOWNLOAD_RETRIES + 2):
            if page.is_closed():
                err = "browser page was closed"
                break
            try:
                final, reused, method = _attempt_line(page, line_no, att, ctx)
                res["downloaded"].append(final.name)
                log.info("Attachment %s: %s", "already on disk (verified)" if reused else "downloaded successfully",
                         final.name)
                ok = True
                break
            except EventPageLost:
                raise
            except Exception as e:
                err = _short(e)
                log.warning("Attempt %s/%s failed for %s: %s", attempt, MAX_DOWNLOAD_RETRIES + 1, att.filename, err)
                page.wait_for_timeout(1500)
        if not ok:
            res["failed"].append({"line": line_no, "filename": att.filename, "reason": err})
            log.error("Attachment failed (line %s): %s - %s", line_no, att.filename, err)
    return res


# ===================================================== PER-LINE PROCESSING ===
def process_line_item(page: Page, line: dict, ctx: _EventCtx) -> dict:
    """Process one line: popup -> comments -> attachments -> close popup -> back on Event Details."""
    n = line["line"]
    out = {"comments": "EMPTY", "attachments_found": 0, "attachments_downloaded": 0,
           "attachment_failures": [], "warnings": []}
    if not line["has_icon"]:
        log.info("Line %s has no Comments/Attachments icon", n)
        return out

    if _find_popup_scope(page, 0.5) is not None:           # stale popup from an earlier failure
        _close_line_popup(page)

    last_err = None
    info = None
    for attempt in range(1, MAX_LINE_RETRIES + 2):
        try:
            info = extract_comments_and_attachments(page, n, ctx)
            break
        except EventPageLost:
            raise
        except Exception as e:
            last_err = e
            log.warning("Line %s popup read failed (attempt %s): %s", n, attempt, _short(e))
            _close_stray_tabs(page, ctx.initial_pages)
            _close_line_popup(page)
    if info is None:
        # Popup absence is a normal condition, not a failed line.
        log.info("Line %s: popup unavailable after retries; recording empty comments/no attachments", n)
        return out

    if info is None:
        return out

    try:
        out["comments"] = info["comments"] or "EMPTY"
        log.info("Comments extracted (%s chars)", len(out["comments"]))
        pd, ld = re.sub(r"\s+", " ", info["popup_description"]).lower(), line["desc"].lower()
        if pd and ld and not (ld.startswith(pd[:25]) or pd.startswith(ld[:25])):
            msg = f"line {n}: popup description does not match grid description"
            out["warnings"].append(msg)
            log.warning(msg)

        atts = info["attachments"]
        out["attachments_found"] = len(atts)
        log.info("Attachments detected: %s", len(atts))
        if atts:
            d = download_line_attachments(page, n, atts, ctx)
            out["attachments_downloaded"] = len(d["downloaded"])
            out["attachment_failures"] = d["failed"]
    finally:
        log.info("Returning to Event Details")
        if not _close_line_popup(page):
            raise EventPageLost(f"could not close line {n} popup / return to Event Details")
    return out


# ================================================================ SHEETS =====
_ws_cache = {}


def _open_ws():
    if "ws" not in _ws_cache:
        gc = gspread.service_account(filename=SERVICE_ACCOUNT_JSON)
        _ws_cache["ws"] = gc.open_by_key(SHEET_ID).worksheet(UPDATE_TAB)
    return _ws_cache["ws"]


def _read_header_and_keys(ws):
    rows = ws.get_all_values()
    for r, row in enumerate(rows):
        if "eventid" in [_norm_header(c) for c in row]:
            header = [c.strip() for c in row]
            col = {}
            for i, h in enumerate(header):
                canon = _HEADER_ALIASES.get(_norm_header(h))
                if canon and canon not in col:
                    col[canon] = i
            id_i, ln_i = col.get("EVENT ID"), col.get("EVENT Line No.")
            keys = set()
            if id_i is not None and ln_i is not None:
                for x in rows[r + 1:]:
                    if len(x) > max(id_i, ln_i) and x[id_i].strip() and x[ln_i].strip():
                        keys.add((_id_key(x[id_i]), _line_key(x[ln_i])))
            return header, col, keys
    raise RuntimeError(f"Header row with 'EVENT ID' not found in {ws.title}")


def update_daily_events_sheet(event_records: list, ws=None) -> dict:
    """Validate and batch-append line records; skips (EVENT ID, Line No.) pairs already present."""
    for r in event_records:
        if not r.get("EVENT ID") or r.get("EVENT Line No.") in (None, ""):
            raise ValueError(f"record missing EVENT ID / line number: {r}")
    ws = ws or _open_ws()
    header, col, _ = _read_header_and_keys(ws)
    missing = [c for c in SHEET_COLUMNS if c not in col]
    if missing:
        log.warning("Sheet has no column for: %s (values dropped)", ", ".join(missing))

    last_exc = None
    for attempt in range(1, 4):
        try:
            _, _, existing = _read_header_and_keys(ws)     # re-read: a timed-out earlier attempt may have landed
            pending, batch_seen, skipped = [], set(), 0
            for rec in event_records:
                key = (_id_key(rec["EVENT ID"]), _line_key(rec["EVENT Line No."]))
                if key in existing or key in batch_seen:
                    skipped += 1
                    continue
                batch_seen.add(key)
                row = [""] * len(header)
                for canon, i in col.items():
                    v = rec.get(canon, "")
                    row[i] = "" if v is None else v
                pending.append(row)
            if pending:
                # NOT ws.append_rows(): Sheets' append API guesses where the "table" is, and a header
                # row with blank cells (e.g. B1 / L1) or '' padding cells makes it start in the wrong
                # column (M, then Y, ...).  Write to an explicit range starting in column A instead.
                all_vals = ws.get_all_values()
                last = max((i for i, rw in enumerate(all_vals, 1) if any(str(c).strip() for c in rw)),
                           default=1)
                start = last + 1
                need = start + len(pending) - 1
                if need > ws.row_count:
                    ws.add_rows(need - ws.row_count)
                ws.update(range_name=f"A{start}", values=pending, value_input_option="RAW")  # ONE API call
            return {"appended": len(pending), "skipped_duplicates": skipped}
        except gspread.exceptions.APIError as e:
            last_exc = e
            log.warning("Sheets API error (attempt %s/3): %s", attempt, _short(e))
            time.sleep(2 * attempt)
    raise last_exc


# ============================================================== MAIN ENTRY ===
def process_event_details(page: Page, event_id, close_date, *, download_result=None,
                          grid_meta: Optional[dict] = None, assigned_to: Optional[str] = None,
                          download_root=DEFAULT_DOWNLOAD_ROOT, write_sheet: bool = True) -> dict:
    """
    Process the Event Details page the browser is currently on.

    download_result : BidPackageResult from bid_package_downloader (its folders are reused so line
                      attachments land beside the bid-package files).
    grid_meta       : optional {"start","end","close_time"} from the Bidding Opportunities grid,
                      used only if the page itself does not show those values.
    Returns an event-level summary dict (see keys below). Never raises for portal/sheet problems.
    """
    log.info("Starting daily_write.py")
    eid = normalize_event_id(event_id)
    summary = {"event_id": eid, "total_lines": 0, "processed_lines": 0, "failed_lines": [],
               "attachments_found": 0, "attachments_downloaded": 0, "attachment_failures": [],
               "google_sheet_updated": False, "sheet_result": None, "warnings": [],
               "status": "FAILED", "event_audit": {}}
    log.info("Event ID: %s", eid)

    try:
        meta = extract_event_metadata(page, grid_meta)
        if meta["event_id"] and meta["event_id"] != eid:
            raise RuntimeError(f"page shows event {meta['event_id']} but expected {eid}")

        if download_result is not None and getattr(download_result, "event_folder", ""):
            event_folder = Path(download_result.event_folder)
            forms_folder = Path(download_result.forms_folder)
            forms_folder.mkdir(parents=True, exist_ok=True)
        else:
            event_folder, forms_folder = create_event_directories(eid, close_date, download_root)

        lines = extract_line_items(page)
        total = len(lines)
        if meta["declared_lines"] is not None and meta["declared_lines"] != total:
            summary["warnings"].append(
                f"page declares {meta['declared_lines']} rows but {total} were read")
            log.warning(summary["warnings"][-1])
        summary["total_lines"] = total
        log.info("Total line items detected: %s", total)
        if total == 0:
            raise RuntimeError("no line items found")
    except Exception as e:
        summary["warnings"].append(_short(e))
        log.error("Event setup failed: %s", _short(e))
        return summary

    ctx = _EventCtx(eid, event_folder, forms_folder, list(page.context.pages))
    owner = AGENT_NAME if assigned_to is None else assigned_to
    processed_on = dt.date.today().strftime("%m/%d/%Y")
    records, aborted = [], False

    for line in lines:
        n = line["line"]
        if aborted:
            summary["failed_lines"].append({"line": n, "reason": "event page lost earlier"})
            continue
        log.info("Processing line item %s", n)
        try:
            r = process_line_item(page, line, ctx)
        except EventPageLost as e:
            aborted = True
            summary["failed_lines"].append({"line": n, "reason": _short(e)})
            log.error("Line %s: %s - stopping event", n, _short(e))
            continue
        except Exception as e:
            summary["failed_lines"].append({"line": n, "reason": _short(e)})
            log.error("Line %s failed: %s", n, _short(e))
            _close_stray_tabs(page, ctx.initial_pages)
            if not _close_line_popup(page):
                aborted = True
            continue

        summary["processed_lines"] += 1
        summary["attachments_found"] += r["attachments_found"]
        summary["attachments_downloaded"] += r["attachments_downloaded"]
        summary["attachment_failures"] += r["attachment_failures"]
        summary["warnings"] += r["warnings"]
        records.append({
            "Status": processed_on,
            "Assigned To": meta["event_name"] or owner,   # Event Name -> column B
            "Open Date": meta["start_date"],
            "Closing date": meta["end_date"],
            "Close Time": meta["close_time"],
            "EVENT ID": eid,
            "EVENT Line No.": n,
            "Has Attachments": HAS_ATTACHMENTS_YES if r["attachments_found"] else HAS_ATTACHMENTS_NO,
            "Item Description": line["desc"],
            "Quantity": line["qty"],
            "UOM": line["uom"],
            "COMMENTS": r["comments"],
        })

    # unexpected change in the number of lines while we worked?
    try:
        again = extract_line_items(page)
        if len(again) != total:
            summary["warnings"].append(f"line count changed during processing: {total} -> {len(again)}")
            log.warning(summary["warnings"][-1])
    except Exception:
        pass

    summary["event_audit"] = {eid: records}
    complete = (not summary["failed_lines"]) and summary["processed_lines"] == total
    if complete:
        log.info("All line items processed")
    else:
        log.error("Event incomplete: %s of %s lines processed; failed=%s",
                  summary["processed_lines"], total, [f["line"] for f in summary["failed_lines"]])

    if write_sheet and records and (complete or WRITE_PARTIAL):
        try:
            log.info("Updating Google Sheets")
            summary["sheet_result"] = update_daily_events_sheet(records)
            summary["google_sheet_updated"] = True
            log.info("Google Sheets updated successfully (%s)", summary["sheet_result"])
        except Exception as e:
            summary["warnings"].append(f"Google Sheets update failed: {_short(e)}")
            log.error(summary["warnings"][-1])
            summary["status"] = "SHEET_UPDATE_FAILED"
            return summary
    elif not complete:
        log.warning("Sheet NOT updated for %s because the event is incomplete", eid)

    if not complete:
        summary["status"] = "INCOMPLETE"
    elif summary["attachment_failures"]:
        summary["status"] = "COMPLETED_WITH_ATTACHMENT_FAILURES"
    else:
        summary["status"] = "COMPLETED"
    log.info("Event processing completed: %s", summary["status"])
    return summary