"""
bid_package_downloader.py
=========================
MTA Supplier Portal - Bid Package downloader.

Owns ALL folder creation and file downloading for a bid package.  The main
scraper only calls:

    from bid_package_downloader import download_bid_package
    result = download_bid_package(page=page, event_id=event_id, close_date=close_date)

Folder layout produced (per event):

    <download_root>/
        MM-DD-YYYY-<EVENT_ID>/                  <- "Event Details" attachment
            MM-DD-YYYY-<EVENT_ID>-FORMS/        <- every other attachment

Design notes
------------
* Reuses the caller's Playwright page / context / login session.  It never
  launches a browser.
* Attachment metadata (filename, description, type, destination) is collected
  FIRST, by scrolling the modal table to the end.  Each attachment is then
  processed on its own and its link is RE-LOCATED from scratch each time, so
  tab switches / page reloads can never leave a stale locator behind.
* A single click-and-observe step decides what the portal did:
      - "download"  -> browser started a download   (XLSX / DOCX / ...)
      - "popup"     -> a new tab opened             (usually the PDF viewer)
      - "navigated" -> the same tab navigated       (PDF viewer in same tab)
* Every file is written to a hidden temp name inside the destination folder,
  validated, then renamed.  Existing files are never overwritten.
"""
from __future__ import annotations

import datetime as dt
import os
import re
import time
import uuid
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Optional

from playwright.sync_api import Download, Page

# ---------------------------------------------------------------- CONFIG ----
DEFAULT_DOWNLOAD_ROOT = r""
MAX_RETRIES = 2                      # retries AFTER the first attempt (3 attempts total)
DOWNLOAD_TIMEOUT_MS = 45000          # direct-download start timeout
BUTTON_DOWNLOAD_TIMEOUT_MS = 20000   # PDF-viewer button -> download event timeout
CLICK_OBSERVE_TIMEOUT_S = 45         # max wait for "something" to happen after a click
POPUP_GRACE_S = 4                    # after a new tab opens, wait this long for a download
NAV_GRACE_S = 2                      # same for same-tab navigation
VIEWER_BUTTON_TIMEOUT_S = 10         # how long to look for the viewer download button
MODAL_TIMEOUT_S = 25
# Order in which PDF-viewer saving strategies are tried.
#   "button"  : click Chrome PDF viewer's Download button, capture download event
#   "network" : take the PDF bytes from the viewer's network response / authenticated re-request
PDF_STRATEGY = ("button", "network")
EVENT_DETAILS_DESCRIPTION = "event details"
# ---------------------------------------------------------------------------

_VBP_RE = re.compile(r"^\s*View Bid Package\s*$", re.I)
_BUTTON_STATS = {"ok": 0, "fail": 0}   # lets us stop wasting time on a button that never works


# =========================================================== RESULT TYPES ====
@dataclass
class BidPackageResult:
    event_id: str
    close_date: str
    event_folder: str = ""
    forms_folder: str = ""
    downloaded_files: list = field(default_factory=list)   # names saved on disk (incl. reused)
    failed_files: list = field(default_factory=list)
    errors: dict = field(default_factory=dict)             # failed filename -> last error
    reused_files: list = field(default_factory=list)       # already on disk, verified, not re-downloaded
    total_attachments: int = 0
    successful_count: int = 0
    failed_count: int = 0
    status: str = "FAILED"            # SUCCESS | PARTIAL SUCCESS | FAILED | NO ATTACHMENTS
    event_details_downloaded: bool = False
    event_details_count: int = 0
    modal_closed: bool = False
    warnings: list = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass
class Attachment:
    index: int
    filename: str
    description: str
    occurrence: int          # n-th link with this exact filename (handles duplicate names)
    ext: str
    file_type: str
    is_event_details: bool
    dest_dir: Path
    dest_label: str
    target_name: str


@dataclass
class _Outcome:
    kind: str                              # download | popup | navigated | none
    download: Optional[Download] = None
    viewer: Optional[Page] = None
    responses: list = field(default_factory=list)


class NoBidPackageControl(RuntimeError):
    pass


# ================================================================ HELPERS ====
def _log(msg: str = "") -> None:
    print(msg, flush=True)


def _short(e: BaseException, n: int = 220) -> str:
    s = f"{type(e).__name__}: {str(e).strip().splitlines()[0] if str(e).strip() else ''}"
    return s if len(s) <= n else s[:n] + "..."


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip().lower()


_INVALID_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = {"CON", "PRN", "AUX", "NUL"} | {f"COM{i}" for i in range(1, 10)} | {f"LPT{i}" for i in range(1, 10)}


def sanitize_name(name: str, fallback: str = "file", max_len: int = 150) -> str:
    """Make a string safe as a single Windows file/folder name."""
    name = _INVALID_CHARS.sub("_", str(name or ""))
    name = re.sub(r"\s+", " ", name).strip().rstrip(". ")
    stem, ext = os.path.splitext(name)
    if stem.upper() in _RESERVED:
        stem = "_" + stem
    if len(stem) + len(ext) > max_len:
        stem = stem[: max(1, max_len - len(ext))]
    name = stem + ext
    return name or fallback


def normalize_close_date(value) -> str:
    """Return MM-DD-YYYY from a date/datetime or common string formats."""
    if isinstance(value, dt.date):                 # datetime is a date subclass
        return value.strftime("%m-%d-%Y")
    s = re.split(r"[ T]", str(value or "").strip())[0]
    for fmt in ("%m/%d/%Y", "%m-%d-%Y", "%Y-%m-%d", "%Y/%m/%d", "%m/%d/%y", "%m-%d-%y"):
        try:
            return dt.datetime.strptime(s, fmt).strftime("%m-%d-%Y")
        except ValueError:
            continue
    raise ValueError(f"Cannot parse closing date {value!r}")


def normalize_event_id(value) -> str:
    """Keep event IDs as text; preserve / restore leading zeros (10 digits)."""
    s = re.sub(r"\s+", "", str(value or "")).lstrip("'")
    return s.zfill(10) if s.isdigit() and len(s) < 10 else s


def _file_ext(filename: str) -> str:
    ext = Path(filename).suffix
    return ext.lower() if re.fullmatch(r"\.[A-Za-z][A-Za-z0-9]{1,4}", ext or "") else ""


def _validate_file(path: Path, ext: str = "") -> None:
    """Raise if the file is missing, empty or obviously not what its extension says."""
    if not path.exists():
        raise FileNotFoundError(f"file was not saved: {path.name}")
    if path.stat().st_size <= 0:
        raise ValueError("downloaded file is empty")
    with open(path, "rb") as fh:
        head = fh.read(1024)
    ext = (ext or path.suffix).lower()
    if ext == ".pdf" and b"%PDF" not in head:
        raise ValueError("downloaded file is not a valid PDF (no %PDF header) - possibly an HTML/error page")
    if ext in (".xlsx", ".xlsm", ".docx", ".pptx", ".zip") and not head.startswith(b"PK"):
        raise ValueError(f"downloaded file is not a valid {ext} (no ZIP header)")


def _is_valid_file(path: Path) -> bool:
    try:
        _validate_file(path, path.suffix)
        return True
    except Exception:
        return False


def _unlink(path: Path) -> None:
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass


def _unique_path(path: Path) -> Path:
    n = 2
    while True:
        cand = path.with_name(f"{path.stem} ({n}){path.suffix}")
        if not cand.exists():
            return cand
        n += 1


def _assert_inside(path: Path, root: Path) -> None:
    try:
        path.resolve().relative_to(root.resolve())
    except ValueError:
        raise PermissionError(f"refusing to write outside the event folder: {path}")


def _frames(page: Page) -> list:
    """The page itself (main frame) followed by every child frame."""
    out = [page]
    try:
        out += [f for f in page.frames if f != page.main_frame]
    except Exception:
        pass
    return out


# ================================================ BROWSER-SIDE JAVASCRIPT ====
# Finds the attachments table: the innermost <table> that has both a
# 'Filename' and a 'Description' header cell.
_JS_FIND = r"""
const norm = s => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();
const findTable = () => {
  const cands = [...document.querySelectorAll('table')].filter(t => {
    const cells = [...t.querySelectorAll('th,td')].map(c => norm(c.innerText));
    return cells.some(c => c.startsWith('filename')) && cells.some(c => c.startsWith('description'));
  });
  return cands.filter(t => !cands.some(o => o !== t && t.contains(o)))[0] || null;
};
"""

_JS_HAS_TABLE = "() => {" + _JS_FIND + " const t = findTable(); return !!t && t.getClientRects().length > 0; }"

_JS_ROWS = "() => {" + _JS_FIND + r"""
  const tbl = findTable();
  if (!tbl) return null;
  const out = [];
  [...tbl.querySelectorAll('tr')].forEach((tr, i) => {
    if (tr.querySelector('table')) return;
    const a = [...tr.querySelectorAll('a')].find(x => norm(x.innerText));
    if (!a) return;
    const cells = [...tr.children];
    const ci = cells.findIndex(c => c.contains(a));
    const rest = cells.slice(ci + 1)
      .map(c => (c.innerText || '').replace(/\s+/g, ' ').trim()).filter(Boolean);
    out.push({row: i, filename: (a.innerText || '').replace(/\s+/g, ' ').trim(),
              description: rest[0] || ''});
  });
  return out;
}"""

# Scrolls the table's last row into view and every scrollable ancestor down one step.
# Returns true when everything is already at the bottom.
_JS_SCROLL = "() => {" + _JS_FIND + r"""
  const tbl = findTable();
  if (!tbl) return true;
  const rows = tbl.querySelectorAll('tr');
  if (rows.length) rows[rows.length - 1].scrollIntoView({block: 'end'});
  let atBottom = true;
  for (let el = tbl.parentElement; el; el = el.parentElement) {
    if (el.scrollHeight > el.clientHeight + 2) {
      const oy = getComputedStyle(el).overflowY;
      if (oy === 'auto' || oy === 'scroll' || el === document.documentElement || el === document.body) {
        el.scrollTop += Math.max(el.clientHeight * 0.8, 100);
        if (el.scrollTop + el.clientHeight < el.scrollHeight - 2) atBottom = false;
      }
    }
  }
  return atBottom;
}"""

# Chrome's PDF viewer keeps its toolbar inside (open) shadow roots; walk them manually.
_JS_DEEP_CLICK = r"""() => {
  const sels = ['#download'];
  const walk = root => {
    for (const s of sels) { const el = root.querySelector(s); if (el) return el; }
    for (const e of root.querySelectorAll('*')) {
      if (e.shadowRoot) { const r = walk(e.shadowRoot); if (r) return r; }
    }
    return null;
  };
  const el = walk(document);
  if (el) { el.click(); return true; }
  return false;
}"""

_VIEWER_BUTTON_SELECTORS = (
    "cr-icon-button#download", "#download",
    "cr-icon-button[title='Download']", "cr-icon-button[aria-label='Download']",
    "[title='Download']", "[aria-label='Download']",
)

_CLOSE_SELECTORS = (
    "[aria-label='Close' i]", "[title='Close' i]", "[title='Close Window' i]",
    "[id*='ptModFrame' i][id*='close' i]", "[class*='modal' i] [class*='close' i]",
    "a:has-text('×')", "button:has-text('×')", "a:has-text('✕')", "button:has-text('✕')",
)


# ================================================== MODAL / TABLE HANDLING ===
def _find_modal_scope(page: Page, timeout_s: float = 1.0):
    """Return the page/frame that currently shows the attachments table, else None."""
    end = time.time() + timeout_s
    while True:
        for f in _frames(page):
            try:
                if f.evaluate(_JS_HAS_TABLE):
                    return f
            except Exception:
                continue
        if time.time() >= end:
            return None
        page.wait_for_timeout(400)


def _find_vbp_control(page: Page, timeout_s: float):
    end = time.time() + timeout_s
    while True:
        for f in _frames(page):
            candidates = (
                f.get_by_role("button", name=_VBP_RE),
                f.get_by_role("link", name=_VBP_RE),
                f.locator("a:visible, button:visible, [role=button]:visible, input[type=button]:visible")
                 .filter(has_text=_VBP_RE),
                f.get_by_text(_VBP_RE),
            )
            for loc in candidates:
                try:
                    for i in range(min(loc.count(), 5)):
                        if loc.nth(i).is_visible():
                            return loc.nth(i)
                except Exception:
                    pass
        if time.time() >= end:
            return None
        page.wait_for_timeout(400)


def _ensure_modal(page: Page):
    """Make sure the Bid Package modal is open; (re)open it if needed. Returns its scope."""
    scope = _find_modal_scope(page, 1.5)
    if scope is not None:
        return scope
    ctrl = _find_vbp_control(page, 10)
    if ctrl is None:
        raise NoBidPackageControl("'View Bid Package' control not found on the current page")
    ctrl.click(timeout=15000)
    scope = _find_modal_scope(page, MODAL_TIMEOUT_S)
    if scope is None:
        raise RuntimeError("View Bid Package modal / attachments table did not appear")
    page.wait_for_timeout(500)
    return scope


def _collect_attachments(page: Page, scope, event_folder: Path, forms_folder: Path) -> list:
    """Scroll the attachments table to the end and return metadata for every row."""
    # give the grid a moment to populate
    for _ in range(20):
        try:
            if scope.evaluate(_JS_ROWS):
                break
        except Exception:
            pass
        page.wait_for_timeout(500)

    rows, stable = {}, 0
    for _ in range(300):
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
        page.wait_for_timeout(600)
        if stable >= 3 or (at_bottom and stable >= 2):
            break

    atts, seen = [], {}
    event_details_count = 0
    for i, key in enumerate(sorted(rows), 1):
        raw = rows[key]
        filename, desc = raw["filename"], raw["description"]
        occ = seen.get(filename, 0)
        seen[filename] = occ + 1
        ext = _file_ext(filename)
        is_ed = _norm(desc) == EVENT_DETAILS_DESCRIPTION
        if is_ed:
            event_details_count += 1

            target = sanitize_name(
                f"{event_folder.name}-{event_details_count}{(ext or '.pdf').upper()}"
            )
            dest, label = event_folder, "EVENT FOLDER"
        else:
            target, dest, label = sanitize_name(filename), forms_folder, "FORMS"
        atts.append(Attachment(i, filename, desc, occ, ext, ext.lstrip(".").upper() or "UNKNOWN",
                               is_ed, dest, label, target))
    return atts

    

def _locate_link(scope, att: Attachment):
    """Fresh locator for one attachment link (never reused across navigations)."""
    pat = re.compile(r"^\s*" + re.escape(att.filename) + r"\s*$")
    loc = scope.locator("a:visible").filter(has_text=pat)
    n = loc.count()
    if n == 0:
        raise RuntimeError(f"attachment link '{att.filename}' not found in the table")
    return loc.nth(min(att.occurrence, n - 1))


def _close_modal(page: Page) -> bool:
    if _find_modal_scope(page, 1.0) is None:
        return True
    for f in _frames(page):
        for sel in _CLOSE_SELECTORS:
            try:
                loc = f.locator(sel)
                for i in range(min(loc.count(), 3)):
                    if loc.nth(i).is_visible():
                        loc.nth(i).click(timeout=5000)
                        if _find_modal_scope(page, 2.5) is None:
                            return True
            except Exception:
                continue
    try:
        page.keyboard.press("Escape")
    except Exception:
        pass
    return _find_modal_scope(page, 2.5) is None


def _wait_event_page(page: Page, timeout_s: float = 10) -> bool:
    end = time.time() + timeout_s
    while time.time() < end:
        for f in _frames(page):
            try:
                if f.get_by_text("Bidding Event Information").first.is_visible():
                    return True
            except Exception:
                pass
        page.wait_for_timeout(400)
    return False


# ===================================================== CLICK + OBSERVE =======
def _click_and_observe(page: Page, link) -> _Outcome:
    """Click an attachment link and work out whether it downloaded, opened a tab or navigated."""
    ctx = page.context
    st = {"download": None, "popup": None, "responses": []}
    url_before = page.url

    def on_download(d):
        if st["download"] is None:
            st["download"] = d

    def on_popup(p):
        if st["popup"] is None:
            st["popup"] = p
            p.on("download", on_download)       # a popup may itself trigger the download

    def on_response(r):
        try:
            if "pdf" in (r.headers.get("content-type") or "").lower():
                st["responses"].append(r)
        except Exception:
            pass

    page.on("download", on_download)
    ctx.on("page", on_popup)
    ctx.on("response", on_response)
    try:
        link.scroll_into_view_if_needed(timeout=10000)
        link.click(timeout=20000)
        deadline = time.time() + CLICK_OBSERVE_TIMEOUT_S
        popup_at = nav_at = None
        while time.time() < deadline:
            if st["download"] is not None:
                break
            now = time.time()
            if st["popup"] is not None:
                popup_at = popup_at or now
                if now - popup_at > POPUP_GRACE_S:
                    break
            elif not page.is_closed() and page.url != url_before:
                nav_at = nav_at or now
                if now - nav_at > NAV_GRACE_S:
                    break
            page.wait_for_timeout(250)

        if st["download"] is not None:
            return _Outcome("download", st["download"], None, st["responses"])
        if st["popup"] is not None and not st["popup"].is_closed():
            return _Outcome("popup", None, st["popup"], st["responses"])
        if not page.is_closed() and page.url != url_before:
            return _Outcome("navigated", None, page, st["responses"])
        return _Outcome("none")
    finally:
        for target, ev, fn in ((page, "download", on_download), (ctx, "page", on_popup),
                               (ctx, "response", on_response)):
            try:
                target.remove_listener(ev, fn)
            except Exception:
                pass


# ===================================================== PDF VIEWER SAVING =====
def _wait_viewer_ready(viewer: Page, timeout_s: float = 20) -> None:
    end = time.time() + timeout_s
    while time.time() < end:
        if viewer.is_closed():
            raise RuntimeError("PDF tab was closed unexpectedly")
        if viewer.url and viewer.url != "about:blank":
            break
        viewer.wait_for_timeout(300)
    else:
        raise RuntimeError("PDF viewer never loaded (blank tab)")
    try:
        viewer.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception:
        pass
    viewer.wait_for_timeout(1500)          # let the viewer toolbar render


def _find_viewer_button(viewer: Page, timeout_s: float):
    end = time.time() + timeout_s
    while time.time() < end:
        for f in _frames(viewer):
            for sel in _VIEWER_BUTTON_SELECTORS:     # CSS engine pierces open shadow roots
                try:
                    loc = f.locator(sel)
                    for i in range(min(loc.count(), 3)):
                        if loc.nth(i).is_visible():
                            return loc.nth(i)
                except Exception:
                    continue
        viewer.wait_for_timeout(500)
    return None


def _viewer_button_download(viewer: Page, tmp: Path) -> None:
    viewer.bring_to_front()
    btn = _find_viewer_button(viewer, VIEWER_BUTTON_TIMEOUT_S)
    with viewer.expect_download(timeout=BUTTON_DOWNLOAD_TIMEOUT_MS) as info:
        if btn is not None:
            btn.click(timeout=8000)
        else:                                          # controlled fallback: walk shadow DOM in JS
            clicked = False
            for f in _frames(viewer):
                try:
                    if f.evaluate(_JS_DEEP_CLICK):
                        clicked = True
                        break
                except Exception:
                    continue
            if not clicked:
                raise RuntimeError("download button not found in the PDF viewer toolbar")
    dl = info.value
    err = dl.failure()
    if err:
        raise RuntimeError(f"viewer download failed: {err}")
    dl.save_as(tmp)


def _network_download(viewer: Page, responses: list, tmp: Path) -> None:
    """Get the PDF bytes from the response the viewer loaded, or re-request with session cookies."""
    errors = []
    ordered = sorted(responses, key=lambda r: r.url != viewer.url)   # exact-URL match first
    for r in ordered:
        try:
            body = r.body()
            if body:
                tmp.write_bytes(body)
                return
        except Exception as e:
            errors.append(_short(e, 80))
    url = viewer.url
    if not url.lower().startswith("http"):
        raise RuntimeError(f"cannot fetch PDF from URL {url!r} ({'; '.join(errors)})")
    resp = viewer.context.request.get(url, timeout=60000)
    if not resp.ok:
        raise RuntimeError(f"re-request of PDF failed: HTTP {resp.status}")
    tmp.write_bytes(resp.body())


def _save_viewer_content(viewer: Page, responses: list, tmp: Path, ext: str) -> str:
    """Try each strategy in PDF_STRATEGY until one yields a valid file. Returns the method used."""
    errors = []
    for strategy in PDF_STRATEGY:
        try:
            if strategy == "button":
                if _BUTTON_STATS["fail"] >= 2 and _BUTTON_STATS["ok"] == 0:
                    errors.append("button: skipped (not usable in this browser)")
                    continue
                try:
                    _viewer_button_download(viewer, tmp)
                    _validate_file(tmp, ext)
                except Exception:
                    _BUTTON_STATS["fail"] += 1
                    raise
                _BUTTON_STATS["ok"] += 1
                return "PDF viewer download button"
            if strategy == "network":
                _network_download(viewer, responses, tmp)
                _validate_file(tmp, ext)
                return "network capture"
        except Exception as e:
            errors.append(f"{strategy}: {_short(e, 110)}")
            _unlink(tmp)
    raise RuntimeError("could not save viewer content -> " + " | ".join(errors))


# ============================================================ PER-FILE =======
def _finalize(tmp: Path, dest_dir: Path, name: str, written: set, event_folder: Path):
    """Validate tmp, move it to its final unique name. Returns (final_path, reused_existing)."""
    name = sanitize_name(name)
    final = dest_dir / name
    _assert_inside(final, event_folder)
    _validate_file(tmp, Path(name).suffix)
    if final.exists():
        same = (str(final).lower() not in written and _is_valid_file(final)
                and final.stat().st_size == tmp.stat().st_size)
        if same:                                   # identical file from an earlier run
            _unlink(tmp)
            return final, True
        final = _unique_path(final)                # never overwrite
    os.replace(tmp, final)
    _validate_file(final, final.suffix)
    written.add(str(final).lower())
    return final, False


def _close_stray_tabs(page: Page, initial_pages: list) -> None:
    for p in list(page.context.pages):
        if p not in initial_pages and not p.is_closed():
            try:
                p.close()
            except Exception:
                pass


def _restore(page: Page, initial_pages: list, outcome: Optional[_Outcome]) -> None:
    """Close PDF tabs / go back from a same-tab PDF so the modal can be re-acquired."""
    try:
        _close_stray_tabs(page, initial_pages)
        if outcome is not None and outcome.kind == "navigated" and not page.is_closed():
            try:
                page.go_back(wait_until="domcontentloaded", timeout=30000)
            except Exception:
                pass
        if not page.is_closed():
            page.bring_to_front()
    except Exception:
        pass


def _attempt(page: Page, att: Attachment, written: set, event_folder: Path, initial_pages: list):
    tmp = att.dest_dir / f".dl-{uuid.uuid4().hex[:8]}.part"
    _assert_inside(tmp, event_folder)
    outcome = None
    try:
        scope = _ensure_modal(page)
        link = _locate_link(scope, att)
        outcome = _click_and_observe(page, link)

        if outcome.kind == "download":                       # XLSX / DOCX / forced downloads
            dl = outcome.download
            err = dl.failure()
            if err:
                raise RuntimeError(f"browser download failed: {err}")
            dl.save_as(tmp)
            sug = sanitize_name(dl.suggested_filename or "")
            if att.is_event_details:
                name = att.target_name
            elif att.ext == ".pdf" and Path(sug).suffix.lower() == ".pdf":
                name = att.target_name       # server-suggested PDF names are often generic IDs
            elif Path(sug).suffix:
                name = sug
            else:
                name = att.target_name
            method = "direct download"
        elif outcome.kind in ("popup", "navigated"):         # PDF viewer (new tab or same tab)
            viewer = outcome.viewer
            _wait_viewer_ready(viewer)
            method = _save_viewer_content(viewer, outcome.responses, tmp, Path(att.target_name).suffix)
            name = att.target_name
        else:
            raise RuntimeError("click produced no download, new tab or navigation")

        final, reused = _finalize(tmp, att.dest_dir, name, written, event_folder)
        return final, reused, method
    finally:
        _unlink(tmp)
        _restore(page, initial_pages, outcome)


# ============================================================ PUBLIC API =====
def download_bid_package(page: Page, event_id, close_date,
                         download_root=DEFAULT_DOWNLOAD_ROOT) -> BidPackageResult:
    """
    Download every attachment of the currently open event's Bid Package.

    Precondition : `page` is on the Event Details page (the 'View Bid Package' control is visible).
    Postcondition: PDF tabs are closed, the modal is closed and `page` is back on Event Details.
                   (The Event Details page's own Back button is NOT clicked.)
    Never raises for portal problems; inspect the returned BidPackageResult.
    """
    eid = normalize_event_id(event_id)
    _log("=" * 50)
    _log("MTA BID PACKAGE DOWNLOADER")
    _log("=" * 50)

    try:
        cd = normalize_close_date(close_date)
    except ValueError as e:
        res = BidPackageResult(event_id=eid, close_date=str(close_date))
        res.warnings.append(str(e))
        _log(f"\nEvent ID: {eid}\nERROR: {e}\nOverall Status: FAILED\n" + "=" * 50)
        return res

    res = BidPackageResult(event_id=eid, close_date=cd)
    _log(f"\nEvent ID: {eid}")
    _log(f"Closing Date: {cd}\n")

    base = sanitize_name(f"{cd}-{eid}")
    event_folder = Path(download_root) / base
    forms_folder = event_folder / sanitize_name(f"{base}-FORMS")
    forms_existed = forms_folder.exists()
    try:
        event_folder.mkdir(parents=True, exist_ok=True)
        forms_folder.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        res.warnings.append(f"cannot create folders: {e}")
        _log(f"ERROR: cannot create folders: {e}\nOverall Status: FAILED\n" + "=" * 50)
        return res
    res.event_folder, res.forms_folder = str(event_folder), str(forms_folder)

    initial_pages = list(page.context.pages)
    written: set = set()
    attachments: list = []

    try:
        try:
            scope = _ensure_modal(page)
            attachments = _collect_attachments(page, scope, event_folder, forms_folder)
            res.event_details_count = sum(
                1 for att in attachments if att.is_event_details
            )
        except NoBidPackageControl as e:
            res.status = "NO ATTACHMENTS"
            res.warnings.append(str(e))
            _log(f"No Bid Package found: {e}")
        except Exception as e:
            res.status = "FAILED"
            res.warnings.append(f"could not open/read Bid Package: {_short(e)}")
            _log(f"ERROR: could not open/read Bid Package: {_short(e)}")

        total = len(attachments)
        res.total_attachments = total
        if total == 0 and res.status == "FAILED" and not res.warnings:
            res.status = "NO ATTACHMENTS"

        for att in attachments:
            _log(f"[{att.index}/{total}] {att.filename}")
            _log(f"      Type: {att.file_type}")
            _log(f"      Destination: {att.dest_label}")
            ok, err, final, reused, method = False, "", None, False, ""

            if page.is_closed():
                err = "browser page was closed"
            else:
                pre = att.dest_dir / att.target_name
                if str(pre).lower() not in written and _is_valid_file(pre):
                    ok, final, reused, method = True, pre, True, "existing verified file"
                else:
                    for attempt in range(1, MAX_RETRIES + 2):
                        try:
                            final, reused, method = _attempt(page, att, written, event_folder, initial_pages)
                            ok = True
                            break
                        except Exception as e:
                            err = _short(e)
                            _log(f"      Attempt {attempt}/{MAX_RETRIES + 1} failed: {err}")
                            if page.is_closed():
                                break
                            page.wait_for_timeout(1500)

            if ok:
                res.successful_count += 1
                res.downloaded_files.append(final.name)
                if reused:
                    res.reused_files.append(final.name)
                if att.is_event_details:
                    res.event_details_downloaded = True
                if final.name != att.filename:
                    _log(f"      Saved as: {final.name}")
                _log(f"      Status: SUCCESS ({'reused existing file' if reused else method})")
            else:
                res.failed_count += 1
                res.failed_files.append(att.filename)
                key = att.filename if att.filename not in res.errors else f"{att.filename} #{att.index}"
                res.errors[key] = err
                _log(f"      Status: FAILED ({err})")
            _log()
    finally:
        _finish(page, initial_pages, res)

    if res.total_attachments and res.failed_count == 0:
        res.status = "SUCCESS"
    elif res.successful_count and res.failed_count:
        res.status = "PARTIAL SUCCESS"
    elif res.total_attachments and res.successful_count == 0:
        res.status = "FAILED"
    _print_summary(res, attachments, forms_existed)
    return res


def _finish(page: Page, initial_pages: list, res: BidPackageResult) -> None:
    """Leave the browser on the Event Details page with all PDF tabs and the modal closed."""
    if page.is_closed():
        res.warnings.append("page closed before the modal could be closed")
        return
    try:
        _close_stray_tabs(page, initial_pages)
        page.bring_to_front()
        res.modal_closed = _close_modal(page)
        if not res.modal_closed:
            res.warnings.append("View Bid Package modal could not be closed")
        elif not _wait_event_page(page):
            res.warnings.append("Event Details page not confirmed after closing the modal")
    except Exception as e:
        res.warnings.append(f"cleanup error: {_short(e)}")


def _print_summary(res: BidPackageResult, attachments: list, forms_existed: bool) -> None:
    ed = [a for a in attachments if a.is_event_details]
    if not ed:
        ed_state = "Not found in package"
    elif res.event_details_downloaded:
        ed_state = "Downloaded"
    else:
        ed_state = "FAILED"
    _log("=" * 50)
    _log("DOWNLOAD SUMMARY")
    _log("=" * 50)
    _log(f"\nTotal Attachments : {res.total_attachments}")
    _log(f"Successful        : {res.successful_count}")
    _log(f"Failed            : {res.failed_count}")
    _log(f"\nEvent Details     : {ed_state}")
    _log(f"Event Details Count: {res.event_details_count}")
    _log(f"Forms Folder      : {'Already existed (reused)' if forms_existed else 'Created'}")
    if res.reused_files:
        _log(f"Reused (verified) : {len(res.reused_files)}")
    if res.failed_files:
        _log("\nFailed Files:")
        for n in res.failed_files:
            _log(f"- {n}")
    for w in res.warnings:
        _log(f"WARNING: {w}")
    _log(f"\nOverall Status: {res.status}")
    _log("=" * 50)
