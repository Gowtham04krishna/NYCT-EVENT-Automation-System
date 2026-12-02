"""
MTA Supplier Portal -> Bidding Opportunities -> "New" (left dashboard) -> ALL events
 - ignores dates: every event listed under New is processed
 - works through the "Invited Events" tab first, then the "Public Events" tab
 - skips Event IDs already present in 'Daily-Events' or 'CURRENT 2026 EVENTS'
   (use --include-known to process those too)
 - if an "OK" popup appears on the Bidding Opportunities page (e.g. after clicking
   an event), it is dismissed and the normal process continues
 - hands every event's Bid Package to bid_package_downloader.download_bid_package()
 - then hands the Event Details page to daily_write.process_event_details()

Run:
  python mta_new_events_scraper.py                  # real run
  python mta_new_events_scraper.py --dry-run        # list events only, no downloads/writes
  python mta_new_events_scraper.py --include-known  # don't skip IDs already in the sheet
"""
import re
import sys
import datetime as dt
from pathlib import Path

import gspread
from playwright.sync_api import sync_playwright

from bid_package_downloader import download_bid_package
from daily_write import process_event_details

# ---------------- CONFIG ----------------
SHEET_ID = 
UPDATE_TAB = "Daily-Events"
CHECK_TAB = "CURRENT 2026 EVENTS"
SERVICE_ACCOUNT_JSON = "service_account.json"
LANDING_URL = "https://www.mymta.info/psc/VENDOR/SUPPLIER/SUPP/c/NUIFRAMEWORK.PTLANDINGPAGE.GBL"
AGENT_NAME = ""            # fills the 'Assigned To' column, e.g. "PARVATHY"
PROFILE_DIR = Path("mta_profile")
DRY_RUN = "--dry-run" in sys.argv
INCLUDE_KNOWN = "--include-known" in sys.argv
STATUS_FILTER = "New"      # left-dashboard entry to open
TABS = ("Invited Events", "Public Events")   # processed in this order
# ----------------------------------------

DATE_RE = re.compile(r"\d{2}/\d{2}/\d{4}")
TIME_RE = re.compile(r"\d{1,2}:\d{2} [AP]M")
ID_RE = re.compile(r"\b\d{10}\b")


# ---------- Google Sheet helpers (read-only) ----------
def sheet_ids(ws):
    rows = ws.get_all_values()
    for r, row in enumerate(rows):
        clean = [c.strip() for c in row]
        if "EVENT ID" in clean:
            col = clean.index("EVENT ID")
            return {x[col].strip().lstrip("'").zfill(10) for x in rows[r + 1:]
                    if len(x) > col and x[col].strip()}
    return set()


# ---------- Portal helpers (PeopleSoft Fluid: content may be inside iframes) ----------
def scope(page, text, timeout=30000):
    """Return the page/frame that currently contains `text`."""
    end = dt.datetime.now() + dt.timedelta(milliseconds=timeout)
    while dt.datetime.now() < end:
        for f in [page] + page.frames:
            try:
                if f.get_by_text(text).first.is_visible():
                    return f
            except Exception:
                pass
        page.wait_for_timeout(500)
    raise TimeoutError(f"'{text}' not found")


def dismiss_popup(page, settle_ms=1500):
    """If an OK popup is showing (page or any iframe), click OK. Repeats in case
    several popups are stacked. Returns True if at least one was dismissed."""
    dismissed = False
    for _ in range(3):
        clicked = False
        for f in [page] + page.frames:
            for finder in (
                lambda fr: fr.get_by_role("button", name="OK", exact=True),
                lambda fr: fr.locator("input[type='button'][value='OK'], a:text-is('OK'), button:text-is('OK')"),
            ):
                try:
                    btn = finder(f).first
                    if btn.is_visible():
                        btn.click()
                        page.wait_for_timeout(settle_ms)
                        clicked = dismissed = True
                        break
                except Exception:
                    pass
            if clicked:
                break
        if not clicked:
            break
    if dismissed:
        print("  (popup dismissed with OK)")
    return dismissed


def click_status_filter(page, status):
    """Click an entry (e.g. 'New') in the left dashboard."""
    s = scope(page, "Bidding Event Information")
    # the left list item looks like  "New   0"  -> text is the label plus a count badge
    item = s.locator("li, a, div[role='button'], div[role='option'], div[role='listitem']") \
            .filter(has_text=re.compile(rf"^\s*{re.escape(status)}\s*\d+\s*$")).first
    try:
        item.click(timeout=5000)
    except Exception:
        # fallback: first exact text match (left panel comes first in the DOM)
        s.get_by_text(status, exact=True).first.click()
    page.wait_for_timeout(2000)
    dismiss_popup(page)


def open_new_tab_rows(page, tab):
    """Left dashboard -> New, then the Invited/Public tab, scroll until all rows are loaded.
    Returns (scope, {event_id: row_text})."""
    dismiss_popup(page)
    click_status_filter(page, STATUS_FILTER)
    s = scope(page, "Bidding Event Information")
    s.get_by_text(tab, exact=True).first.click()
    page.wait_for_timeout(2000)
    dismiss_popup(page)

    seen, stable, last = {}, 0, -1
    while stable < 3:
        rows = s.locator("tr").filter(has_text=ID_RE)
        n = rows.count()
        for i in range(n):
            txt = rows.nth(i).inner_text()
            m = ID_RE.search(txt)
            if m:
                seen[m.group()] = txt
        if n:
            rows.nth(n - 1).scroll_into_view_if_needed()
        page.wait_for_timeout(1000)
        stable = stable + 1 if len(seen) == last else 0
        last = len(seen)
    return s, seen


def parse_grid_text(txt):
    dates = DATE_RE.findall(txt)
    times = TIME_RE.findall(txt)
    return {
        "id": ID_RE.search(txt).group(),
        "start": dates[0] if dates else "",
        "end": dates[1] if len(dates) > 1 else "",
        "close_time": times[1] if len(times) > 1 else (times[0] if times else ""),
    }


def scrape_event(page, g):
    """Open the event, download its bid package, then process the Event Details page."""
    event_id, tab, close_date = g["id"], g["tab"], g["end"]
    s, _ = open_new_tab_rows(page, tab)
    row = s.locator("tr").filter(has_text=event_id).first
    row.locator("td").last.click()                    # chevron in 'Event Details' column
    page.wait_for_timeout(1500)
    dismiss_popup(page)                               # popup may appear here -> click OK, carry on
    scope(page, "Bidding Event Information")
    page.wait_for_timeout(1500)

    download_result = download_bid_package(
        page=page,
        event_id=event_id,
        close_date=close_date,
    )

    audit = process_event_details(
        page=page,
        event_id=event_id,
        close_date=close_date,
        download_result=download_result,
        grid_meta=g,
        assigned_to=AGENT_NAME,
    )

    page.get_by_role("button", name="Back").first.click()
    page.wait_for_timeout(2000)
    dismiss_popup(page)
    return {"download": download_result, "audit": audit}


def main():
    gc = gspread.service_account(filename=SERVICE_ACCOUNT_JSON)
    sh = gc.open_by_key(SHEET_ID)
    ws_up, ws_chk = sh.worksheet(UPDATE_TAB), sh.worksheet(CHECK_TAB)
    known = set() if INCLUDE_KNOWN else (sheet_ids(ws_up) | sheet_ids(ws_chk))
    print(f"{len(known)} event IDs already in the sheet" + (" (ignored)" if INCLUDE_KNOWN else ""))

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE_DIR), headless=False, accept_downloads=True)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto(LANDING_URL)
        input("Log in in the browser (finish MFA / admin selection), "
              "wait for the home tiles, then press ENTER here... ")

        scope(page, "Bidding Opportunities").get_by_text("Bidding Opportunities").first.click()
        scope(page, "Bidding Event Information")
        dismiss_popup(page)

        # collect every event under New: Invited first, then Public
        todo = []
        for tab in TABS:
            _, seen = open_new_tab_rows(page, tab)
            print(f"[{STATUS_FILTER} / {tab}] {len(seen)} event(s) listed")
            for eid, txt in seen.items():
                if eid in known:
                    continue
                g = parse_grid_text(txt)
                g["tab"] = tab
                todo.append(g)
                known.add(eid)

        print(f"{len(todo)} event(s) to process")
        for g in todo:
            print("  -", g["id"], g["start"], g["tab"])
        if DRY_RUN:
            return

        for g in todo:
            print("Processing", g["id"], f"({g['tab']})")
            try:
                info = scrape_event(page, g)
            except Exception as e:
                print("  ! failed:", e)
                # try to get back to a clean Bidding Opportunities page for the next event
                try:
                    dismiss_popup(page)
                except Exception:
                    pass
                continue
            a = info["audit"]
            print(f"  -> {a['status']}: {a['processed_lines']}/{a['total_lines']} lines, "
                  f"{a['attachments_downloaded']}/{a['attachments_found']} line attachments, "
                  f"sheet updated: {a['google_sheet_updated']}")
            for f in a["failed_lines"]:
                print(f"     line {f['line']} failed: {f['reason']}")
        ctx.close()
    print("Done.")


if __name__ == "__main__":
    main()
