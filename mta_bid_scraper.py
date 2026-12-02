"""
MTA Supplier Portal -> Bidding Opportunities -> new events (yesterday + today)
 - skips Event IDs already present in 'Daily-Events' or 'CURRENT 2026 EVENTS'
 - hands every event's Bid Package to bid_package_downloader.download_bid_package()
 - then hands the Event Details page to daily_write.process_event_details()
   (line items, comments, line attachments and ALL Google Sheets writing live there)

Setup (once):
  pip install playwright gspread
  playwright install chromium
  Put your Google service-account key at ./service_account.json and share the
  spreadsheet with that service account's email (Editor).

Run:
  python mta_bid_scraper.py            # real run
  python mta_bid_scraper.py --dry-run  # list new events only, no downloads/writes

You log in manually in the browser window (keeps MFA/admin-selection working);
the session is saved in ./mta_profile so later runs may not need a login.

NOTE: folder creation / bid package downloading lives in bid_package_downloader.py;
      event-detail extraction, line attachments and sheet writing live in daily_write.py.
      This file only READS the sheet (to skip known Event IDs); it never writes to it.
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
            ids = {x[col].strip().lstrip("'").zfill(10) for x in rows[r + 1:]
                   if len(x) > col and x[col].strip()}
            return ids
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


def load_all_rows(page, tab):
    """Open a tab (Invited/Public), scroll the grid until all rows are loaded."""
    s = scope(page, "Bidding Event Information")
    s.get_by_text(tab, exact=True).first.click()
    page.wait_for_timeout(2000)
    seen, stable = {}, 0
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
        stable = stable + 1 if len(seen) == getattr(load_all_rows, "_last", -1) else 0
        load_all_rows._last = len(seen)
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
    s, _ = load_all_rows(page, tab)
    row = s.locator("tr").filter(has_text=event_id).first
    row.locator("td").last.click()                    # chevron in 'Event Details' column
    scope(page, "Bidding Event Information")
    page.wait_for_timeout(1500)

    # 1) bid package: ALL folder creation + downloading is done by the downloader module.
    #    It leaves the browser on this Event Details page (modal closed).
    download_result = download_bid_package(
        page=page,
        event_id=event_id,
        close_date=close_date,
    )

    # 2) Event Details: metadata, lines, comments, line attachments, Google Sheets write.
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
    return {"download": download_result, "audit": audit}


def main():
    gc = gspread.service_account(filename=SERVICE_ACCOUNT_JSON)
    sh = gc.open_by_key(SHEET_ID)
    ws_up, ws_chk = sh.worksheet(UPDATE_TAB), sh.worksheet(CHECK_TAB)
    known = sheet_ids(ws_up) | sheet_ids(ws_chk)
    print(f"{len(known)} event IDs already in the sheet")

    # --- Date selection ---
    if "--date" in sys.argv:
        date_index = sys.argv.index("--date") + 1
        selected_date = dt.datetime.strptime(sys.argv[date_index], "%m/%d/%Y").date()
        wanted = {selected_date.strftime("%m/%d/%Y")}
    else:
        today = dt.date.today()
        wanted = {
            today.strftime("%m/%d/%Y"),
            (today - dt.timedelta(days=1)).strftime("%m/%d/%Y"),
        }


    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE_DIR), headless=False, accept_downloads=True)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto(LANDING_URL)
        input("Log in in the browser (finish MFA / admin selection), "
              "wait for the home tiles, then press ENTER here... ")

        scope(page, "Bidding Opportunities").get_by_text("Bidding Opportunities").first.click()
        scope(page, "Bidding Event Information")

        new = []
        for tab in ("Invited Events", "Public Events"):
            _, seen = load_all_rows(page, tab)
            for eid, txt in seen.items():
                g = parse_grid_text(txt)
                if g["start"] in wanted and eid not in known:
                    g["tab"] = tab
                    new.append(g)
                    known.add(eid)
        print(f"{len(new)} new event(s) started on {sorted(wanted)}")
        for g in new:
            print("  -", g["id"], g["start"], g["tab"])
        if DRY_RUN:
            return

        for g in new:
            print("Processing", g["id"])
            try:
                info = scrape_event(page, g)
            except Exception as e:
                print("  ! failed:", e)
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
