"""
MTA Supplier Portal -> Bidding Opportunities -> specific events by Event ID
 - you pass the Event IDs on the command line; start date is IGNORED
 - each ID is searched ONE AT A TIME in 'Invited Events', then 'Public Events'
 - every event's Bid Package goes to bid_package_downloader.download_bid_package()
 - then the Event Details page goes to daily_write.process_event_details()
   (line items, comments, line attachments and ALL Google Sheets writing live there)

Run:
  python mta_new_events_scraper.py --events [0000571919,0000571946]
  python mta_new_events_scraper.py --events 0000571919,0000571946
  python mta_new_events_scraper.py --events 0000571919 0000571946
  python mta_new_events_scraper.py --events 0000571919 --force     # re-process even if already in the sheet
  python mta_new_events_scraper.py --events 0000571919 --dry-run   # only locate the events, no downloads/writes

You log in manually in the browser window (keeps MFA/admin-selection working);
the session is saved in ./mta_profile so later runs may not need a login.

Needs in the same folder: bid_package_downloader.py, daily_write.py, service_account.json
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
FORCE = "--force" in sys.argv
TABS = ("Invited Events", "Public Events")
# ----------------------------------------

DATE_RE = re.compile(r"\d{2}/\d{2}/\d{4}")
TIME_RE = re.compile(r"\d{1,2}:\d{2} [AP]M")
ID_RE = re.compile(r"\b\d{10}\b")


# ---------- command-line parsing ----------
def parse_event_ids(argv):
    """Accepts: --events [A,B]   --events A,B   --events A B   --events "[A, B]"
    Returns a de-duplicated, order-preserving list of 10-digit IDs."""
    if "--events" not in argv:
        sys.exit('Usage: python mta_new_events_scraper.py --events [0000571919,0000571946]')
    i = argv.index("--events") + 1
    chunks = []
    while i < len(argv) and not argv[i].startswith("--"):
        chunks.append(argv[i])
        i += 1
    raw = " ".join(chunks)
    ids = []
    for token in re.split(r"[\s,\[\]\"']+", raw):
        if not token:
            continue
        digits = re.sub(r"\D", "", token)
        if not digits:
            continue
        digits = digits.zfill(10)
        if len(digits) != 10:
            sys.exit(f"Invalid Event ID: {token!r} (expected 10 digits)")
        if digits not in ids:
            ids.append(digits)
    if not ids:
        sys.exit("No Event IDs found after --events")
    return ids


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


def load_all_rows(page, tab):
    """Open a tab (Invited/Public), scroll the grid until all rows are loaded."""
    s = scope(page, "Bidding Event Information")
    s.get_by_text(tab, exact=True).first.click()
    page.wait_for_timeout(2000)
    seen, last, stable = {}, -1, 0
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


def find_event(page, event_id):
    """Look for ONE event ID, Invited tab first, then Public tab.
    Returns the grid dict (with 'tab') or None. Start date is irrelevant."""
    for tab in TABS:
        _, seen = load_all_rows(page, tab)
        if event_id in seen:
            g = parse_grid_text(seen[event_id])
            g["tab"] = tab
            return g
    return None


def scrape_event(page, g):
    """Open the event, download its bid package, then process the Event Details page."""
    event_id, tab, close_date = g["id"], g["tab"], g["end"]
    s, _ = load_all_rows(page, tab)
    row = s.locator("tr").filter(has_text=event_id).first
    row.scroll_into_view_if_needed()
    row.locator("td").last.click()                    # chevron in 'Event Details' column
    scope(page, "Bidding Event Information")
    page.wait_for_timeout(1500)

    # 1) bid package (leaves the browser on this Event Details page, modal closed)
    download_result = download_bid_package(
        page=page,
        event_id=event_id,
        close_date=close_date,
    )

    # 2) Event Details: metadata, lines, comments, line attachments, Google Sheets write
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
    event_ids = parse_event_ids(sys.argv)
    print(f"{len(event_ids)} event(s) requested: {', '.join(event_ids)}")

    gc = gspread.service_account(filename=SERVICE_ACCOUNT_JSON)
    sh = gc.open_by_key(SHEET_ID)
    known = sheet_ids(sh.worksheet(UPDATE_TAB)) | sheet_ids(sh.worksheet(CHECK_TAB))
    print(f"{len(known)} event IDs already in the sheet")

    summary = {"done": [], "skipped": [], "not_found": [], "failed": []}

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE_DIR), headless=False, accept_downloads=True)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto(LANDING_URL)
        input("Log in in the browser (finish MFA / admin selection), "
              "wait for the home tiles, then press ENTER here... ")

        scope(page, "Bidding Opportunities").get_by_text("Bidding Opportunities").first.click()
        scope(page, "Bidding Event Information")

        # ONE EVENT AT A TIME
        for eid in event_ids:
            print(f"\n=== {eid} ===")
            if eid in known and not FORCE:
                print("  already in the sheet - skipped (use --force to re-process)")
                summary["skipped"].append(eid)
                continue
            try:
                g = find_event(page, eid)
                if not g:
                    print("  ! not found in Invited Events or Public Events")
                    summary["not_found"].append(eid)
                    continue
                print(f"  found in {g['tab']}: start {g['start']}, end {g['end']}")
                if DRY_RUN:
                    continue
                info = scrape_event(page, g)
            except Exception as e:
                print("  ! failed:", e)
                summary["failed"].append(eid)
                # try to get back to the grid so the next ID can still run
                try:
                    page.get_by_role("button", name="Back").first.click(timeout=3000)
                    page.wait_for_timeout(2000)
                except Exception:
                    pass
                continue

            a = info["audit"]
            print(f"  -> {a['status']}: {a['processed_lines']}/{a['total_lines']} lines, "
                  f"{a['attachments_downloaded']}/{a['attachments_found']} line attachments, "
                  f"sheet updated: {a['google_sheet_updated']}")
            for f in a["failed_lines"]:
                print(f"     line {f['line']} failed: {f['reason']}")
            summary["done"].append(eid)
            known.add(eid)

        ctx.close()

    print("\n---------- SUMMARY ----------")
    for k, v in summary.items():
        print(f"{k:10}: {len(v)} {v if v else ''}")
    print("Done.")


if __name__ == "__main__":
    main()
