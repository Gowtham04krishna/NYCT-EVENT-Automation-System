# MTA Bid Package & Event Audit Automation

Automate the collection of bidding-event information and bid documents from the **MTA Supplier Portal**. The tool uses Playwright to navigate the portal, downloads bid-package files and line-item attachments, and records event and line-item audit data in Google Sheets.

## Project description

This Python automation project streamlines repetitive work in the MTA Supplier Portal by combining browser automation, document downloading, and Google Sheets reporting.

It supports three event-discovery workflows:

- **Date-based discovery:** finds events whose start date is today or yesterday, or on a date supplied by the user.
- **Specific Event IDs:** processes only the Event IDs supplied on the command line.
- **New-event discovery:** processes events listed under the portal's **New** dashboard status.

For each selected event, the automation opens the Event Details page, downloads the bid package, extracts event and line-item information, checks each line's Comments and Attachments popup, downloads available line attachments, and writes audit rows to the configured Google Sheet.

## Key features

- Automates the MTA Supplier Portal using Playwright.
- Supports manual portal login and MFA in a visible Chromium browser.
- Uses a persistent browser profile (`mta_profile`) to retain the browser session between runs.
- Discovers events by date, by explicit Event ID, or from the portal's **New** status list.
- Checks existing Event IDs in Google Sheets to avoid processing known events by default.
- Downloads bid-package attachments, including files opened in a browser PDF viewer.
- Downloads line-level attachments and captures comments from each line's Comments and Attachments popup.
- Organizes downloaded files into event-specific folders.
- Validates downloaded files and avoids overwriting existing files.
- Writes event/line audit information to Google Sheets and skips duplicate Event ID + line-number pairs.
- Provides dry-run modes for discovery without downloading files or writing audit data.

## Project structure

```text
project/
├── mta_bid_scraper.py              # Today/yesterday or specified-date workflow
├── mta_defined_events_scraper.py   # Process explicitly supplied Event IDs
├── mta_new_events_scraper.py       # Process events under the portal's New status
├── bid_package_downloader.py       # Bid-package attachment download engine
├── daily_write.py                  # Event/line extraction, attachments and Sheets audit
├── service_account.json            # Google service-account key (DO NOT COMMIT)
├── mta_profile/                    # Persistent browser session (DO NOT COMMIT)
└── downloads/                      # Downloaded event documents (DO NOT COMMIT)
```

### Module responsibilities

| File | Responsibility |
|---|---|
| `mta_bid_scraper.py` | Finds events based on start date (default: today and yesterday; optional specific date), skips known Event IDs, and coordinates event processing. |
| `mta_defined_events_scraper.py` | Accepts one or more Event IDs and searches the Invited Events and Public Events tabs for each ID. |
| `mta_new_events_scraper.py` | Opens the portal's New status list and processes events from Invited Events and Public Events. |
| `bid_package_downloader.py` | Handles bid-package attachment discovery, download strategies, validation, folder creation, and safe file finalization. |
| `daily_write.py` | Extracts event metadata and line items, reads comments, downloads line attachments, and writes audit rows to Google Sheets. |

## Requirements

- Python 3.9+ (use a Python version supported by your installed Playwright and gspread releases).
- Google Chrome/Chromium support through Playwright.
- Access to the MTA Supplier Portal.
- A Google Cloud service account with access to the target Google Sheet.
- Internet access.

## Installation

1. Clone the repository:

   ```bash
   git clone https://github.com/<your-username>/<your-repository>.git
   cd <your-repository>
   ```

2. Create and activate a virtual environment:

   **Windows PowerShell**
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

   **macOS / Linux**
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

3. Install dependencies:

   ```bash
   python -m pip install --upgrade pip
   pip install playwright gspread
   ```

4. Install the Playwright Chromium browser:

   ```bash
   playwright install chromium
   ```

## Configuration

Before running the scripts, review the configuration sections near the top of the Python files.

### 1. Google Sheets authentication

1. Create a Google Cloud service account and enable the Google Sheets API.
2. Download its JSON key.
3. Save the key locally as `service_account.json` in the project directory, or update `SERVICE_ACCOUNT_JSON` in the scripts.
4. Share the target Google Sheet with the service account's email address and grant **Editor** access.

The scripts use the configured spreadsheet ID and worksheet names. Update these values in the scripts to point to your own spreadsheet:

- `SHEET_ID`
- `UPDATE_TAB` (default: `Daily-Events`)
- `CHECK_TAB` (default: `CURRENT 2026 EVENTS`, used by the event-discovery scripts)

Do not publish service-account credentials, private spreadsheet identifiers, or other organization-specific configuration in a public repository.

### 2. Portal login

The scripts open a visible Chromium browser and wait for you to log in manually. Complete any MFA or administrative selection steps in the browser, then return to the terminal and press **Enter** when prompted.

The browser profile is stored in `mta_profile` by default. It may preserve the login session for later runs. Treat this directory as sensitive because it can contain authenticated session data.

### 3. Download location

`bid_package_downloader.py` defines `DEFAULT_DOWNLOAD_ROOT`. Change it to a folder on your computer where the downloaded bid packages and line attachments should be stored.

The downloader creates an event folder using the closing date and Event ID, with a separate `-FORMS` subfolder for other attachments. The exact folder structure is:

```text
downloads/
└── MM-DD-YYYY-<EVENT_ID>/
    ├── <Event Details attachment>
    └── MM-DD-YYYY-<EVENT_ID>-FORMS/
        └── <other bid-package and line attachments>
```

## Usage

Run commands from the project directory with the virtual environment activated.

### 1. Date-based event scraper

Process events that started today or yesterday:

```bash
python mta_bid_scraper.py
```

List matching events without downloading files or writing to Google Sheets:

```bash
python mta_bid_scraper.py --dry-run
```

Process events for a specific date (format: `MM/DD/YYYY`):

```bash
python mta_bid_scraper.py --date 12/01/2026
```

### 2. Process specific Event IDs

You can pass Event IDs as a comma-separated list, a space-separated list, or a bracketed list:

```bash
python mta_defined_events_scraper.py --events 0000571919,0000571946
```

```bash
python mta_defined_events_scraper.py --events 0000571919 0000571946
```

```bash
python mta_defined_events_scraper.py --events [0000571919,0000571946]
```

Locate the requested events without downloading or writing:

```bash
python mta_defined_events_scraper.py --events 0000571919,0000571946 --dry-run
```

Reprocess Event IDs even if they are already present in the configured Google Sheets tabs:

```bash
python mta_defined_events_scraper.py --events 0000571919 --force
```

Event IDs are normalized to 10 digits, preserving leading zeros. Each ID is searched in **Invited Events** first and then **Public Events**.

### 3. Process events under the portal's New status

Process events listed under **Bidding Opportunities → New**:

```bash
python mta_new_events_scraper.py
```

List events without downloading files or writing audit data:

```bash
python mta_new_events_scraper.py --dry-run
```

Include events whose IDs are already present in the configured Google Sheets tabs:

```bash
python mta_new_events_scraper.py --include-known
```

## Google Sheets audit data

`daily_write.py` is the module responsible for writing audit information. It extracts event metadata and line-item details, then appends rows to the `Daily-Events` worksheet.

The configured audit columns are:

- Status
- Assigned To
- Open Date
- Closing date
- Close Time
- EVENT ID
- EVENT Line No.
- Has Attachments
- Item Description
- Quantity
- UOM
- COMMENTS

The script checks existing Event ID and line-number combinations to avoid duplicate rows. By default, `WRITE_PARTIAL = False`: if a line cannot be processed, the event's rows are not written as a partial set, allowing the event to be retried on a later run.

## Reliability and download handling

The downloader is designed to handle different portal/browser behaviors:

- A file may download directly, open in a new tab, or navigate the current tab.
- PDF files may be saved through the browser PDF viewer or retrieved through the authenticated network response strategy.
- Attachments are collected from the portal table before individual download attempts.
- Downloaded files are written to temporary names, validated, and then finalized.
- Existing files are not overwritten; valid existing files can be reused.
- Retry settings and download timeouts are configurable in `bid_package_downloader.py` and `daily_write.py`.

## Important security notes before publishing

This project interacts with an authenticated supplier portal and a private Google Sheet. Before making the repository public:

- Add `service_account.json` to `.gitignore` and ensure it is not already tracked.
- Add `mta_profile/` to `.gitignore`.
- Add your download/output directory (for example, `downloads/`) to `.gitignore`.
- Remove or externalize private spreadsheet IDs, internal names, and organization-specific values from the source code.
- Review the scripts for credentials, tokens, private URLs, personal data, and other sensitive information.
- If a credential was ever committed, revoke/rotate it; deleting it in a later commit does not remove it from Git history.

Suggested `.gitignore`:

```gitignore
# Secrets and credentials
service_account.json
*.json

# Authenticated browser state
mta_profile/
playwright/.auth/

# Downloaded files and generated output
downloads/
output/
*.pdf
*.xlsx
*.docx

# Python
__pycache__/
*.py[cod]
.venv/
venv/
.env
```

If the project needs non-secret JSON files, remove the broad `*.json` rule and ignore only the actual credential file.

## Notes

- Portal page layouts and labels may change; selectors may need maintenance if the MTA Supplier Portal is updated.
- A successful browser login does not guarantee every event or attachment is available; check the terminal summary and Google Sheets audit output.
- Run with `--dry-run` first when testing a new environment or configuration.
- Use this automation only with authorized portal and spreadsheet access, and in accordance with applicable organizational policies.

## License

Choose and add a license before distributing or accepting contributions. Until a license is added, others do not automatically have permission to reuse, modify, or distribute the code.
