# TimeNova Timecard Tools

A small collection of Python utilities for exporting NovaTime timesheets and checking exported CSV files for hour discrepancies.

## Tools

| File | Purpose | Output / behavior |
| --- | --- | --- |
| `timecard.py` | Log in to NovaTime with Playwright, capture the timesheet API response, and export the current timesheet | Creates a dated folder under `timeCard/` with JSON, CSV, and a screenshot |
| `fetch_historical_timesheet.py` | Log in and request a configured historical timesheet API URL | Writes `historical_timesheet.json` and `historical_timesheet.csv` in the working directory |
| `timeCardChecker.py` | Watch CSV files under `timeCard/` and compare daily hours with total hours | Appends mismatches to `timeCard/discrepancy_log.csv` |
| `timecard_previous.py` | Earlier interactive/browser-driven exporter retained for reference | Legacy workflow; not the recommended entry point |

## Requirements

- Python 3.9 or newer
- Chromium installed for Playwright
- A valid NovaTime account and access to the relevant timesheet pages

Install dependencies:

```bash
python -m pip install -r requirements.txt
python -m playwright install chromium
```

## Configuration

Copy `.env.example` to `.env` and fill in your own values:

```dotenv
NOVATIME_USERNAME=your_username
NOVATIME_PASSWORD=your_password
LOGIN_URL=https://online7.timeanywhere.com/novatime/ewsfunctionkey.aspx?CID=your_company_id
TIMESHEET_SELECTOR=your_timesheet_selector
API_PREFIX=https://online7.timeanywhere.com/novatimeservicesV2/api/your_company_id/timesheetdetail
HISTORICAL_TIMESHEET_API_URL=https://online7.timeanywhere.com/novatimeservicesV2/api/your_company_id/timesheetdetail?your_date_range_parameters
INITIAL_SCAN=false
```

The historical API URL can contain account-specific identifiers and date ranges. Keep the real value in your local `.env`; do not commit it. The historical exporter stops with a configuration message if the variable is missing.

## Run the tools

Export the current timesheet:

```bash
python timecard.py
```

Fetch a configured historical period:

```bash
python fetch_historical_timesheet.py
```

Monitor CSV exports for discrepancies:

```bash
python timeCardChecker.py
```

The checker monitors the `timeCard/` folder. Set `INITIAL_SCAN=true` in `.env` to process existing CSV files at startup; otherwise it waits for new or modified CSV files.

## Important notes

- These scripts automate a third-party employee timekeeping site. Select only data you are authorized to access.
- The scripts save timesheet records locally. Treat the resulting JSON, CSV, and screenshots as confidential employment records.
- The discrepancy checker currently compares the text values of the daily-hours and total-hours columns. It is a simple flagging aid, not a payroll calculation or authoritative timekeeping system.
- Email, Slack, and Discord notification flags are detected when their environment variables are set, but the current checker only prints placeholder messages; it does not send notifications.
- NovaTime page selectors and API formats may change. Test against a small, authorized date range before relying on the output.

## Repository hygiene

The `.gitignore` excludes local environment files, Python caches, and generated timecard output. Never commit a real password, account-specific API URL, or exported employee time data.
