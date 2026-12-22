# SmartLights Panel Status

Automatically downloads the daily **Abstract Report** from `smartlights.in` over plain HTTP (no Chrome/Selenium required), filters it for the post-5:00 PM snapshot across the configured regions, writes a formatted Excel report (`Abstract_Report_Filtered.xlsx`), and generates an email-ready HTML dashboard (`email_dashboard.html`).

## Setup

1. Install dependency:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\pip install -r requirements.txt
   ```
2. Configure credentials by copying `.env.example` to `.env`:
   ```powershell
   Copy-Item .env.example .env
   ```
   Edit `.env` and fill in `SMARTLIGHTS_USER` and `SMARTLIGHTS_PASSWORD`. (`.env` is gitignored.)

## Usage

Run automatically using `.env` credentials:
```powershell
python download_abstract_report.py
```

Outputs generated locally:
- `Abstract_Report.xls` — raw downloaded report
- `Abstract_Report_Filtered.xlsx` — filtered report with headers:
  `Region`, `Total Installed`, `Communicated`, `Not Communicated`, `Bypass`, `High Current`, `Meter Comm Fail`, `Contactor Failure`, `MCB Trip`, `Working %`
  (`Bypass` is mapped from the source `cal` column and forced to `0` for `erode`, `tiruppur`, `vellore`, and `tiruppurregion`.)
- `email_dashboard.html` — inline-styled HTML dashboard ready for email clients

### Optional Flags

```powershell
python download_abstract_report.py --date 2026-12-22
python download_abstract_report.py --after 17:00:00
python download_abstract_report.py --output RLC_Panel_status.xlsx
python download_abstract_report.py --skip-download
```

### Send Email Dashboard (SMTP)

Set `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASSWORD`, and `EMAIL_TO` in `.env` (for Gmail, use an App Password) and run:
```powershell
python download_abstract_report.py --send-email
```
