# Job Tracker Builder

A Python script that reads Chrome browsing history and creates or updates an Excel job application tracker. It looks for application confirmation pages and job-posting pages, then records matches in a spreadsheet.

## Features

- Detects likely applications from confirmation pages.
- Can include viewed job listings as **To Verify** entries.
- Adds new jobs to an existing spreadsheet without replacing your edits.
- Optionally looks up missing company and job titles from public job pages.
- Creates a one-time backup before editing an existing tracker.

## Requirements

- Python
- `openpyxl`

## Setup

In PowerShell, from the project folder:

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install openpyxl
```

## Prepare your history data

Export your Chrome history and place the JSON file(s) in a folder. The script’s default data path is configured for the original developer’s computer, so specify your own folder with `--data`:

```powershell
python build_job_tracker.py --data "C:\path\to\your\history-folder"
```

## Options

- `--data FOLDER` — Folder containing exported history JSON files.
- `--excel FILE.xlsx` — Excel tracker path; otherwise the script uses its default location.
- `--no-scrape` — Do not look up missing company or job titles online.
- `--no-viewed` — Exclude job listings that were viewed but not confirmed as applications.

For example, to skip online lookups and choose the tracker location:

```powershell
python build_job_tracker.py `
  --data "C:\path\to\your\history-folder" `
  --excel "C:\path\to\job_applications.xlsx" `
  --no-scrape
```

## Privacy

History exports and generated trackers may contain personal information. Keep them out of source control. The project’s `.gitignore` excludes `.venv/` and `/data/`; check that no private files are already tracked before pushing.