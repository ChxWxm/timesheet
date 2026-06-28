# Jira Timesheet

Generate a monthly Excel timesheet from the current user's Jira worklogs.

The script queries Jira Cloud for issues where the authenticated user logged work during a selected month, groups those worklogs by date, and writes an `.xlsx` report to `results/`.

## Repository Contents

- `worklog_report.py` - main script for fetching Jira worklogs and generating the Excel report.
- `results/` - generated report output directory. Files in this directory are ignored by Git.
- `.env` - local Jira credentials. This file is ignored by Git and should not be committed.

## Requirements

- Python 3.10 or newer
- Jira Cloud account
- Jira API token

Python packages:

```bash
pip install requests openpyxl
```

## Setup

1. Create and activate a virtual environment:

```bash
python3 -m venv .venv
source .venv/bin/activate
```

2. Install dependencies:

```bash
pip install requests openpyxl
```

3. Create a `.env` file in the project root:

```bash
JIRA_EMAIL=your.email@example.com
JIRA_TOKEN=your_jira_api_token
JIRA_URL=https://your-domain.atlassian.net
```

`JIRA_URL` should not include a trailing slash.

4. Make sure the output directory exists:

```bash
mkdir -p results
```

## Usage

Run the script without arguments to generate a report for the current month:

```bash
python worklog_report.py
```

Run the script with a year and month to generate a report for a specific month:

```bash
python worklog_report.py 2026 6
```

The generated file is saved as:

```text
results/worklog_YYYY_MM.xlsx
```

Example:

```text
results/worklog_2026_06.xlsx
```

## Report Format

The Excel file contains one worksheet named after the report month, for example `2026-06`.

Columns:

- `Summary` - Jira issue key, issue summary, and logged hours for that issue on the date.
- `Date` - worklog date.
- `Hours` - total hours logged by the authenticated user on that date.
- `Comment` - combined worklog comments for that date.

If multiple worklogs exist on the same date, the script aggregates them into a single row.

## How It Works

1. Loads environment variables from `.env` if the file exists.
2. Authenticates to Jira using email and API token.
3. Fetches the authenticated user's Jira account ID.
4. Searches for issues with worklogs by the current user in the selected month.
5. Fetches worklogs for each matching issue.
6. Filters worklogs to the authenticated user and selected month.
7. Groups worklogs by date.
8. Generates an Excel workbook with bold headers and adjusted column widths.

## Notes for Developers

- Generated reports are ignored by Git through `results/*`.
- Local credentials are ignored by Git through `.env`.
- The script uses Jira Cloud REST API v3 endpoints.
- Worklog comments are flattened from Atlassian Document Format into plain text.
- The current script does not create `results/` automatically, so create it before running in a fresh clone.

## Troubleshooting

### `KeyError: 'JIRA_EMAIL'`, `JIRA_TOKEN`, or `JIRA_URL`

The environment variable is missing. Check that `.env` exists in the project root or export the variables in your shell.

### Jira returns `401 Unauthorized`

Check that:

- `JIRA_EMAIL` matches your Atlassian account email.
- `JIRA_TOKEN` is a valid Jira API token.
- `JIRA_URL` points to the correct Jira Cloud site.

### No issues are found

Confirm that the authenticated user has worklogs in the requested month and has permission to view the related Jira issues.

### `FileNotFoundError` for `results/worklog_YYYY_MM.xlsx`

Create the output directory:

```bash
mkdir -p results
```
