import os
import sys
import requests
from requests.auth import HTTPBasicAuth
from openpyxl import Workbook
from openpyxl.styles import Font
from datetime import date
from calendar import monthrange


def load_env(path=".env"):
    if not os.path.exists(path):
        return
    with open(path, encoding="utf-8") as env_file:
        for line in env_file:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip().strip("\"'")
            os.environ.setdefault(key, value)


load_env()
auth = HTTPBasicAuth(os.environ["JIRA_EMAIL"], os.environ["JIRA_TOKEN"])
BASE = os.environ["JIRA_URL"]
HEADERS = {"Accept": "application/json", "Content-Type": "application/json"}


def get(path, **params):
    r = requests.get(f"{BASE}{path}", params=params, auth=auth, headers=HEADERS)
    r.raise_for_status()
    return r.json()


def post(path, body):
    r = requests.post(f"{BASE}{path}", json=body, auth=auth, headers=HEADERS)
    r.raise_for_status()
    return r.json()


def extract_text(adf):
    """Flatten Atlassian Document Format comment to plain text."""
    if not adf:
        return ""
    texts = []
    for block in adf.get("content", []):
        for inline in block.get("content", []):
            if inline.get("type") == "text":
                texts.append(inline.get("text", ""))
    return " ".join(texts)


def fetch_issues(year, month):
    last = monthrange(year, month)[1]
    jql = (
        f'worklogAuthor = currentUser() '
        f'AND worklogDate >= "{year}-{month:02d}-01" '
        f'AND worklogDate <= "{year}-{month:02d}-{last}"'
    )
    issues, token = [], None
    while True:
        body = {"jql": jql, "maxResults": 50, "fields": ["summary", "status"]}
        if token:
            body["nextPageToken"] = token
        data = post("/rest/api/3/search/jql", body)
        issues.extend(data["issues"])
        if data.get("isLast", True):
            break
        token = data["nextPageToken"]
    return issues


def fetch_my_worklogs(issue_key, year, month, account_id):
    data = get(f"/rest/api/3/issue/{issue_key}/worklog")
    rows = []
    for wl in data["worklogs"]:
        if wl["author"]["accountId"] != account_id:
            continue
        started = date.fromisoformat(wl["started"][:10])
        if started.year != year or started.month != month:
            continue
        rows.append({
            "date": started,
            "seconds": wl["timeSpentSeconds"],
            "hours": round(wl["timeSpentSeconds"] / 3600, 2),
            "comment": extract_text(wl.get("comment")),
        })
    return rows


def generate(year, month):
    me = get("/rest/api/3/myself")
    account_id = me["accountId"]

    issues = fetch_issues(year, month)
    print(f"Found {len(issues)} issues with worklogs in {year}-{month:02d}")

    wb = Workbook()
    ws = wb.active
    ws.title = f"{year}-{month:02d}"

    headers = ["Summary", "Date", "Hours", "Comment"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    by_date = {}
    for issue in issues:
        key = issue["key"]
        summary = f"{key} {issue['fields']['summary']}"
        for wl in fetch_my_worklogs(key, year, month, account_id):
            d = wl["date"].isoformat()
            if d not in by_date:
                by_date[d] = {"summaries": [], "hours": 0, "comments": []}
            secs = wl["seconds"]
            h, m = secs // 3600, (secs % 3600) // 60
            by_date[d]["summaries"].append(f"{summary} ({h}h{f' {m}m' if m else ''})")
            by_date[d]["hours"] = round(by_date[d]["hours"] + wl["hours"], 2)
            if wl["comment"]:
                by_date[d]["comments"].append(wl["comment"])
    for d, agg in sorted(by_date.items()):
        ws.append([", ".join(agg["summaries"]), d, agg["hours"], ", ".join(agg["comments"])])

    for col in ws.columns:
        width = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(width + 2, 60)

    out = f"results/worklog_{year}_{month:02d}.xlsx"
    wb.save(out)
    print(f"Saved: {out}")


if __name__ == "__main__":
    today = date.today()
    if len(sys.argv) > 2:
        y, m = int(sys.argv[1]), int(sys.argv[2])
    else:
        y_in = input(f"Year [{today.year}]: ").strip()
        m_in = input(f"Month [{today.month}]: ").strip()
        y = int(y_in) if y_in else today.year
        m = int(m_in) if m_in else today.month
    if not (1 <= m <= 12):
        sys.exit(f"Invalid month: {m}")
    generate(y, m)
