#!/usr/bin/env python3
"""
update_jobs_excel.py

Updates a LinkedIn job tracker Excel file with new scraped jobs.
- Creates the file with headers if it doesn't exist
- Adds new jobs (by LinkedIn Job ID)
- Updates Last Published and # Applicants for existing jobs
- Skips exact duplicates silently
- Marks outdated jobs as "Expired" when they are no longer returned by LinkedIn
  for the same keyword search (opt-out with --no-prune)

Columns are resolved BY HEADER NAME, so any extra manual columns in the sheet
(e.g. "Submitted?", "Submitted Date", notes) are preserved and never clobbered.
Two columns are auto-added if missing: "Search Query" and "Status".

Usage:
    python update_jobs_excel.py --excel jobs.xlsx --jobs '[{...}, ...]'
    python update_jobs_excel.py --excel jobs.xlsx --jobs-file /tmp/scraped_jobs.json
    python update_jobs_excel.py --excel jobs.xlsx --jobs-file jobs.json \
        --found-ids-file /tmp/found_ids.json --search-scope "Tel Aviv | CSM, TCSM"
"""

import argparse
import json
import os
import sys
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Installing openpyxl...")
    os.system(f"{sys.executable} -m pip install openpyxl --break-system-packages -q")
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter


# Base columns written when creating a brand-new file. Existing files keep their
# own column layout (we resolve by header name) plus any manual columns.
COLUMNS = [
    "Position Name",
    "Company",
    "Summary of Position",
    "First Published",
    "Last Published",
    "# Applicants",
    "Good Fit?",
    "Enterprise / Startup",
    "LinkedIn Job ID",
    "Search Query",
    "Status",
]

# Columns that must always exist; appended to the header row if missing.
REQUIRED_COLUMNS = ["LinkedIn Job ID", "Search Query", "Status"]

# Map from JSON key -> column header
FIELD_MAP = {
    "position_name": "Position Name",
    "company": "Company",
    "summary": "Summary of Position",
    "first_published": "First Published",
    "last_published": "Last Published",
    "num_applicants": "# Applicants",
    "job_id": "LinkedIn Job ID",
}

COLUMN_WIDTHS = {
    "Position Name": 30,
    "Company": 22,
    "Summary of Position": 50,
    "First Published": 15,
    "Last Published": 15,
    "# Applicants": 18,
    "Good Fit?": 12,
    "Enterprise / Startup": 20,
    "LinkedIn Job ID": 20,
    "Search Query": 24,
    "Status": 24,
}


def _truthy(value) -> bool:
    """Loosely interpret a cell as 'yes'. Handles 'Yes', 'y', '✅ ...', True, 1."""
    if value is None:
        return False
    text = str(value).strip().lower()
    if not text:
        return False
    if "✅" in text:
        return True
    return text in ("yes", "y", "true", "1", "x", "✓")


def style_header_cell(ws, col_idx, col_name):
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    cell = ws.cell(row=1, column=col_idx, value=col_name)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.column_dimensions[get_column_letter(col_idx)].width = COLUMN_WIDTHS.get(col_name, 18)


def style_header_row(ws):
    for col_idx, col_name in enumerate(COLUMNS, start=1):
        style_header_cell(ws, col_idx, col_name)
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"


def build_header_map(ws) -> dict:
    """Return {normalized header -> 1-based column index} for the existing header row."""
    header_map = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val is not None and str(val).strip():
            header_map[str(val).strip()] = col
    return header_map


def ensure_required_columns(ws, header_map: dict):
    """Append any REQUIRED_COLUMNS that are missing from the sheet; update header_map."""
    for col_name in REQUIRED_COLUMNS:
        if col_name not in header_map:
            new_idx = ws.max_column + 1
            style_header_cell(ws, new_idx, col_name)
            header_map[col_name] = new_idx
    return header_map


def load_or_create_workbook(excel_path):
    if os.path.exists(excel_path):
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        if ws.max_row == 0 or ws.cell(1, 1).value is None:
            style_header_row(ws)
        return wb, ws
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "LinkedIn Jobs"
        style_header_row(ws)
        return wb, ws


def load_existing_job_ids(ws, header_map: dict):
    """Return dict of job_id -> row_number for all existing rows."""
    id_col = header_map["LinkedIn Job ID"]
    existing = {}
    for row in range(2, ws.max_row + 1):
        cell_val = ws.cell(row=row, column=id_col).value
        if cell_val is not None and str(cell_val).strip():
            existing[str(cell_val).strip()] = row
    return existing


def write_new_row(ws, header_map: dict, job: dict, scope: str):
    row = ws.max_row + 1
    for json_key, col_name in FIELD_MAP.items():
        if col_name in header_map:
            ws.cell(row=row, column=header_map[col_name], value=job.get(json_key, ""))
    if "Search Query" in header_map:
        ws.cell(row=row, column=header_map["Search Query"], value=scope)
    if "Status" in header_map:
        ws.cell(row=row, column=header_map["Status"], value="Active")
    if "Summary of Position" in header_map:
        c = ws.cell(row=row, column=header_map["Summary of Position"])
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[row].height = 60


def update_existing_row(ws, header_map: dict, row_num: int, job: dict, scope: str):
    """Refresh a row that was found again in the latest search."""
    last_pub = job.get("last_published", "")
    num_app = job.get("num_applicants", "")
    if last_pub and "Last Published" in header_map:
        ws.cell(row=row_num, column=header_map["Last Published"], value=last_pub)
    if num_app and "# Applicants" in header_map:
        ws.cell(row=row_num, column=header_map["# Applicants"], value=num_app)
    if scope and "Search Query" in header_map:
        ws.cell(row=row_num, column=header_map["Search Query"], value=scope)
    if "Status" in header_map:
        # Re-activate if it had previously been marked expired but is back.
        ws.cell(row=row_num, column=header_map["Status"], value="Active")


def expire_stale_rows(ws, header_map: dict, found_ids: set, scope: str,
                      protect: bool = True) -> tuple:
    """
    Mark rows as Expired when their Job ID was NOT in the latest search results
    for the same keyword scope.

    A row is eligible for expiry when:
      - its Job ID is not in `found_ids`, AND
      - its recorded "Search Query" is empty (legacy rows) or equals `scope`.
    Rows where Submitted? is yes are protected (kept) when protect=True.

    Returns (expired_count, protected_count).
    """
    id_col = header_map["LinkedIn Job ID"]
    status_col = header_map["Status"]
    scope_col = header_map.get("Search Query")
    last_pub_col = header_map.get("Last Published")
    submitted_col = header_map.get("Submitted?")

    today = datetime.today().strftime("%Y-%m-%d")
    expired = 0
    protected = 0

    for row in range(2, ws.max_row + 1):
        job_id = ws.cell(row=row, column=id_col).value
        if job_id is None or not str(job_id).strip():
            continue
        job_id = str(job_id).strip()
        if job_id in found_ids:
            continue  # still live

        # Scope check: only touch rows belonging to the same search.
        if scope_col is not None:
            row_scope = ws.cell(row=row, column=scope_col).value
            row_scope = str(row_scope).strip() if row_scope is not None else ""
            if row_scope and scope and row_scope != scope:
                continue  # belongs to a different keyword search

        # Don't re-stamp something already expired.
        current_status = ws.cell(row=row, column=status_col).value
        if current_status and str(current_status).strip().lower().startswith("expired"):
            continue

        # Protect rows the user has already submitted to.
        if protect:
            submitted = _truthy(ws.cell(row=row, column=submitted_col).value) if submitted_col else False
            if submitted:
                protected += 1
                continue

        last_seen = ""
        if last_pub_col is not None:
            lp = ws.cell(row=row, column=last_pub_col).value
            last_seen = str(lp).strip() if lp is not None else ""
        last_seen = last_seen or today
        ws.cell(row=row, column=status_col,
                value=f"Expired (last seen {last_seen})")
        expired += 1

    return expired, protected


def main():
    parser = argparse.ArgumentParser(description="Update LinkedIn job tracker Excel file")
    parser.add_argument("--excel", required=True, help="Path to the .xlsx file")
    parser.add_argument("--jobs", help="JSON array of job objects as a string")
    parser.add_argument("--jobs-file", help="Path to a JSON file containing the jobs array")
    parser.add_argument("--found-ids", help="JSON array of ALL job IDs found in the latest search "
                                            "(used to expire stale rows). Defaults to the IDs in --jobs.")
    parser.add_argument("--found-ids-file", help="Path to a JSON file with the found-IDs array")
    parser.add_argument("--search-scope", default="",
                        help="String identifying the current keyword search (location | keywords). "
                             "Only rows tagged with this scope (or untagged legacy rows) are expired.")
    parser.add_argument("--no-prune", action="store_true",
                        help="Do not mark stale rows as expired.")
    parser.add_argument("--no-protect", action="store_true",
                        help="Also expire rows marked Submitted? = Yes.")
    args = parser.parse_args()

    # Load jobs data
    if args.jobs_file:
        with open(args.jobs_file, "r") as f:
            jobs = json.load(f)
    elif args.jobs:
        jobs = json.loads(args.jobs)
    else:
        print("ERROR: provide --jobs or --jobs-file", file=sys.stderr)
        sys.exit(1)

    # Determine the set of job IDs found in the latest search (for expiry).
    found_ids = None
    if args.found_ids_file:
        with open(args.found_ids_file, "r") as f:
            found_ids = set(str(i).strip() for i in json.load(f))
    elif args.found_ids:
        found_ids = set(str(i).strip() for i in json.loads(args.found_ids))
    else:
        # Fall back to the IDs present in the jobs payload.
        found_ids = set(str(j.get("job_id", "")).strip() for j in jobs if j.get("job_id"))

    scope = args.search_scope.strip()

    wb, ws = load_or_create_workbook(args.excel)
    header_map = build_header_map(ws)
    header_map = ensure_required_columns(ws, header_map)
    existing_ids = load_existing_job_ids(ws, header_map)

    added = 0
    updated = 0
    skipped = 0

    for job in jobs:
        job_id = str(job.get("job_id", "")).strip()
        if not job_id:
            print(f"WARNING: job missing job_id, skipping: {job.get('position_name', '?')}")
            skipped += 1
            continue

        if job_id in existing_ids:
            update_existing_row(ws, header_map, existing_ids[job_id], job, scope)
            updated += 1
        else:
            write_new_row(ws, header_map, job, scope)
            existing_ids[job_id] = ws.max_row  # track newly added row
            added += 1

    # Expire stale rows that weren't found in this search.
    expired = 0
    protected = 0
    if not args.no_prune:
        if found_ids:
            expired, protected = expire_stale_rows(
                ws, header_map, found_ids, scope, protect=not args.no_protect
            )
        else:
            print("Note: no found-IDs available — skipping expiry to avoid false positives.")

    wb.save(args.excel)

    summary = f"Done. Added: {added} | Updated: {updated} | Skipped: {skipped}"
    if not args.no_prune:
        summary += f" | Expired: {expired} | Protected: {protected}"
    print(summary)
    print(f"Saved to: {os.path.abspath(args.excel)}")


if __name__ == "__main__":
    main()
