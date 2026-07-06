---
name: linkedin-job-scraper
description: >
  Scrape LinkedIn job listings by keyword and track them in a persistent Excel file.
  Use this skill whenever the user wants to find jobs on LinkedIn, search for job listings,
  build or update a job tracker spreadsheet, or run a LinkedIn job search. Trigger for
  phrases like "find me jobs for X", "scrape LinkedIn for [role]", "update my job sheet",
  "search LinkedIn jobs", or "look up [title] jobs". The skill is fully automated via
  Python — no browser needed unless LinkedIn blocks the request. Handles deduplication
  automatically by LinkedIn Job ID.
---

# LinkedIn Job Scraper

This skill scrapes LinkedIn jobs entirely in Python using LinkedIn's public guest APIs
(no login required). Claude in Chrome is only used as a fallback if LinkedIn blocks the
Python requests.

## Step 1: Gather inputs

The script has defaults pre-configured for Roman's search:
- **Keywords:** `TCSM CSM customer success manager`
- **Location:** `Tel Aviv`

If the user wants different keywords or location, ask for them. Otherwise you can run directly with the defaults. Also confirm (or ask for) the **Excel file path** — if none exists yet, create `jobs.xlsx` in the user's connected folder.

## Step 2: Run the Python scraper

Run the bundled scraper script. It handles search + detail extraction + Excel update in one call.

**Default run** (uses pre-configured Tel Aviv TCSM/CSM search):
```bash
python /path/to/linkedin-job-scraper/scripts/scrape_jobs.py \
  --excel "/path/to/jobs.xlsx"
```

**Custom keywords/location:**
```bash
python /path/to/linkedin-job-scraper/scripts/scrape_jobs.py \
  --keywords "TCSM customer success manager" \
  --location "Tel Aviv" \
  --excel "/path/to/jobs.xlsx" \
  --max-jobs 50
```

**The script will print its progress and finish with a summary line like:**
```
Done. Added: 14 | Updated: 3 | Skipped: 8
Saved to: /Users/roman/jobs.xlsx
```

### What the script does internally

1. **Search** — Hits LinkedIn's guest search API (`/jobs-guest/jobs/api/seeMoreJobPostings/search`) with the keywords. No login or browser required. Paginates automatically.
2. **Job details** — For each job ID found, hits LinkedIn's guest job posting API (`/jobs-guest/jobs/api/jobPosting/{job_id}`) to extract: Position Name, Company, Summary of Position, First Published, Last Published, # Applicants, LinkedIn Job ID.
3. **Excel update** — Calls `update_jobs_excel.py` to write results. New jobs (by LinkedIn Job ID) are added as rows. Existing jobs get `Last Published` and `# Applicants` refreshed. Duplicates are silently skipped.
4. **Expire outdated jobs** — Any existing row whose Job ID was **not** returned by the latest search *for the same keyword scope* is marked `Expired (last seen <date>)` in the `Status` column instead of being deleted. Rows where `Submitted?` is `Yes` are protected and never expired. If an expired job reappears in a later search, its status flips back to `Active`. Disable with `--no-prune`; ignore protection with `--no-protect`.

   Expiry is **scoped by keyword search** via the `Search Query` column (`location | keywords`), so re-running a *different* keyword set against the same file won't expire the other set's results. Legacy rows with no `Search Query` value are treated as in-scope. Expiry is based on all Job IDs found in search (not just the ones whose detail fetch succeeded), so a transient fetch failure never expires a live listing.

### Exit codes

| Code | Meaning |
|------|---------|
| 0 | Success |
| 1 | Script error (check output) |
| 2 | LinkedIn blocked the request — use Chrome fallback (see below) |

The summary line includes expiry counts, e.g.:
```
Done. Added: 14 | Updated: 3 | Skipped: 8 | Expired: 4 | Protected: 2
```

---

## Step 3: Update the Excel file using Claude in Chrome to add Good Fit? and Enterprise/Startup columns

If the Python scraper runs successfully, it will have already updated the Excel file with all scraped data. Open the file and fill in the "Good Fit?" and "Enterprise/Startup" columns based on the position description and company information and the user's LinkedIn profile.

## Step 4: If Python is blocked (exit code 2) — Chrome fallback

LinkedIn occasionally rate-limits or redirects to a login wall. If the script exits with code 2, fall back to Claude in Chrome:

1. Make sure the user is **logged into LinkedIn** in their Chrome browser
2. Navigate to: `https://www.linkedin.com/jobs/search/?keywords={URL-encoded keywords}`
3. Read the page to collect job URLs (format: `linkedin.com/jobs/view/JOBID/` or `.../JOBID/?...`)
4. Extract the numeric Job ID from each URL
5. Visit each job page and extract: title, company, first 2–3 sentences of description, posted date, applicant count
6. Save all collected jobs to `/tmp/scraped_jobs.json` in this format:
   ```json
   [
     {
       "job_id": "3987654321",
       "position_name": "Senior Product Manager",
       "company": "Acme Corp",
       "summary": "We are looking for an experienced PM...",
       "first_published": "2024-05-20",
       "last_published": "2024-05-20",
       "num_applicants": "Over 200 applicants"
     }
   ]
   ```
7. Then run the Excel update script directly:
   ```bash
   python /path/to/linkedin-job-scraper/scripts/update_jobs_excel.py \
     --excel "/path/to/jobs.xlsx" \
     --jobs-file /tmp/scraped_jobs.json \
     --search-scope "Tel Aviv | CSM, TCSM"
   ```
   When `--found-ids-file` is omitted (as here), expiry uses the Job IDs present in `/tmp/scraped_jobs.json`. So make sure you collected **all** jobs from the search results before running, or pass `--no-prune` to skip expiry. Pass `--search-scope` matching the search you ran so only that search's rows are considered for expiry.

---

## Step 4: Report results

Tell the user:
- How many new jobs were added
- How many existing jobs were updated
- How many were skipped as duplicates
- The path to the updated Excel file

---

## Excel columns

| Column | Source | Notes |
|--------|--------|-------|
| Position Name | Scraped | Job title |
| Company | Scraped | Employer name |
| Summary of Position | Scraped | First ~400 chars of description |
| First Published | Scraped | Set on first scrape; never overwritten |
| Last Published | Scraped | Refreshed on every re-run |
| # Applicants | Scraped | Refreshed on every re-run |
| Good Fit? | Manual | Left blank — user fills in |
| Enterprise / Startup | Manual | Left blank — user fills in |
| LinkedIn Job ID | Scraped | Deduplication key |
| Search Query | Scraped | `location \| keywords` — scopes expiry to the same search |
| Status | Scraped | `Active` or `Expired (last seen <date>)` |

Any additional manual columns you add to the sheet (e.g. `Submitted?`, notes) are preserved — the script resolves columns by header name and only touches the ones it owns. A `Submitted?` column set to `Yes` protects a row from expiry.

---

## Bundled scripts

| Script | Purpose |
|--------|---------|
| `scripts/scrape_jobs.py` | Full pipeline: search → details → Excel update |
| `scripts/update_jobs_excel.py` | Excel update only (used by scraper, or directly when jobs JSON already exists) |

---

## Tips

- For re-runs with the same keywords, just run the skill again — it refreshes existing entries and appends new ones
- LinkedIn's guest APIs work without login but are rate-limited; add `--max-jobs 25` (default) to stay within safe limits
- If you want to scrape multiple keyword sets, run the skill once per set; the Excel file accumulates all results
