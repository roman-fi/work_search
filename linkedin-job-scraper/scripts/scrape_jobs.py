#!/usr/bin/env python3
"""
scrape_jobs.py

Scrapes LinkedIn job listings using LinkedIn's public guest APIs — no login or browser needed.

Usage:
    python scrape_jobs.py --keywords "product manager remote" --excel jobs.xlsx
    python scrape_jobs.py --keywords "data engineer" --location "New York" --excel jobs.xlsx --max-jobs 50

How it works:
  1. Hits LinkedIn's guest search API to collect job IDs for the given keywords
  2. Hits LinkedIn's guest job posting API per job ID to extract details
  3. Deduplicates against the existing Excel file and writes new/updated rows

Fallback: If LinkedIn blocks with a 429 or redirect-to-login, the script prints a clear
message and exits with code 2 — the caller (Claude) should then fall back to Claude in Chrome.
"""

import argparse
import json
import os
import re
import sys
import time
import random
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    import requests
    from bs4 import BeautifulSoup
    from dotenv import load_dotenv
except ImportError:
    print("Installing dependencies...")
    os.system(f"{sys.executable} -m pip install requests beautifulsoup4 python-dotenv --break-system-packages -q")
    import requests
    from bs4 import BeautifulSoup
    from dotenv import load_dotenv

# -- LinkedIn guest API endpoints -------------------------------------------------

# Primary: paginated search endpoint
SEARCH_URL = "https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search"
# Fallback: standard jobs search page (returns HTML with embedded job cards)
SEARCH_FALLBACK_URL = "https://www.linkedin.com/jobs/search/"
JOB_DETAIL_URL = "https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/{job_id}"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.linkedin.com/jobs/search/",
}

# -- Helpers ----------------------------------------------------------------------

def _sleep():
    """Polite random delay between requests to avoid rate limiting."""
    time.sleep(random.uniform(1.2, 2.8))


def _check_blocked(resp: requests.Response, stage: str, fatal: bool = True):
    """
    Check if LinkedIn is blocking us.
    - fatal=True (default): exit with code 2 (used for search phase)
    - fatal=False: return True if blocked, False if OK (used for per-job detail fetches)
    """
    blocked = False
    msg = None

    if resp.status_code == 429:
        msg = f"[RATE LIMITED] LinkedIn returned 429 during {stage}."
        blocked = True
    elif resp.status_code in (401, 403):
        msg = f"[AUTH REQUIRED] LinkedIn returned {resp.status_code} during {stage}."
        blocked = True
    elif "authwall" in resp.url or "login" in resp.url:
        msg = f"[AUTH WALL] LinkedIn redirected to login during {stage}."
        blocked = True

    if blocked:
        if fatal:
            print(f"\n{msg}\nSwitch to Claude in Chrome fallback.", file=sys.stderr)
            sys.exit(2)
        return True
    return False


# -- Search -----------------------------------------------------------------------

def _extract_job_ids_from_soup(soup) -> list[str]:
    """Extract LinkedIn job IDs from a BeautifulSoup-parsed page."""
    ids = []
    # Method 1: data-entity-urn on <li> or <div> cards
    for card in soup.select("[data-entity-urn]"):
        urn = card.get("data-entity-urn", "")
        match = re.search(r":jobPosting:(\d+)", urn)
        if match:
            ids.append(match.group(1))
    # Method 2: job URLs in <a href>
    if not ids:
        for a in soup.select("a[href*='/jobs/view/']"):
            match = re.search(r"/jobs/view/(?:[^/]+-)?(\d+)", a["href"])
            if match:
                ids.append(match.group(1))
    return ids


def search_job_ids(keywords: str, location: str = "", max_jobs: int = 25) -> list[str]:
    """
    Returns a list of LinkedIn job ID strings for the given keywords.
    Tries the guest API first; falls back to the public jobs search page.
    """
    job_ids = []
    start = 0
    batch = 25

    print(f"Searching LinkedIn for: '{keywords}'" + (f" in '{location}'" if location else ""))

    while len(job_ids) < max_jobs:
        params = {
            "keywords": keywords,
            "location": location,
            "start": start,
            "count": min(batch, max_jobs - len(job_ids)),
        }

        # Try primary guest API endpoint
        resp = requests.get(SEARCH_URL, headers=HEADERS, params=params, timeout=15, allow_redirects=True)
        _check_blocked(resp, "search")

        if resp.status_code != 200:
            print(f"Guest API returned HTTP {resp.status_code}, trying public search page...")
            # Fallback: public jobs search page
            params_fb = {"keywords": keywords, "location": location, "start": start}
            resp = requests.get(SEARCH_FALLBACK_URL, headers=HEADERS, params=params_fb, timeout=15, allow_redirects=True)
            _check_blocked(resp, "search-fallback")
            if resp.status_code != 200:
                print(f"Fallback also failed (HTTP {resp.status_code}), stopping.")
                break

        soup = BeautifulSoup(resp.text, "html.parser")
        page_ids = _extract_job_ids_from_soup(soup)

        if not page_ids:
            print("  No job cards found on this page — stopping pagination.")
            break

        job_ids.extend(page_ids)
        print(f"  Collected {len(job_ids)} job IDs so far...")
        start += len(page_ids)

        if len(page_ids) < batch:
            break  # LinkedIn has no more results

        _sleep()

    return list(dict.fromkeys(job_ids))  # deduplicate while preserving order


# -- Job detail -------------------------------------------------------------------

def _parse_date_text(text: str) -> str:
    """
    Convert LinkedIn relative date strings to ISO date approximations.
    e.g. '2 days ago' -> date 2 days before today
    Returns the original string if it can't be parsed.
    """
    from datetime import datetime, timedelta
    today = datetime.today()
    text = text.strip().lower()

    m = re.search(r"(\d+)\s+day", text)
    if m:
        return (today - timedelta(days=int(m.group(1)))).strftime("%Y-%m-%d")
    m = re.search(r"(\d+)\s+week", text)
    if m:
        return (today - timedelta(weeks=int(m.group(1)))).strftime("%Y-%m-%d")
    m = re.search(r"(\d+)\s+month", text)
    if m:
        return (today - timedelta(days=int(m.group(1)) * 30)).strftime("%Y-%m-%d")
    if "today" in text or "just now" in text or "hour" in text:
        return today.strftime("%Y-%m-%d")

    return text  # return as-is if we can't parse


def fetch_job_detail(job_id: str) -> dict | None:
    """
    Fetches and parses a single LinkedIn job posting.
    Returns a dict with keys matching update_jobs_excel.py's expected format,
    or None if the job page couldn't be fetched.
    """
    url = JOB_DETAIL_URL.format(job_id=job_id)
    for attempt in range(2):  # one retry on 429
        try:
            resp = requests.get(url, headers=HEADERS, timeout=15, allow_redirects=True)
        except requests.RequestException as e:
            return None

        if _check_blocked(resp, f"job detail {job_id}", fatal=False):
            if attempt == 0:
                time.sleep(random.uniform(4, 7))  # back off before retry
                continue
            return None  # give up after one retry

        if resp.status_code != 200:
            return None
        break  # success

    soup = BeautifulSoup(resp.text, "html.parser")

    # --- Title ---
    title_el = (
        soup.select_one("h2.top-card-layout__title")
        or soup.select_one("h1.top-card-layout__title")
        or soup.select_one(".job-details-jobs-unified-top-card__job-title h1")
        or soup.select_one("h2")
    )
    title = title_el.get_text(strip=True) if title_el else ""

    # --- Company ---
    company_el = (
        soup.select_one("a.topcard__org-name-link")
        or soup.select_one("span.topcard__flavor")
        or soup.select_one(".job-details-jobs-unified-top-card__company-name a")
        or soup.select_one(".topcard__org-name-link")
    )
    company = company_el.get_text(strip=True) if company_el else ""

    # --- Summary (first ~3 sentences of description) ---
    desc_el = (
        soup.select_one("div.description__text")
        or soup.select_one("div.show-more-less-html__markup")
        or soup.select_one(".job-details-jobs-unified-top-card__job-description")
    )
    if desc_el:
        raw_text = desc_el.get_text(separator=" ", strip=True)
        # Take first ~400 chars as summary
        summary = raw_text[:400].rsplit(".", 1)[0] + "." if "." in raw_text[:400] else raw_text[:400]
    else:
        summary = ""

    # --- Posted date ---
    date_el = (
        soup.select_one("span.posted-time-ago__text")
        or soup.select_one("time")
        or soup.select_one(".job-details-jobs-unified-top-card__posted-date")
        or soup.select_one("span.topcard__flavor--metadata")
    )
    if date_el:
        date_text = date_el.get("datetime") or date_el.get_text(strip=True)
        posted_date = _parse_date_text(date_text)
    else:
        from datetime import datetime
        posted_date = datetime.today().strftime("%Y-%m-%d")

    # --- Applicants ---
    applicants = ""
    for el in soup.select("span.num-applicants__caption, figcaption, .job-details-jobs-unified-top-card__applicant-count"):
        text = el.get_text(strip=True)
        if "applicant" in text.lower():
            applicants = text
            break

    return {
        "job_id": job_id,
        "position_name": title,
        "company": company,
        "summary": summary,
        "first_published": posted_date,
        "last_published": posted_date,
        "num_applicants": applicants,
    }


# -- Configuration ---------------------------------------------------------------

# Load environment variables from .env file
load_dotenv()

# Multiple shorter searches work better than one long compound query.
# Each entry is run separately; results are deduplicated by job ID.
_KEYWORD_SETS_STR = os.getenv("KEYWORD_SETS", "customer success manager,TCSM,technical account manager,CSM SaaS")
DEFAULT_KEYWORD_SETS = [kw.strip() for kw in _KEYWORD_SETS_STR.split(",")]
DEFAULT_LOCATION = os.getenv("LOCATION", "Tel Aviv")
DEFAULT_FILE_LOCATION = os.getenv("EXCEL_FILE_PATH", "./jobs.xlsx")


def main():
    parser = argparse.ArgumentParser(description="Scrape LinkedIn jobs and update Excel tracker")
    parser.add_argument("--keywords", default=None,
                        help="Single keyword string. If omitted, runs all default keyword sets.")
    parser.add_argument("--location", default=DEFAULT_LOCATION,
                        help=f"Location filter (default: '{DEFAULT_LOCATION}')")
    parser.add_argument("--excel", default=DEFAULT_FILE_LOCATION, help="Path to the .xlsx tracker file")
    parser.add_argument("--max-jobs", type=int, default=25,
                        help="Max jobs per keyword set (default 25)")
    parser.add_argument("--output-json", help="Also write scraped jobs to this JSON file")
    parser.add_argument("--no-prune", action="store_true",
                        help="Do not mark stale rows (no longer on LinkedIn) as expired.")
    parser.add_argument("--no-protect", action="store_true",
                        help="Also expire rows marked Submitted? = Yes.")
    args = parser.parse_args()

    # Step 1: run each keyword set separately and aggregate
    # LinkedIn's guest API returns far more results for short, focused queries
    # than for one long compound string.
    keyword_sets = [args.keywords] if args.keywords else DEFAULT_KEYWORD_SETS
    # A stable identifier for this search, used to scope expiry of stale rows so
    # that re-running a different keyword set against the same file doesn't expire
    # the other set's results.
    search_scope = f"{args.location} | {', '.join(keyword_sets)}".strip(" |")
    all_ids: list[str] = []
    seen: set[str] = set()
    for kw in keyword_sets:
        ids = search_job_ids(kw, args.location, args.max_jobs)
        new_ids = [i for i in ids if i not in seen]
        seen.update(new_ids)
        all_ids.extend(new_ids)
        if len(keyword_sets) > 1:
            _sleep()
    job_ids = all_ids
    print(f"\nTotal unique job IDs across all searches: {len(job_ids)}")

    if not job_ids:
        print("No jobs found. Try different keywords.")
        sys.exit(0)

    # Step 2: fetch details in parallel (3 workers balances speed vs. rate limits)
    jobs = []
    print(f"Fetching {len(job_ids)} job details in parallel...")
    with ThreadPoolExecutor(max_workers=3) as executor:
        future_to_id = {executor.submit(fetch_job_detail, job_id): job_id for job_id in job_ids}
        completed = 0
        for future in as_completed(future_to_id):
            completed += 1
            job_id = future_to_id[future]
            detail = future.result()
            if detail:
                jobs.append(detail)
                print(f"  [{completed}/{len(job_ids)}] {detail['position_name']} @ {detail['company']}")
            else:
                print(f"  [{completed}/{len(job_ids)}] Job {job_id} — skipped")

    # Sort by job_id to keep output order consistent across runs
    jobs.sort(key=lambda j: j["job_id"])
    print(f"\nScraped {len(jobs)} jobs successfully.")

    if args.output_json:
        with open(args.output_json, "w") as f:
            json.dump(jobs, f, indent=2)
        print(f"Jobs JSON written to: {args.output_json}")

    # Step 3: update Excel
    import subprocess
    import tempfile
    script_dir = os.path.dirname(os.path.abspath(__file__))
    update_script = os.path.join(script_dir, "update_jobs_excel.py")

    with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as tmp:
        json.dump(jobs, tmp)
        tmp_path = tmp.name

    # Pass the FULL set of job IDs found in search (not just the ones whose detail
    # fetch succeeded) so a transient detail-fetch failure never expires a live row.
    with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as fid:
        json.dump(job_ids, fid)
        found_ids_path = fid.name

    cmd = [
        sys.executable, update_script,
        "--excel", args.excel,
        "--jobs-file", tmp_path,
        "--found-ids-file", found_ids_path,
        "--search-scope", search_scope,
    ]
    if args.no_prune:
        cmd.append("--no-prune")
    if args.no_protect:
        cmd.append("--no-protect")

    # Use subprocess.run so paths with spaces are handled safely (no shell quoting issues)
    result = subprocess.run(cmd, capture_output=False)
    os.unlink(tmp_path)
    os.unlink(found_ids_path)

    if result.returncode != 0:
        print("ERROR: Excel update script failed.", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
