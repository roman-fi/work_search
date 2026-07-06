# Job Search Tracker

Automated job search tracking and LinkedIn scraping for targeted role hunting.

## Contents

**linkedin-job-scraper/** — Python skill to scrape LinkedIn job listings and maintain a tracking spreadsheet. Automatically deduplicates by LinkedIn Job ID and tracks job status over time.

**CVs_md/ & CVs_pdf(ready)/** — Tailored CV versions (Markdown source and PDF exports).

**CoverLetters/** — Cover letters for specific applications.

**.env** — Configuration file with keywords, location, and Excel file path.

## Quick Start

1. **Configure your search** by copying `.env.example` to `.env` and editing it:
   ```bash
   cp .env.example .env
   ```
   
   Then customize the variables:
   ```
   KEYWORD_SETS=keyword1,keyword2,keyword3
   LOCATION=Your City
   EXCEL_FILE_PATH=./jobs.xlsx
   ```

2. **Run the LinkedIn job scraper**:
   ```bash
   python linkedin-job-scraper/scripts/scrape_jobs.py
   ```
   
   This scrapes LinkedIn for configured keywords and updates the tracking spreadsheet with new jobs.

3. **View results** in the Excel file (created automatically if it doesn't exist).

## Features

- **LinkedIn scraping** without login or browser automation
- **Auto-deduplication** by LinkedIn Job ID
- **Status tracking** with automatic expiry of stale listings
- **Customizable keywords and location** via `.env`
- **Protected rows** — don't expire jobs you've already submitted to
