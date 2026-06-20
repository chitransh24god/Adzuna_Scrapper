"""
Accountant Job Lead Builder — Adzuna API edition
==================================================

Pulls accountant-related job postings for India from Adzuna's OFFICIAL,
FREE public Job Search API and saves them to an Excel file, overwriting
any previous file of the same name.

WHY ADZUNA INSTEAD OF SCRAPING A SITE LIKE INDEED
---------------------------------------------------
This is not a scraper pretending to be a browser — it calls an API that
Adzuna built specifically for this purpose. That means:
  - Nothing to "detect": you're using their sanctioned access method, not
    working around Cloudflare or any other anti-bot system.
  - It's free: sign up for an app_id + app_key, no payment needed for the
    free tier (rate-limited, but generous enough for this kind of lead-gen
    search volume).
  - It's stable: a documented JSON API doesn't break every time a website
    redesigns its HTML, unlike CSS-selector scraping.

The trade-off: Adzuna is a job AGGREGATOR. It pulls listings from many
original sources (company career sites, some job boards, etc.) — it is
NOT literally WorkIndia/Apna/LinkedIn, and coverage of those four specific
platforms isn't guaranteed. What you get instead is a single, reliable,
India-wide feed of real accountant openings with company name, location,
salary (when listed), and a link — without any ToS/anti-bot risk.

SETUP (one-time, ~2 minutes)
------------------------------
1. Go to https://developer.adzuna.com/signup and create a free account.
2. Create an "app" in their dashboard — you'll get an App ID and App Key.
3. Either:
   a) Pass them on the command line:
        python accountant_job_scraper.py --app-id YOUR_ID --app-key YOUR_KEY
   b) Or set them as environment variables before running:
        set ADZUNA_APP_ID=YOUR_ID
        set ADZUNA_APP_KEY=YOUR_KEY
        python accountant_job_scraper.py

A NOTE ON "CONTACT INFO"
--------------------------
Adzuna's `redirect_url` for each job sometimes points straight to the
employer's own career page / ATS (more useful for you) and sometimes to
the original job board's listing (same limitation as before — no direct
email/phone). Either way, direct employer contact details are still not
something any job feed publishes outright; the link is your way in.

Install dependencies first:
    pip install requests pandas openpyxl
"""

import argparse
import logging
import os
import time
from datetime import datetime

import pandas as pd
import requests

# ----------------------------------------------------------------------
# Config
# ----------------------------------------------------------------------

DEFAULT_OUTPUT_DIR = r"C:\Users\ThinkPad\Downloads\Scrapper"
DEFAULT_FILENAME = "accountant_job_leads.xlsx"

ADZUNA_BASE_URL = "https://api.adzuna.com/v1/api/jobs/{country}/search/{page}"
RESULTS_PER_PAGE = 50  # Adzuna's max per page

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger("job_lead_builder")


# ----------------------------------------------------------------------
# Adzuna API
# ----------------------------------------------------------------------

def fetch_adzuna_jobs(app_id, app_key, keyword="accountant", where="", country="in",
                       max_pages=3, results_per_page=RESULTS_PER_PAGE):
    """
    Calls Adzuna's official Job Search API and returns a list of job
    records. Docs: https://developer.adzuna.com/activedocs

    keyword: search term, e.g. "accountant"
    where:   location filter, e.g. "Ahmedabad" (leave "" for all of India)
    country: ISO country code Adzuna uses, "in" = India
    """
    if not app_id or not app_key:
        logger.error(
            "Missing Adzuna app_id/app_key. Sign up free at "
            "https://developer.adzuna.com/signup and pass --app-id/--app-key "
            "or set ADZUNA_APP_ID/ADZUNA_APP_KEY environment variables."
        )
        return []

    all_records = []

    for page in range(1, max_pages + 1):
        url = ADZUNA_BASE_URL.format(country=country, page=page)
        params = {
            "app_id": app_id,
            "app_key": app_key,
            "what": keyword,
            "results_per_page": results_per_page,
            "content-type": "application/json",
        }
        if where:
            params["where"] = where

        logger.info("Adzuna: fetching page %d (keyword=%r, where=%r)", page, keyword, where)

        try:
            resp = requests.get(url, params=params, timeout=15)
        except requests.RequestException as e:
            logger.warning("Adzuna: request error on page %d: %s", page, e)
            break

        if resp.status_code != 200:
            logger.warning(
                "Adzuna: got status %s on page %d — response: %s",
                resp.status_code, page, resp.text[:300],
            )
            break

        data = resp.json()
        jobs = data.get("results", [])

        if not jobs:
            logger.info("Adzuna: no more results after page %d", page - 1)
            break

        for job in jobs:
            company = (job.get("company") or {}).get("display_name")
            location = (job.get("location") or {}).get("display_name")
            all_records.append({
                "Source": "Adzuna",
                "Job Title": job.get("title"),
                "Company": company,
                "Location": location,
                "Salary Min": job.get("salary_min"),
                "Salary Max": job.get("salary_max"),
                "Posted Date": job.get("created"),
                "Description Snippet": job.get("description"),
                "Job Link": job.get("redirect_url"),
                "Contact Info": None,  # not exposed by any job feed directly
                "Fetched At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })

        # Stop early if we've already got everything available
        total_available = data.get("count", 0)
        if len(all_records) >= total_available:
            logger.info("Adzuna: reached end of available results (%d total)", total_available)
            break

        time.sleep(1)  # light courtesy delay; not required, just polite

    logger.info("Adzuna: collected %d listings", len(all_records))
    return all_records


# ----------------------------------------------------------------------
# Excel output (overwrite-if-exists, as requested)
# ----------------------------------------------------------------------

def save_to_excel(records, output_dir, filename):
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, filename)

    if os.path.exists(output_path):
        logger.info("Existing file found, deleting: %s", output_path)
        os.remove(output_path)

    df = pd.DataFrame(records)

    if df.empty:
        logger.warning("No records to save — writing an empty file with headers only.")
        df = pd.DataFrame(columns=[
            "Source", "Job Title", "Company", "Location", "Salary Min", "Salary Max",
            "Posted Date", "Description Snippet", "Job Link", "Contact Info", "Fetched At",
        ])
    else:
        if "Job Link" in df.columns:
            df = df.drop_duplicates(subset=["Job Link"], keep="first")

    df.to_excel(output_path, index=False, engine="openpyxl")
    logger.info("Saved %d rows to %s", len(df), output_path)
    return output_path


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Build an accountant job-leads Excel file from Adzuna's free API."
    )
    parser.add_argument("--keyword", default="accountant", help="Search keyword")
    parser.add_argument("--where", default="", help="Location filter, e.g. 'Ahmedabad' (blank = all India)")
    parser.add_argument("--pages", type=int, default=3, help="Number of result pages to pull (50 jobs/page)")
    parser.add_argument("--output-dir", default=DEFAULT_OUTPUT_DIR, help="Output folder")
    parser.add_argument("--filename", default=DEFAULT_FILENAME, help="Output Excel filename")
    parser.add_argument("--app-id", default=os.environ.get("ADZUNA_APP_ID", ""), help="Adzuna App ID")
    parser.add_argument("--app-key", default=os.environ.get("ADZUNA_APP_KEY", ""), help="Adzuna App Key")
    args = parser.parse_args()

    records = fetch_adzuna_jobs(
        app_id=args.app_id,
        app_key=args.app_key,
        keyword=args.keyword,
        where=args.where,
        max_pages=args.pages,
    )

    save_to_excel(records, args.output_dir, args.filename)


if __name__ == "__main__":
    main()
