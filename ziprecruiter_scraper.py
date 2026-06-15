#!/usr/bin/env python3
"""
ZipRecruiter India Job Scraper
Scrapes software engineer jobs, filters for 0–1 year experience level.
Saves results to Excel.
"""

import sys
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import random
import re
import json
from datetime import datetime

# ── Config ───────────────────────────────────────────────────────────────────
BASE_URL = "https://www.ziprecruiter.in/jobs/search"
QUERY    = "software engineer"
START_PAGE = 1       # change to 3 if you want to start from page 3
MAX_PAGES  = 500       # upper bound; stops early if no more pages
OUTPUT_FILE = "ziprecruiter_0_1yr_jobs.xlsx"

# ── Experience filtering ───────────────────────────────────────────────────────
# We do NOT keyword-match blindly (that wrongly kept "mentor JUNIOR devs" senior
# roles). Strategy: (1) reject senior-sounding titles, (2) extract the actual
# REQUIRED years of experience from the JD and accept only if the minimum is <= 1,
# (3) if no number is stated, fall back to explicit entry-level phrases.

# Titles that are never 0–1 yr roles.
SENIOR_TITLE = re.compile(
    r"\b(senior|sr\.?|lead|principal|staff|architect|manager|"
    r"head|director|vp|sme|expert|ii|iii|iv|v)\b", re.I)

# Explicit entry-level phrases (used only when JD states no numeric requirement).
ENTRY_PHRASES = [
    r"(?<!\d)0\s*(?:[-–]|to)\s*1\s*years?",        # 0-1 year
    r"(?<!\d)0\s*(?:[-–]|to)\s*2\s*years?",        # 0-2 years (spec allows)
    r"\bfreshers?\b",
    r"fresh\s*graduates?",
    r"entry[\s-]?level",
    r"graduate\s*(?:engineer|trainee)",
    r"\btrainee\b",
    r"campus\s*(?:hire|recruit|placement)",
    r"recently\s*graduated",
    r"less\s*than\s*(?:1|one)\s*years?",
    r"no\s*(?:prior\s*)?experience\s*(?:required|needed)",
    r"(?<!\d)0\s*years?\s*(?:of\s*)?experience",
]
ENTRY_RE = [re.compile(p, re.I) for p in ENTRY_PHRASES]

# Patterns that capture a REQUIRED years-of-experience figure. Each returns the
# minimum number of years the role demands.
_REQ_PATTERNS = [
    # ranges: "2-4 years", "2 to 5 years"  -> min = first number
    (re.compile(r"(\d{1,2})\s*(?:[-–]|to)\s*\d{1,2}\s*\+?\s*years?", re.I), 1),
    # "5+ years", "5 plus years"           -> min = the number
    (re.compile(r"(\d{1,2})\s*(?:\+|plus)\s*years?", re.I), 1),
    # "minimum/at least 3 years"           -> min = the number
    (re.compile(r"(?:minimum|min\.?|at\s*least|atleast)\s*(?:of\s*)?(\d{1,2})\s*\+?\s*years?", re.I), 1),
    # "3 years of experience"              -> min = the number
    (re.compile(r"(\d{1,2})\s*\+?\s*years?\s+(?:of\s+)?(?:relevant\s+|hands[-\s]on\s+|work\s+|professional\s+)?experience", re.I), 1),
]

def required_min_years(text: str):
    """Return the smallest required-years figure stated in the JD, or None."""
    mins = []
    for rx, grp in _REQ_PATTERNS:
        for m in rx.finditer(text):
            try:
                n = int(m.group(grp))
            except (ValueError, TypeError):
                continue
            # Ignore implausible figures — e.g. company boilerplate like
            # "30 years of experience in the industry" is not a candidate req.
            if 0 <= n <= 15:
                mins.append(n)
    return min(mins) if mins else None

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate",
    "Connection": "keep-alive",
    "Referer": "https://www.ziprecruiter.in/",
}

session = requests.Session()
session.headers.update(HEADERS)

# ── Helpers ───────────────────────────────────────────────────────────────────

def random_delay(low=1.5, high=3.5):
    time.sleep(random.uniform(low, high))

def is_entry_level(jd_text: str, title: str = "") -> bool:
    """Return True only if the role genuinely targets 0–1 yr experience.

    Logic:
      1. Reject senior-sounding titles outright.
      2. If the JD states a numeric experience requirement, accept only when the
         minimum is <= 1 year.
      3. If no number is stated, accept only on an explicit entry-level phrase
         (junior counts only when it is in the TITLE, not "mentor junior devs").
    """
    if title and SENIOR_TITLE.search(title):
        return False

    yrs = required_min_years(jd_text)
    if yrs is not None:
        # Strict fresher rule: the role must require a MINIMUM of 0 years.
        # "1-3 years", "1+ years", "2+ years" all demand prior experience -> reject.
        return yrs == 0

    # No numeric requirement stated — rely on explicit entry-level signals.
    if title and re.search(r"\b(junior|jr\.?|intern|associate)\b", title, re.I):
        return True
    for rx in ENTRY_RE:
        if rx.search(jd_text):
            return True
    return False

def get_listing_page(page_num: int):
    """Fetch the search results page and return BeautifulSoup object."""
    params = {"q": QUERY, "page": page_num}
    try:
        resp = session.get(BASE_URL, params=params, timeout=15)
        resp.raise_for_status()
        return BeautifulSoup(resp.text, "html.parser")
    except Exception as e:
        print(f"  [!] Error fetching page {page_num}: {e}")
        return None

def parse_job_links(soup) -> list:
    """Extract job title, company, location, short desc + URL from listing page.

    ZipRecruiter India listing structure:
      <li class="job-listing">
        <a class="jobList-title job-link" href="/jobs/<id>-...">...title...</a>
        <ul class="jobList-introMeta"><li>Company</li><li>Location</li></ul>
        <div class="jobList-description">short desc</div>
    """
    jobs = []
    seen = set()
    for card in soup.select("li.job-listing"):
        a = card.select_one("a.jobList-title")
        if not a:
            continue
        href = a.get("href", "")
        title = a.get_text(strip=True)
        if not href or not title:
            continue
        if href.startswith("/"):
            href = "https://www.ziprecruiter.in" + href
        if href in seen:
            continue
        seen.add(href)

        meta = card.select("ul.jobList-introMeta > li")
        company = meta[0].get_text(strip=True) if len(meta) >= 1 else ""
        location = meta[1].get_text(strip=True) if len(meta) >= 2 else ""
        short_desc_el = card.select_one(".jobList-description")
        short_desc = short_desc_el.get_text(" ", strip=True) if short_desc_el else ""

        jobs.append({
            "title": title,
            "company": company,
            "location": location,
            "short_desc": short_desc,
            "url": href,
        })
    return jobs

def get_job_detail(job: dict) -> dict:
    """Fetch a job detail page and extract full JD info.

    `job` is the dict from parse_job_links (title/company/location/url/short_desc).
    Detail page selectors:
      h1.u-textH2 (title), .jobDetail-headerIntro (company/location), .job-body (JD)
    """
    url = job["url"]
    # Sensible fallbacks from the listing card
    title    = job.get("title", "")
    company  = job.get("company", "")
    location = job.get("location", "")
    try:
        random_delay(1.5, 3.5)
        resp = session.get(url, timeout=20)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")

        intro = soup.select_one(".jobDetail-headerIntro")
        if intro:
            h1 = intro.select_one("h1")
            if h1 and h1.get_text(strip=True):
                title = h1.get_text(strip=True)
            comp_el = intro.select_one(".text-primary strong, .text-primary")
            if comp_el and comp_el.get_text(strip=True):
                company = comp_el.get_text(strip=True)
            loc_el = intro.select_one("i.fa-map-marker-alt")
            if loc_el and loc_el.parent:
                loc_txt = loc_el.parent.get_text(" ", strip=True)
                if loc_txt:
                    location = loc_txt

        # JD body
        jd_el = soup.select_one(".job-body")
        jd_text = (jd_el.get_text(separator="\n", strip=True)
                   if jd_el else job.get("short_desc", ""))

        entry_level = is_entry_level(jd_text, title)

        # Experience line — prefer the line stating the actual year requirement,
        # else an explicit entry-level phrase, else any line mentioning experience.
        exp_line = ""
        fallback = ""
        for line in jd_text.splitlines():
            line = line.strip()
            if not line:
                continue
            if required_min_years(line) is not None or any(rx.search(line) for rx in ENTRY_RE):
                exp_line = line
                break
            if not fallback and re.search(r"experience", line, re.IGNORECASE):
                fallback = line
        if not exp_line:
            exp_line = fallback

        return {
            "title": title,
            "company": company,
            "location": location,
            "experience_line": exp_line,
            "jd_snippet": jd_text[:800],
            "url": url,
            "entry_level": entry_level,
        }
    except Exception as e:
        return {
            "title": title, "company": company, "location": location,
            "experience_line": "", "jd_snippet": f"Error: {e}",
            "url": url, "entry_level": False,
        }

# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    all_entry_jobs = []
    total_seen   = 0
    total_pages  = 0

    print(f"Starting ZipRecruiter India scraper — query: '{QUERY}'")
    print(f"Pages: {START_PAGE} → {MAX_PAGES} (stops early if no more results)\n")

    for page_num in range(START_PAGE, MAX_PAGES + 1):
        print(f"── Page {page_num} ──────────────────────────")
        soup = get_listing_page(page_num)
        if soup is None:
            print("  Skipping (fetch error).")
            random_delay(5, 10)  # back off on error
            continue

        # Check if we've run out of pages
        no_results = soup.find(string=re.compile(r"no (jobs|results) found", re.I))
        if no_results:
            print("  No more results found. Stopping.")
            break

        job_links = parse_job_links(soup)
        if not job_links:
            print("  No job links found on this page. Stopping.")
            break

        print(f"  Found {len(job_links)} listings. Checking each...")
        total_pages += 1

        for i, job in enumerate(job_links, 1):
            total_seen += 1
            detail = get_job_detail(job)

            if detail["entry_level"]:
                all_entry_jobs.append(detail)
                print(f"    ✓ [{i}/{len(job_links)}] ENTRY LEVEL → {detail['title']} @ {detail['company']}")
            else:
                print(f"    · [{i}/{len(job_links)}] skipped  → {detail['title']}")

        print(f"  [Page {page_num} done] Entry-level so far: {len(all_entry_jobs)} / {total_seen} total\n")

        # Save checkpoint every 5 pages
        if total_pages % 5 == 0 and all_entry_jobs:
            _save(all_entry_jobs, checkpoint=True)

        random_delay(2, 4)   # polite delay between pages

    print(f"\n{'='*50}")
    print(f"DONE. Pages scraped: {total_pages} | Jobs seen: {total_seen}")
    print(f"Entry-level jobs found: {len(all_entry_jobs)}")

    if all_entry_jobs:
        _save(all_entry_jobs)
        print(f"Saved to: {OUTPUT_FILE}")
    else:
        print("No entry-level jobs found.")

def _save(jobs: list, checkpoint=False):
    df = pd.DataFrame(jobs, columns=[
        "title", "company", "location", "experience_line",
        "jd_snippet", "url", "entry_level"
    ])
    df.rename(columns={
        "title": "Job Title",
        "company": "Company",
        "location": "Location",
        "experience_line": "Experience Line",
        "jd_snippet": "Full JD Snippet (first 800 chars)",
        "url": "Job URL",
        "entry_level": "Entry Level (0-1yr)",
    }, inplace=True)

    fname = OUTPUT_FILE
    if checkpoint:
        fname = OUTPUT_FILE.replace(".xlsx", "_checkpoint.xlsx")

    with pd.ExcelWriter(fname, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Entry Level Jobs")
        ws = writer.sheets["Entry Level Jobs"]
        # Auto-width columns
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

if __name__ == "__main__":
    main()