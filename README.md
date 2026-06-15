# ZipRecruiter India — Entry-Level Job Scraper

A Python scraper that collects **software engineer** job postings from
[ziprecruiter.in](https://www.ziprecruiter.in), filters them down to genuine
**0–1 year experience (fresher / entry-level)** roles, and exports the result to
a formatted Excel spreadsheet.

---

## What it does

- Walks the ZipRecruiter India search results for the query `software engineer`,
  page by page.
- Opens each job's detail page and reads the full job description (JD).
- Applies a deliberately **strict** entry-level filter (see *How it works*) so
  that senior roles disguised with words like *"mentor junior devs"* are not
  wrongly included.
- Writes every matching job to `ziprecruiter_0_1yr_jobs.xlsx` with columns:
  Job Title, Company, Location, Experience Line, JD snippet, and Job URL.
- Saves a `_checkpoint.xlsx` every 5 pages so a long run is never lost.

---

## Requirements

- Python 3.8+
- Packages:

```bash
pip install requests beautifulsoup4 pandas openpyxl
```

---

## How to run

```bash
python ziprecruiter_scraper.py
```

That's it — there are no command-line arguments. Configuration lives in the
`# ── Config ──` block near the top of `ziprecruiter_scraper.py`:

| Setting       | Default                          | Meaning                                            |
|---------------|----------------------------------|----------------------------------------------------|
| `QUERY`       | `"software engineer"`            | Search term sent to ZipRecruiter.                  |
| `START_PAGE`  | `1`                              | First results page to scrape.                      |
| `MAX_PAGES`   | `500`                            | Upper bound; the run stops early when results end. |
| `OUTPUT_FILE` | `ziprecruiter_0_1yr_jobs.xlsx`   | Excel file the results are written to.             |

The run prints live progress to the console (✓ = kept, · = skipped) and a final
summary of how many entry-level jobs were found.

---

## How it works

### Pipeline

```
search page  ──▶ parse_job_links()  ──▶ list of {title, company, location, url}
   │                                          │
   │                                          ▼
   │                              get_job_detail()  (fetch full JD page)
   │                                          │
   │                                          ▼
   │                              is_entry_level(jd_text, title)
   │                                          │
   └── next page ◀── checkpoint save ◀── keep if True ──▶ Excel
```

### The entry-level filter (the core logic)

Naive keyword matching fails badly here — a senior posting may say *"you will
mentor junior developers"*. The scraper instead uses a three-step rule in
`is_entry_level()`:

1. **Reject senior titles outright.** Titles matching `senior / sr / lead /
   principal / staff / architect / manager / II / III …` are dropped immediately.
2. **Trust the stated number.** `required_min_years()` scans the JD for an
   actual experience requirement (`"2–4 years"`, `"5+ years"`, `"minimum 3
   years"`, `"3 years of experience"`). If a number is found, the role is kept
   **only when the minimum is 0 years** — anything demanding 1+ years of prior
   experience is rejected.
3. **Fall back to phrases.** If the JD states no number, the role is kept only on
   an explicit entry-level signal: `fresher`, `entry-level`, `graduate trainee`,
   `0–1 years`, etc., or a `junior / intern / associate` keyword **in the title**.

Implausible figures (e.g. *"30 years in the industry"* boilerplate) are ignored
by clamping accepted numbers to the 0–15 range.

### Politeness / anti-blocking

- A browser-like `User-Agent` and header set, reused via a single
  `requests.Session`.
- Randomised delays (`random_delay`) between every detail fetch and every page.
- Exponential-ish back-off (5–10 s) when a page fetch errors.

### Output

`_save()` builds a `pandas` DataFrame, renames columns to human-readable
headers, and writes an `.xlsx` via `openpyxl`, auto-sizing each column width.

---

## System design notes

- **Single-threaded by design.** Requests are sequential with delays to stay
  polite and avoid rate-limiting/IP blocks; raw speed is not the goal.
- **HTML parsing is selector-based.** Listing and detail pages are parsed with
  CSS selectors tuned to ZipRecruiter India's markup (`li.job-listing`,
  `a.jobList-title`, `.job-body`, `.jobDetail-headerIntro`). If the site changes
  its HTML, update these selectors in `parse_job_links()` / `get_job_detail()`.
- **Failure isolation.** A failed page is skipped (with back-off) rather than
  crashing the run; a failed detail fetch returns a row marked non-entry-level
  with the error captured in the JD snippet.
- **Resumable.** Checkpoint files every 5 pages mean partial results survive an
  interruption.

---

## Project files

| File                       | Purpose                                              |
|----------------------------|------------------------------------------------------|
| `ziprecruiter_scraper.py`  | **The scraper.** This is the program you run.        |
| `ziprecruiter_page.html`   | Saved sample listing page (used while developing selectors). |
| `detail.html`              | Saved sample detail page.                            |
| `inspect*.py`, `test_*.py`, `val*.py`, `trig*.py`, etc. | One-off scratch/diagnostic scripts used while building the filter; not needed to run the scraper. |
| `scraper_run.log`          | Captured output from a previous run.                 |

---

## Disclaimer

This scraper is for personal/educational use. Respect ZipRecruiter's Terms of
Service and `robots.txt`, and keep request rates polite.
