# Job Scraper Data Model

This document explains how the structured JobScout24 scraper output is built for future WordPress customer matching.

---

## Duplicate prevention

Each job is deduplicated using keys in this priority order:

1. **`source + source_job_uuid`** — e.g. `jobscout24_49e40567-4109-4acc-aa1a-fad2fa43b564`
2. **`canonical_job_url`** — normalized URL without tracking parameters
3. **Fallback:** normalized `job_title + company + city` (only when no UUID is available)

The scraper keeps **one row per job** in cache and export. If the same job appears again on a later run, it updates the existing record instead of creating a duplicate row.

Future WordPress matching should use:

`user_id + internal_job_id` (unique per customer per job)

---

## UUID extraction from URL

JobScout24 job URLs follow this pattern:

```
https://www.jobscout24.ch/en/job/{uuid}/
```

The scraper extracts the UUID with:

```python
re.search(r"/en/job/([a-f0-9-]{8,})/?", url)
```

Then builds:

| Field | Example |
|-------|---------|
| `source` | `jobscout24` |
| `source_job_uuid` | `49e40567-4109-4acc-aa1a-fad2fa43b564` |
| `internal_job_id` | `jobscout24_49e40567-4109-4acc-aa1a-fad2fa43b564` |

If the URL has no UUID, the numeric `data-job-id` from the page is used as fallback.

---

## Canonical URL

Tracking parameters are removed. The path is normalized to end with `/`:

```
https://www.jobscout24.ch/en/job/abc-123/?utm_source=google
→ https://www.jobscout24.ch/en/job/abc-123/
```

This improves duplicate detection when the same job appears with different tracking links.

---

## Removed and updated job detection

Jobs are **never deleted** from the export when they disappear from JobScout24.

| Status | Meaning |
|--------|---------|
| `active` | Job is currently listed and unchanged since last run |
| `updated` | Same `internal_job_id` but `content_hash` changed |
| `removed` | Job was seen before but not found in the latest scrape |

**Dates:**

- `first_seen_date` — set when the job is first discovered
- `last_seen_date` — updated every time the job is found again
- `scraped_date` — timestamp of the current export row

**Content hash** is SHA-256 (first 16 chars) of:

`job_title | company | location_raw | workload_min | workload_max | full_description_raw`

If the hash changes for the same `internal_job_id`, status becomes `updated`.

---

## Excel / CSV columns

| Column | Description |
|--------|-------------|
| `internal_job_id` | Stable unique ID for matching (`jobscout24_{uuid}`) |
| `source` | Job board source (`jobscout24`) |
| `source_job_uuid` | UUID from job URL |
| `job_url` | Original listing URL |
| `canonical_job_url` | Clean URL without tracking params |
| `job_title` | Job title |
| `company` | Employer name |
| `is_recruiter` | `yes` / `no` / `unknown` |
| `company_type` | `recruiter` / `company` / `unknown` |
| `location_raw` | Raw location text |
| `city` | Parsed city |
| `canton` | Swiss canton code or `unknown` |
| `postal_code` | 4-digit Swiss PLZ or `unknown` |
| `remote_type` | `on-site` / `hybrid` / `remote` / `unknown` |
| `workload_raw` | Raw percentage text (e.g. `80-100%`) |
| `workload_min` | Minimum workload % |
| `workload_max` | Maximum workload % |
| `employment_type` | Normalized type (see scraper) |
| `main_category` | Main search category (from keyword) |
| `sub_category` | Sub-category from tags/title |
| `position_level` | e.g. junior, senior, manager |
| `language` | `de` / `fr` / `it` / `en` / `unknown` |
| `publication_date` | Job posting date |
| `application_deadline` | Deadline if available |
| `start_date` | Start date if mentioned |
| `full_description_raw` | Complete plain-text description |
| `tasks_raw` | Tasks section if parsed |
| `requirements_raw` | Requirements section if parsed |
| `benefits_raw` | Benefits section if parsed |
| `contact_person` | Contact name |
| `contact_email` | Contact email |
| `first_seen_date` | First discovery timestamp |
| `last_seen_date` | Last seen timestamp |
| `scraped_date` | Current scrape timestamp |
| `status` | `active` / `updated` / `removed` |
| `content_hash` | Hash for change detection |
| `extraction_confidence` | 0–100 quality score |
| `needs_review` | `yes` if important fields missing |
| `missing_fields` | Comma-separated list of missing fields |

Missing values use **`unknown`** instead of empty cells where possible.

---

## Test run

```bash
python Scrapper.py --test
```

Scrapes 5 jobs and writes structured output to `output/job_postings.xlsx` and `output/job_postings.csv`.

Full scrape:

```bash
python Scrapper.py
```

Re-export from cache without re-scraping:

```bash
python Scrapper.py --reexport
```

---

## Access restrictions

The scraper only reads **public** job listing pages. If JobScout24 returns HTTP 403/429 or a CAPTCHA/login wall, the scraper **stops immediately** and prints a message instead of bypassing restrictions.
