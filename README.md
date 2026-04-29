# JobScout24 Scraper

A friendly Python tool that collects job listings from [JobScout24.ch](https://www.jobscout24.ch), cleans them up, and exports Excel- and CSV-ready files for analysis, filtering, or import into your own job database.

Built for people who want **structured Swiss job data** without manual copy-paste — especially useful for IT roles, market research, and job-matching projects.

---

## What does it do?

In plain terms, this scraper:

1. **Searches JobScout24** using a keyword you choose (for example `IT`).
2. **Visits each job page** and extracts title, company, location, workload, description, categories, skills, and more.
3. **Detects expired listings** so jobs that show “Ad has expired” are marked correctly — not flagged as scraping errors.
4. **Removes duplicates** when the same job appears in multiple searches or subcategories.
5. **Tracks changes over time** — active, updated, or removed jobs between runs.
6. **Exports clean files** optimized for Swiss/German Excel (UTF-8 with semicolon delimiter).

You get one row per job, with quality fields so you can filter what still needs a human look.

---

## Why use it?

| Goal | How this helps |
|------|----------------|
| Job market analysis | Filter by city, canton, workload, category, skills |
| Building a job database | Stable IDs, canonical URLs, content hashes |
| Excel workflows | Multi-sheet `.xlsx` with autofilter and frozen headers |
| Reliable data | Expired listings separated from real extraction issues |

For details on columns and IDs, see [DATA_MODEL.md](DATA_MODEL.md).

---

## Requirements

- Python **3.10+** (3.12 recommended)
- Internet connection
- Windows, macOS, or Linux

---

## Quick start

### 1. Clone the repository

```bash
git clone https://github.com/Haseeb536/jobscout24-scraper.git
cd jobscout24-scraper
```

### 2. Create a virtual environment (recommended)

**Windows (PowerShell):**

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv venv
source venv/bin/activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Set your search keyword

Edit `keyword.txt`. The **first non-comment line** is used as the JobScout24 search term:

```text
# Examples: IT, healthcare, sales, software engineer
IT
```

### 5. Run the scraper

```bash
python Scrapper.py
```

Results are written to the `output/` folder.

---

## Common commands

| Command | What it does |
|---------|----------------|
| `python Scrapper.py` | Full scrape for the keyword in `keyword.txt` |
| `python Scrapper.py --test` | Process only 10 jobs (good for a quick check) |
| `python Scrapper.py --reexport` | Rebuild exports from cached data (no new scraping) |

---

## Output files

After a run, check the `output/` folder:

| File | Description |
|------|-------------|
| `job_postings.xlsx` | Main workbook: **Cleaned Jobs**, **Quality Report**, **Needs Review** |
| `job_postings.csv` | Same data as CSV (UTF-8-SIG, `;` delimiter — opens correctly in Swiss Excel) |
| `quality_report.csv` | Summary statistics |
| `needs_review.csv` | Jobs that may need manual review (excludes expired listings) |

Local cache files (`scrape_items_cache.json`, `scraper_state.json`) are created in the project root during runs. They are **not** meant for Git — see `.gitignore`.

---

## Features at a glance

- Structured fields: location, workload, employment type, categories, skills, remote type
- **Expired listing detection** (`page_status`, `listing_status`, `is_expired`)
- Subcategory search merge with strict deduplication
- City/canton normalization for Switzerland
- Incremental saves — progress is kept if a run stops early
- Resume support via local cache

---

## Configuration tips

- **`keyword.txt`** — change the search topic; clear cache files if you switch keywords completely.
- **`Scrapper.py`** — top of file has settings like `MAX_JOBS`, `REQUEST_DELAY`, and `SCRAPE_SUBCATEGORIES`.
- **`ENABLE_LOCATION_GEOCODE`** — optional OpenStreetMap fallback for location (off by default, slower).

---

## Project structure

```
jobscout24-scraper/
├── Scrapper.py          # Main scraper script
├── keyword.txt          # Your search keyword
├── requirements.txt     # Python dependencies
├── DATA_MODEL.md        # Column and ID documentation
├── output/              # Generated exports (empty in repo)
└── README.md
```

---

## Responsible use

- Use reasonable delays between requests (defaults are conservative).
- Respect [JobScout24’s terms of use](https://www.jobscout24.ch) and applicable laws.
- This project is for **personal and educational use**. You are responsible for how you use the data.

---

## Troubleshooting

**Excel file is locked**  
Close `job_postings.xlsx` in Excel, then run `--reexport`.

**CAPTCHA or access blocked**  
Wait and try again later; avoid running too many parallel requests.

**Old keyword mixed with new jobs**  
Delete `scrape_items_cache.json`, `scrape_progress.json`, and `scraper_state.json`, then scrape again.

**Many jobs marked expired**  
Normal — JobScout24 search can list jobs whose detail page has already expired. They are labeled, not treated as errors.

---

## Author

**[Haseeb536](https://github.com/Haseeb536)** on GitHub

If this project helps you, a star on the repo is always appreciated.

---

## License

MIT — see [LICENSE](LICENSE).
