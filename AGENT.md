# Agent Handoff Guide (`AGENT.md`)

This repository contains high-throughput web scraping, sidebar-scrubbing, multi-brand smartphone model extraction, and Excel reporting pipelines.

## Environment & Paths
- **Working Directory**: `/home/omkar/Desktop/Scraper_Workbook/web`
- **Python Virtualenv**: `/home/omkar/Desktop/agent-reach/.venv/bin/python` (Python 3.12 with `curl_cffi`, `beautifulsoup4`, `openpyxl`, `pandas`, `rich`, `lxml`)
- **Input CSVs**: Stored in `data/` (gitignored)
- **SQLite Checkpoint DBs**: Stored in `output/` (gitignored)
- **Excel Reports**: Exported to `/home/omkar/Downloads/`

---

## Active Pipelines

### 1. Last 6 Months Pipeline (`scrape_last_6m_pipeline.py`)
- **Input**: `data/ai_source_performance_by_url_last_6_months.csv` (38,846 URLs)
- **Database**: `output/last_6m_mentions.db`
- **Output Excel**: `/home/omkar/Downloads/Last_6_Months_Mobile_Brands_Mentions.xlsx`
- **Brands Tracked**: `Motorola`, `Samsung`, `Vivo`, `POCO`, `OPPO`, `OnePlus`, `Realme`
- **Features**:
  - Warm-starts from prior SQLite DBs (`india_oct_mentions.db`, `australia_oct15_mentions.db`, `australia_mentions.db`, `crawl_mentions.db`).
  - Uses `curl_cffi` (`impersonate="chrome124"`) to bypass Cloudflare/anti-bot blocks.
  - Strips sidebar/widget/footer noise via `clean_sidebar_and_widgets()` from `reprocess_clean_sidebars.py`.
  - Extracts brand mention flag (`Yes`/`No`), total brand word frequency, canonicalized model names, per-model mention frequencies, and sanitized full text (capped at 32,000 chars for Excel).
- **Usage**:
  ```bash
  /home/omkar/Desktop/agent-reach/.venv/bin/python scrape_last_6m_pipeline.py --crawl --concurrency 40
  /home/omkar/Desktop/agent-reach/.venv/bin/python scrape_last_6m_pipeline.py --export
  ```

### 2. India October Pipeline (`scrape_india_oct_pipeline.py`)
- **Input**: `data/ai_source_performance_by_url_Oct_IND.csv` (27,294 URLs)
- **Database**: `output/india_oct_mentions.db`
- **Output Excel**: `/home/omkar/Downloads/India_Oct_Mobile_Brands_Mentions.xlsx`
- **Core Shared Classes**:
  - `MultiBrandModelExtractor`: Regex + span-overlap deduplication + canonicalization for all 7 brands.
  - `sanitize_xml()`: Strips W3C XML-invalid characters (`XML_INVALID_RE`) so `openpyxl`/`lxml` never fails on PDF/binary artifacts.

### 3. Sidebar & Widget Scrubber (`reprocess_clean_sidebars.py`)
- Strips persistent sidebar widgets, trending rails, and footer link clouds from:
  - `91mobiles.com` (`Popular Mobiles`, `Popular Phones`, `Related Articles`, `MORE STORIES`, etc.)
  - `gadgets360.com` (`Popular Mobile Brands`, `Popular`, `Latest` right-rail widgets)
  - `gsmarena.com` (`Phone finder`, `Top 10 by daily hits`)
  - `smartprix.com` (bottom category link clouds)
  - `gadgets.beebom.com` & `digit.in` (`Popular Mobiles`, `Trending Phones`, `Latest Phones`)
- Can be imported (`clean_sidebar_and_widgets(text, domain)`) or run standalone to scrub an existing DB and re-export Excel.

### 4. Quality Assurance (`qa_check_india_oct.py`)
- Validates 100% URL completeness (input CSV vs SQLite DB), scrape status breakdown, brand/model frequency integrity, control-character sanitization, and Excel workbook dimensions.

### 5. Prior Pipelines
- `scrape_australia_oct15_pipeline.py` / `scrape_australia_pipeline.py` / `scrape_mobile_mentions.py` / `scrape_sov_brands.py`
- `clean_scraper/` modular package

---

## Important Notes for Next Agent
- **Excel Cell Limit**: Always keep `sanitize_xml()` and the `[:32000]` character cap when writing `full_content` to `openpyxl`.
- **Static Column Widths**: Never compute column widths dynamically cell-by-cell on 27k–38k rows in `openpyxl`; use the static width tuples already defined in `export_excel_report()`.
- **Git**: Large `.db`, `.xlsx`, `.csv`, and `data/` / `output/` directories are excluded via `.gitignore`.
