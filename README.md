# Web

## `webscrape.py`: Firecrawl-style scraper (any URL → clean Markdown)

A local, free take on Firecrawl's `scrape` / `crawl` / `map` / `batch`:

- **Clean Markdown.** Headers, footers, navs, sidebars, cookie banners, ads and share
  widgets are removed (Firecrawl's `onlyMainContent`). Tables, code blocks (with language),
  lists and headings are kept. Every link and image URL is made absolute, tracking
  parameters (`utm_*`, `fbclid`…) are stripped, and base64 images are dropped.
- **Gets the page.** It uses HTTP with a real Chrome TLS fingerprint first, then switches
  to headless Chromium on its own when a page needs JavaScript or hits a bot wall.
- **Metadata** is Firecrawl-shaped: title, description, language, `og*`, `twitter*`,
  author, published/modified time, canonical, favicon, statusCode, sourceURL.
- **Formats:** `markdown`, `html` (cleaned), `rawHtml`, `links`, `screenshot`, `screenshot@fullPage`.
- **PDFs:** a PDF URL is converted to text.

```bash
PY=.venv/bin/python   # from scrapers/

# one page -> markdown on stdout
$PY web/webscrape.py scrape https://example.com
$PY web/webscrape.py scrape https://example.com --json                    # {success, data:{markdown, metadata}}
$PY web/webscrape.py scrape https://example.com -o web/output/page.md
$PY web/webscrape.py scrape https://example.com --formats markdown,links,screenshot
$PY web/webscrape.py scrape https://spa.example.com --wait-for 3000       # JS-heavy page
$PY web/webscrape.py scrape https://example.com --include-tags article --exclude-tags .comments
$PY web/webscrape.py scrape https://example.com --full-page               # keep nav/footer too
$PY web/webscrape.py scrape https://news.example.com/story --extractor article   # article body only

# many URLs (args and/or a text file, one per line)
$PY web/webscrape.py batch web/data/urls.txt --concurrency 20

# crawl a site: follows links under the start path, obeys robots.txt, uses the sitemap
$PY web/webscrape.py crawl https://docs.example.com/guide --limit 200 --max-depth 4
$PY web/webscrape.py crawl https://example.com --entire-domain --exclude-paths '^/tag/' '^/author/'

# map a site: list its URLs, no content
$PY web/webscrape.py map https://example.com
$PY web/webscrape.py map https://example.com --search pricing --json
```

`batch` and `crawl` write to `web/output/<batch|crawl-host>-<time>/`:
`pages/*.md` (one per page, with a `url`/`title` header), `pages.jsonl` (one
Firecrawl-style document per line), and `screenshots/` / `html/` when those formats are requested.

Run `$PY web/webscrape.py <command> -h` for every option.

**From Python:**
```python
import sys; sys.path.insert(0, "scrapers/web")
from clean_scraper import CleanScraperEngine
res = CleanScraperEngine().scrape_sync("https://example.com")
print(res.markdown, res.metadata)
```

**Not included** (Firecrawl cloud features): LLM `extract`/JSON-schema extraction, click/type
browser actions, rotating proxies. Sites with heavy bot protection (e.g. Cloudflare Turnstile)
may still block it.

## Mention crawlers: Samsung / Motorola model mentions across a URL list
Input is a CSV in `web/data/` with a `Source` column (URLs). The optional columns
`Citations (Change)` and `Citations (Date Range)` are carried through.
Results are checkpointed in SQLite, so runs can resume, and exported to Excel in `web/output/`.

| Script | Purpose |
|---|---|
| `scrape_mobile_mentions.py` | Main crawler (Crawl4AI). Defines the model extractor, DB and Excel report the others reuse. |
| `scrape_australia_pipeline.py` | Same for the Australia URL list, using `curl_cffi` (faster, no browser). |
| `rescraping_91mobiles.py` | Re-fetches 91mobiles.com rows that Cloudflare blocked and updates the main DB. |

```bash
$PY web/scrape_mobile_mentions.py --csv "web/data/All Source URL 30K+.csv" --limit 50
$PY web/scrape_mobile_mentions.py --status
$PY web/scrape_mobile_mentions.py --export-only
$PY web/scrape_australia_pipeline.py --csv web/data/Australia_Source_URL_Sep23.csv
$PY web/rescraping_91mobiles.py
```

**Needs:** `playwright install chromium` and `crawl4ai-setup` (both run by `setup.sh`).
# Scraper-Motorola
