# -*- coding: utf-8 -*-
"""
Firecrawl-style CLI.

  scrape URL      one page -> markdown (stdout) or --json / --output
  batch FILE|URL  many pages -> output/batch-<time>/  (one .md per page + pages.jsonl)
  crawl URL       follow links across a site -> output/crawl-<host>-<time>/
  map URL         list a site's URLs (sitemaps + links), no content

Run from scrapers/web:   ../.venv/bin/python -m clean_scraper scrape https://example.com
or from anywhere:        scrapers/.venv/bin/python scrapers/web/webscrape.py scrape https://example.com
"""

import argparse
import asyncio
import json
import re
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

from loguru import logger

from .crawler import CrawlOptions, crawl, map_site
from .engine import FORMATS, CleanScraperEngine, ScrapeOptions, ScrapeResult

WEB_DIR = Path(__file__).resolve().parent.parent
OUTPUT_DIR = WEB_DIR / "output"
COMMANDS = ("scrape", "batch", "crawl", "map")


# ------------------------------------------------------------------ helpers
def _scrape_args(p: argparse.ArgumentParser):
    g = p.add_argument_group("page options (same meaning as Firecrawl's scrape options)")
    g.add_argument("--formats", default="markdown",
                   help=f"comma list of {', '.join(FORMATS)} (default: markdown)")
    g.add_argument("--full-page", dest="only_main_content", action="store_false",
                   help="keep headers/footers/navs (Firecrawl onlyMainContent=false)")
    g.add_argument("--include-tags", nargs="+", default=[], metavar="CSS", help="keep only these selectors")
    g.add_argument("--exclude-tags", nargs="+", default=[], metavar="CSS", help="drop these selectors")
    g.add_argument("--wait-for", type=int, default=0, metavar="MS", help="extra wait after load (forces browser)")
    g.add_argument("--wait-selector", metavar="CSS", help="wait until this selector appears (forces browser)")
    g.add_argument("--mobile", action="store_true", help="mobile user agent + viewport")
    g.add_argument("--header", action="append", default=[], metavar="K:V", help="extra request header")
    g.add_argument("--extractor", choices=["full", "article"], default="full",
                   help="full = whole main content (default); article = trafilatura article body only")
    mode = g.add_mutually_exclusive_group()
    mode.add_argument("--dynamic", action="store_true", help="always render with headless browser")
    mode.add_argument("--static", action="store_true", help="never launch a browser")
    p.add_argument("--timeout", type=float, default=30.0, help="seconds per page (default 30)")


def _options(a) -> ScrapeOptions:
    formats = [f.strip() for f in a.formats.split(",") if f.strip()]
    bad = [f for f in formats if f not in FORMATS]
    if bad:
        sys.exit(f"unknown format(s): {bad}. Choose from {FORMATS}")
    headers = {}
    for h in a.header:
        k, _, v = h.partition(":")
        headers[k.strip()] = v.strip()
    return ScrapeOptions(
        formats=formats,
        only_main_content=a.only_main_content,
        include_tags=a.include_tags,
        exclude_tags=a.exclude_tags,
        mode="dynamic" if a.dynamic else "static" if a.static else "auto",
        wait_for=a.wait_for,
        wait_selector=a.wait_selector,
        mobile=a.mobile,
        headers=headers,
        extractor=a.extractor,
    )


def _slug(url: str, max_len: int = 120) -> str:
    p = urlparse(url)
    s = re.sub(r"[^A-Za-z0-9]+", "_", f"{p.netloc}{p.path}{('_' + p.query) if p.query else ''}").strip("_")
    return (s or "index")[:max_len]


def _write_page(out_dir: Path, res: ScrapeResult, formats) -> Path:
    name = _slug(res.url)
    md_path = out_dir / "pages" / f"{name}.md"
    md_path.parent.mkdir(parents=True, exist_ok=True)
    front = [f"url: {res.metadata.get('url', res.url)}"]
    if res.title:
        front.append(f"title: {json.dumps(res.title, ensure_ascii=False)}")
    md_path.write_text("---\n" + "\n".join(front) + "\n---\n\n" + res.markdown, encoding="utf-8")
    if res.screenshot:
        (out_dir / "screenshots").mkdir(exist_ok=True)
        (out_dir / "screenshots" / f"{name}.png").write_bytes(res.screenshot)
    if "html" in formats and res.html:
        (out_dir / "html").mkdir(exist_ok=True)
        (out_dir / "html" / f"{name}.html").write_text(res.html, encoding="utf-8")
    return md_path


async def _collect(results, out_dir: Path, formats, total=None):
    """Write each result as it arrives; pages.jsonl holds the Firecrawl-style documents."""
    out_dir.mkdir(parents=True, exist_ok=True)
    ok = fail = 0
    with open(out_dir / "pages.jsonl", "a", encoding="utf-8") as jl:
        async for res in results:
            if res.success and res.markdown.strip():
                ok += 1
                _write_page(out_dir, res, formats)
                logger.info(f"[{ok + fail}{'/' + str(total) if total else ''}] ok ({res.fetch_method}) {res.url}")
            else:
                fail += 1
                logger.warning(f"[{ok + fail}{'/' + str(total) if total else ''}] FAIL {res.url}: {res.error or 'empty page'}")
            doc = {"success": res.success, **res.to_dict(formats)}
            jl.write(json.dumps(doc, ensure_ascii=False) + "\n")
    logger.info(f"Done: {ok} ok, {fail} failed -> {out_dir}")


def _stamp() -> str:
    return time.strftime("%Y%m%d-%H%M%S")


# ----------------------------------------------------------------- commands
async def cmd_scrape(a):
    opts = _options(a)
    engine = CleanScraperEngine(timeout=a.timeout)
    try:
        res = await engine.scrape(a.url, opts)
    finally:
        await engine.close()

    shot_path = None
    if res.screenshot:
        shot_path = Path(a.output).with_suffix(".png") if a.output else OUTPUT_DIR / f"{_slug(res.url)}.png"
        shot_path.parent.mkdir(parents=True, exist_ok=True)
        shot_path.write_bytes(res.screenshot)

    if a.json:
        doc = {"success": res.success, "data": res.to_dict(opts.formats)}
        if shot_path:
            doc["data"]["screenshot"] = str(shot_path)
        text = json.dumps(doc, ensure_ascii=False, indent=2)
    else:
        if not res.success and not res.markdown:
            logger.error(f"Failed: {res.url}: {res.error}")
            sys.exit(1)
        parts = []
        if "markdown" in opts.formats:
            parts.append(res.markdown)
        if "links" in opts.formats:
            parts.append("\n".join(res.links) + "\n")
        if "html" in opts.formats:
            parts.append(res.html)
        if "rawHtml" in opts.formats:
            parts.append(res.raw_html)
        text = "\n".join(parts)

    if a.output:
        Path(a.output).parent.mkdir(parents=True, exist_ok=True)
        Path(a.output).write_text(text, encoding="utf-8")
        logger.info(f"Saved {a.output} ({res.fetch_method}, HTTP {res.status_code})")
    else:
        sys.stdout.write(text)
    if shot_path:
        logger.info(f"Screenshot: {shot_path}")
    if not res.success:
        sys.exit(1)


async def cmd_batch(a):
    urls = []
    for item in a.inputs:
        if Path(item).is_file():
            urls += [l.strip() for l in Path(item).read_text(encoding="utf-8").splitlines()
                     if l.strip() and not l.lstrip().startswith("#")]
        else:
            urls.append(item)
    urls = list(dict.fromkeys(urls))
    opts = _options(a)
    out_dir = Path(a.output_dir) if a.output_dir else OUTPUT_DIR / f"batch-{_stamp()}"
    engine = CleanScraperEngine(timeout=a.timeout)
    try:
        await _collect(engine.scrape_batch(urls, concurrency=a.concurrency, options=opts), out_dir,
                       opts.formats, total=len(urls))
    finally:
        await engine.close()


async def cmd_crawl(a):
    opts = _options(a)
    co = CrawlOptions(
        limit=a.limit, max_depth=a.max_depth, include_paths=a.include_paths, exclude_paths=a.exclude_paths,
        entire_domain=a.entire_domain, include_subdomains=a.subdomains, allow_external=a.external,
        use_sitemap=not a.ignore_sitemap, ignore_query_params=a.ignore_query_params,
        respect_robots=not a.ignore_robots, concurrency=a.concurrency, delay=a.delay,
    )
    host = urlparse(a.url if "://" in a.url else "https://" + a.url).netloc
    out_dir = Path(a.output_dir) if a.output_dir else OUTPUT_DIR / f"crawl-{host}-{_stamp()}"
    engine = CleanScraperEngine(timeout=a.timeout)
    try:
        await _collect(crawl(a.url, co, opts, engine), out_dir, opts.formats)
    finally:
        await engine.close()


async def cmd_map(a):
    urls = await map_site(a.url, search=a.search, limit=a.limit, include_subdomains=a.subdomains,
                          use_sitemap=not a.ignore_sitemap, sitemap_only=a.sitemap_only)
    text = json.dumps({"success": True, "links": urls}, indent=2) if a.json else "\n".join(urls) + "\n"
    if a.output:
        Path(a.output).parent.mkdir(parents=True, exist_ok=True)
        Path(a.output).write_text(text, encoding="utf-8")
        logger.info(f"{len(urls)} URLs -> {a.output}")
    else:
        sys.stdout.write(text)


# --------------------------------------------------------------------- main
def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(prog="clean_scraper", description="Firecrawl-style web scraper: clean markdown from any URL.")
    ap.add_argument("-v", "--verbose", action="store_true")
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("scrape", help="scrape one URL")
    s.add_argument("url")
    s.add_argument("--json", action="store_true", help="print Firecrawl-style JSON {success, data:{markdown, metadata, ...}}")
    s.add_argument("-o", "--output", help="write to this file instead of stdout")
    _scrape_args(s)

    b = sub.add_parser("batch", help="scrape many URLs (args and/or text files with one URL per line)")
    b.add_argument("inputs", nargs="+")
    b.add_argument("--concurrency", type=int, default=10)
    b.add_argument("--output-dir")
    _scrape_args(b)

    c = sub.add_parser("crawl", help="crawl a site and scrape every page")
    c.add_argument("url")
    c.add_argument("--limit", type=int, default=100, help="max pages (default 100)")
    c.add_argument("--max-depth", type=int, default=3, help="link hops from the start URL (default 3)")
    c.add_argument("--include-paths", nargs="+", default=[], metavar="REGEX")
    c.add_argument("--exclude-paths", nargs="+", default=[], metavar="REGEX")
    c.add_argument("--entire-domain", action="store_true", help="don't restrict to the start URL's path")
    c.add_argument("--subdomains", action="store_true", help="also follow subdomains")
    c.add_argument("--external", action="store_true", help="also follow links to other sites")
    c.add_argument("--ignore-sitemap", action="store_true")
    c.add_argument("--ignore-query-params", action="store_true", help="treat ?a=1 and ?a=2 as one page")
    c.add_argument("--ignore-robots", action="store_true", help="don't obey robots.txt")
    c.add_argument("--concurrency", type=int, default=5)
    c.add_argument("--delay", type=float, default=0.0, help="seconds between requests per worker")
    c.add_argument("--output-dir")
    _scrape_args(c)

    m = sub.add_parser("map", help="list a site's URLs without scraping them")
    m.add_argument("url")
    m.add_argument("--search", help="keep URLs containing these words, best matches first")
    m.add_argument("--limit", type=int, default=5000)
    m.add_argument("--subdomains", action="store_true")
    m.add_argument("--ignore-sitemap", action="store_true")
    m.add_argument("--sitemap-only", action="store_true")
    m.add_argument("--json", action="store_true")
    m.add_argument("-o", "--output")
    return ap


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    # Old style: `clean_scraper URL ...` and `clean_scraper --batch FILE ...`
    if "--batch" in argv:
        i = argv.index("--batch")
        argv = ["batch", argv[i + 1]] + argv[:i] + argv[i + 2:]
    elif argv and argv[0] not in COMMANDS and not argv[0].startswith("-"):
        argv = ["scrape"] + argv

    a = build_parser().parse_args(argv)
    logger.remove()
    logger.add(sys.stderr, level="DEBUG" if a.verbose else "INFO", format="<level>{message}</level>")
    asyncio.run({"scrape": cmd_scrape, "batch": cmd_batch, "crawl": cmd_crawl, "map": cmd_map}[a.cmd](a))


if __name__ == "__main__":
    main()
