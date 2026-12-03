# -*- coding: utf-8 -*-
"""
clean_scraper — Firecrawl-style scraping: clean LLM-ready markdown from any URL,
plus batch scraping, site crawling and URL mapping.

    from clean_scraper import CleanScraperEngine, ScrapeOptions
    res = CleanScraperEngine().scrape_sync("https://example.com")
    print(res.markdown, res.metadata)
"""

from .cleaner import DOMCleaner
from .converter import MarkdownConverter
from .crawler import CrawlOptions, crawl, map_site
from .engine import CleanScraperEngine, ScrapeOptions, ScrapeResult
from .fetcher import ContentFetcher
from .postprocessor import MarkdownPostProcessor

__all__ = [
    "CleanScraperEngine", "ScrapeOptions", "ScrapeResult", "CrawlOptions", "crawl", "map_site",
    "ContentFetcher", "DOMCleaner", "MarkdownConverter", "MarkdownPostProcessor",
]
