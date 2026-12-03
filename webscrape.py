#!/usr/bin/env python3
"""Run the Firecrawl-style scraper from any directory:

    scrapers/.venv/bin/python scrapers/web/webscrape.py scrape https://example.com
    scrapers/.venv/bin/python scrapers/web/webscrape.py crawl https://docs.example.com --limit 50
    scrapers/.venv/bin/python scrapers/web/webscrape.py map https://example.com --search pricing
    scrapers/.venv/bin/python scrapers/web/webscrape.py batch urls.txt
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from clean_scraper.__main__ import main  # noqa: E402

if __name__ == "__main__":
    main()
