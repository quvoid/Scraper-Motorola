#!/usr/bin/env python3
"""
Targeted TLS-impersonated scraper for 91mobiles.com.
Bypasses Cloudflare anti-bot checks using Chrome TLS fingerprint impersonation,
extracts complete article text and phone models for Samsung and Motorola,
updates crawl_mentions.db, and refreshes the Excel report.
"""

import asyncio
import datetime
import os
import re
import sqlite3
import sys
from bs4 import BeautifulSoup
from curl_cffi.requests import AsyncSession
import pandas as pd
from rich.console import Console

from scrape_mobile_mentions import CheckpointDatabase, ExcelReportGenerator, PhoneModelExtractor

import os as _os
HERE = _os.path.dirname(_os.path.abspath(__file__))
OUTPUT_DIR = _os.path.join(HERE, "output")
DATA_DIR = _os.path.join(HERE, "data")
_os.makedirs(OUTPUT_DIR, exist_ok=True)

console = Console()

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.google.com/",
}

async def fetch_one(session: AsyncSession, sem: asyncio.Semaphore, url: str) -> dict:
    async with sem:
        try:
            r = await session.get(url, timeout=20)
            if r.status_code != 200:
                return {"url": url, "status": "Failed", "error": f"HTTP {r.status_code}", "text": "", "title": ""}
            
            raw_html = r.text
            if "Please enable cookies" in raw_html or "Sorry, you have been blocked" in raw_html:
                return {"url": url, "status": "Failed", "error": "Cloudflare challenge page", "text": "", "title": ""}
            
            soup = BeautifulSoup(raw_html, "html.parser")
            title = soup.title.string.strip() if soup.title and soup.title.string else ""
            
            # Remove scripts, styles, headers, navigation
            for tag in soup(["script", "style", "nav", "footer", "noscript", "svg"]):
                tag.decompose()
                
            text = soup.get_text(separator=" ", strip=True)
            return {"url": url, "status": "Success", "error": "", "text": text, "title": title}
        except Exception as e:
            return {"url": url, "status": "Failed", "error": str(e)[:200], "text": "", "title": ""}

async def rescrape_91mobiles(
    db_path: str = _os.path.join(OUTPUT_DIR, "crawl_mentions.db"),
    excel_path: str = _os.path.join(OUTPUT_DIR, "All_Source_URL_Samsung_Motorola_Mentions.xlsx"),
    concurrency: int = 10,
    batch_size: int = 50,
):
    conn = sqlite3.connect(db_path, timeout=30.0)
    # Find all 91mobiles URLs that need proper scraping
    c = conn.cursor()
    c.execute("""
        SELECT url, domain, citations_change, citations_date_range FROM crawl_results
        WHERE domain LIKE '%91mobiles%'
          AND (status != 'Success' OR content_length < 2000 OR full_content LIKE '%blocked%' OR full_content IS NULL)
        ORDER BY citations_date_range DESC
    """)
    rows = c.fetchall()
    conn.close()

    total_urls = len(rows)
    console.print(f"[bold cyan]Found {total_urls} 91mobiles URLs needing TLS-impersonated scraping[/bold cyan]")
    if not total_urls:
        console.print("[green]All 91mobiles URLs are already cleanly scraped![/green]")
        return

    sem = asyncio.Semaphore(concurrency)
    item_lookup = {r[0]: r for r in rows}
    urls_list = [r[0] for r in rows]

    total_batches = (total_urls + batch_size - 1) // batch_size
    processed_count = 0
    total_samsung = 0
    total_moto = 0

    async with AsyncSession(impersonate="chrome124", headers=HEADERS) as session:
        for b_idx in range(total_batches):
            batch = urls_list[b_idx * batch_size : (b_idx + 1) * batch_size]
            console.print(f"[blue]► Scraping 91mobiles Batch {b_idx + 1}/{total_batches} ({len(batch)} URLs)...[/blue]")

            tasks = [fetch_one(session, sem, u) for u in batch]
            results = await asyncio.gather(*tasks)

            records = []
            for res in results:
                u = res["url"]
                orig = item_lookup[u]
                if res["status"] == "Success":
                    txt = res["text"]
                    title = res["title"]
                    extracted = PhoneModelExtractor.extract(txt, page_title=title)
                    if extracted["is_samsung_mentioned"]:
                        total_samsung += 1
                    if extracted["is_motorola_mentioned"]:
                        total_moto += 1

                    records.append((
                        res["status"],
                        title[:200],
                        1 if extracted["is_samsung_mentioned"] else 0,
                        ", ".join(extracted["samsung_models"]),
                        1 if extracted["is_motorola_mentioned"] else 0,
                        ", ".join(extracted["motorola_models"]),
                        txt[:32000],
                        len(txt),
                        "",
                        datetime.datetime.now().isoformat(),
                        u,
                    ))
                else:
                    records.append((
                        res["status"],
                        "",
                        0,
                        "",
                        0,
                        "",
                        "",
                        0,
                        res["error"],
                        datetime.datetime.now().isoformat(),
                        u,
                    ))

            # Update database
            conn = sqlite3.connect(db_path, timeout=30.0)
            conn.executemany("""
                UPDATE crawl_results
                SET status = ?, page_title = ?, is_samsung_mentioned = ?, samsung_models = ?,
                    is_motorola_mentioned = ?, motorola_models = ?, full_content = ?,
                    content_length = ?, error_message = ?, scraped_at = ?
                WHERE url = ?
            """, records)
            conn.commit()
            conn.close()

            processed_count += len(batch)
            console.print(f"[green]✔ Batch {b_idx + 1} done ({processed_count}/{total_urls}) | Samsung Hits: {total_samsung} | Moto Hits: {total_moto}[/green]")

            # Refresh Excel every 250 URLs or on completion
            if processed_count % 250 < batch_size or processed_count == total_urls:
                db = CheckpointDatabase(db_path)
                df_all = db.get_all_results_df()
                ExcelReportGenerator.export(df_all, excel_path)

            # Polite pause to avoid triggering harsh IP-level TCP bans
            await asyncio.sleep(1.0)

    console.print(f"[bold green]═══ 91mobiles Re-scrape Complete! ═══[/bold green]")
    console.print(f"Total processed: {total_urls} | Samsung Hits: {total_samsung} | Moto Hits: {total_moto}")

if __name__ == "__main__":
    asyncio.run(rescrape_91mobiles())
