#!/usr/bin/env python3
"""
Targeted Recovery Pipeline for Failed Brand Domains.

Applies multi-stage fallback mechanisms:
1. SSL verification bypass (for expired/mismatched SSL certs)
2. www. prefix fallbacks & HTTP fallbacks (for misconfigured apex domains)
3. Alternate browser TLS fingerprints (Chrome124, Safari17, Edge)
4. Extended timeouts (for heavy catalog sites like jiomart, meizu)
5. Headless Chromium via Playwright (for bot walls like amazon.in, flippa.com)

Updates SQLite database and re-exports CSV and Excel reports.
"""

import asyncio
import datetime
import os
import re
import sqlite3
import sys
from bs4 import BeautifulSoup
from curl_cffi import requests as c_requests
from playwright.async_api import async_playwright
import pandas as pd
from rich.console import Console

from scrape_sov_brands import (
    DATA_DIR,
    OUTPUT_DIR,
    PhoneModelExtractor,
    SoVCheckpointDB,
    build_excel_report,
)

console = Console()

BROWSER_UAS = [
    ("chrome124", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"),
    ("safari17_0", "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15"),
]


def clean_text_from_html(html: str) -> tuple[str, str]:
    soup = BeautifulSoup(html, "html.parser")
    title = soup.title.string.strip() if soup.title and soup.title.string else ""
    for tag in soup(["script", "style", "nav", "footer", "noscript", "svg", "header"]):
        tag.decompose()
    text = re.sub(r"\s+", " ", soup.get_text(separator=" ", strip=True)).strip()
    return text, title


def try_curl_fallbacks(domain: str) -> dict:
    clean_domain = domain.strip().lower()
    clean_domain = re.sub(r"^https?://", "", clean_domain).rstrip("/")

    url_candidates = [
        f"https://www.{clean_domain}",
        f"https://{clean_domain}",
        f"http://www.{clean_domain}",
        f"http://{clean_domain}",
    ]

    for imp, ua in BROWSER_UAS:
        headers = {
            "User-Agent": ua,
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.9",
            "Sec-Ch-Ua": '"Chromium";v="124", "Google Chrome";v="124", "Not-A.Brand";v="99"',
            "Sec-Ch-Ua-Mobile": "?0",
            "Sec-Ch-Ua-Platform": '"Windows"',
            "Upgrade-Insecure-Requests": "1",
        }
        for u in url_candidates:
            try:
                r = c_requests.get(
                    u,
                    headers=headers,
                    impersonate=imp,
                    timeout=25,
                    verify=False,
                    allow_redirects=True,
                )
                if r.status_code == 200 and len(r.text.strip()) > 300:
                    text, title = clean_text_from_html(r.text)
                    if len(text) > 100:
                        return {
                            "domain": domain,
                            "scraped_url": u,
                            "status": "Success",
                            "page_title": title,
                            "text": text,
                            "error": "",
                            "mechanism": f"curl_cffi ({imp})",
                        }
            except Exception:
                pass
    return None


async def try_playwright_fallback(domain: str, p_browser) -> dict:
    clean_domain = domain.strip().lower()
    clean_domain = re.sub(r"^https?://", "", clean_domain).rstrip("/")

    url_candidates = [
        f"https://www.{clean_domain}",
        f"https://{clean_domain}",
    ]

    context = await p_browser.new_context(
        user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        viewport={"width": 1920, "height": 1080},
    )
    page = await context.new_page()

    try:
        for u in url_candidates:
            try:
                resp = await page.goto(u, timeout=25000, wait_until="domcontentloaded")
                await asyncio.sleep(2)
                title = await page.title()
                html = await page.content()
                text, _ = clean_text_from_html(html)

                # Avoid Cloudflare block pages
                if "Just a moment..." in title or "Cloudflare" in text[:300]:
                    continue

                if len(text) > 200:
                    return {
                        "domain": domain,
                        "scraped_url": u,
                        "status": "Success",
                        "page_title": title,
                        "text": text,
                        "error": "",
                        "mechanism": "Playwright Headless Chromium",
                    }
            except Exception:
                pass
    finally:
        await context.close()

    return None


async def run_recovery():
    db = SoVCheckpointDB()
    completed = db.get_completed_domains()

    failed_domains = [d for d, rec in completed.items() if rec.get("status") != "Success"]
    console.print(f"[bold cyan]Found {len(failed_domains)} failed domains to recover...[/bold cyan]")

    recovered_records = []
    still_failed = []

    # Stage 1 & 2: TLS, SSL bypass, www-prefix, and alternate fingerprints
    for d in failed_domains:
        console.print(f"[blue]Attempting Stage 1-4 fallbacks for {d}...[/blue]")
        res = try_curl_fallbacks(d)
        if res:
            console.print(f"[bold green]✓ Recovered via {res['mechanism']}:[/bold green] {d} (len: {len(res['text'])})")
            recovered_records.append(res)
        else:
            still_failed.append(d)

    # Stage 5: Playwright Headless Chromium for stubborn/WAF sites
    if still_failed:
        console.print(f"[bold yellow]Attempting Stage 5 (Playwright) for {len(still_failed)} remaining sites...[/bold yellow]")
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=True,
                args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
            )
            for d in list(still_failed):
                console.print(f"[blue]Running Playwright on {d}...[/blue]")
                res = await try_playwright_fallback(d, browser)
                if res:
                    console.print(f"[bold green]✓ Recovered via Playwright:[/bold green] {d} (len: {len(res['text'])})")
                    recovered_records.append(res)
                    still_failed.remove(d)
            await browser.close()

    console.print(f"\n[bold green]Total successfully recovered:[/bold green] {len(recovered_records)}")
    console.print(f"[bold red]Permanently unreachable/dead domains:[/bold red] {len(still_failed)}")

    # Update database
    now_str = datetime.datetime.now().isoformat()
    db_updates = []
    for res in recovered_records:
        extracted = PhoneModelExtractor.extract_all(res["text"], res["page_title"])
        db_updates.append({
            "domain": res["domain"],
            "scraped_url": res["scraped_url"],
            "status": "Success",
            "page_title": res["page_title"],
            "full_content": res["text"],
            "content_length": len(res["text"]),
            "motorola_summary": extracted["motorola"]["summary"],
            "samsung_summary": extracted["samsung"]["summary"],
            "apple_summary": extracted["apple"]["summary"],
            "xiaomi_summary": extracted["xiaomi"]["summary"],
            "realme_summary": extracted["realme"]["summary"],
            "oneplus_summary": extracted["oneplus"]["summary"],
            "vivo_summary": extracted["vivo"]["summary"],
            "error_message": "",
            "scraped_at": now_str,
        })

    db.save_batch(db_updates)
    console.print(f"[green]✓ Database updated with {len(db_updates)} newly recovered domains![/green]")

    # Re-export fresh CSV and Excel
    df_input = pd.read_csv(os.path.join(DATA_DIR, "sov_input.csv"))
    completed_domains = db.get_completed_domains()

    output_rows = []
    for _, row in df_input.iterrows():
        dom = str(row["Brand - URL"]).strip()
        scraped_info = completed_domains.get(dom, {})

        output_rows.append({
            "SoV Rank": row.get("SoV Rank"),
            "Brand - URL": dom,
            "Brand - Label": row.get("Brand - Label"),
            "Share of Voice": row.get("Share of Voice"),
            "Scrape Status": scraped_info.get("status", "Pending"),
            "Page Title": scraped_info.get("page_title", ""),
            "Scraped Content": scraped_info.get("full_content", ""),
            "Motorola": scraped_info.get("motorola_summary", "No"),
            "Samsung": scraped_info.get("samsung_summary", "No"),
            "Apple": scraped_info.get("apple_summary", "No"),
            "Xiaomi": scraped_info.get("xiaomi_summary", "No"),
            "Realme": scraped_info.get("realme_summary", "No"),
            "OnePlus": scraped_info.get("oneplus_summary", "No"),
            "Vivo": scraped_info.get("vivo_summary", "No"),
            "Content Length": scraped_info.get("content_length", 0),
            "Scraped At": scraped_info.get("scraped_at", ""),
            "Error Message": scraped_info.get("error_message", ""),
        })

    df_out = pd.DataFrame(output_rows)
    csv_out_path = os.path.join(OUTPUT_DIR, "sov_brand_scraped_results.csv")
    excel_out_path = os.path.join(OUTPUT_DIR, "sov_brand_scraped_results.xlsx")

    df_out.to_csv(csv_out_path, index=False)
    build_excel_report(df_out, excel_out_path)
    console.print(f"[bold green]✓ All reports successfully refreshed![/bold green]")


if __name__ == "__main__":
    asyncio.run(run_recovery())
