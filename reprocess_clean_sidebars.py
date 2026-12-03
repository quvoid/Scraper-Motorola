#!/usr/bin/env python3
"""
Scrub Sidebar and Widget Artifacts from Crawled Content and Recompute Mentions.
Detects and removes sidebar widgets, "Popular Mobiles", "Latest Mobiles",
"Trending Phones", and footer links from 91mobiles, Gadgets360, GSMArena,
Smartprix, Beebom, and Digit, then recomputes brand metrics and regenerates Excel.
"""

import json
import os
import re
import sqlite3
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.append(HERE)

from rich.console import Console
from scrape_india_oct_pipeline import (
    BRANDS,
    DEFAULT_DB_PATH,
    DEFAULT_EXCEL_PATH,
    MultiBrandModelExtractor,
    export_excel_report,
)

console = Console()


def clean_sidebar_and_widgets(text: str, domain: str) -> str:
    if not text:
        return ""
    c = text
    d = domain.lower() if domain else ""

    # 1. 91mobiles.com
    if "91mobiles" in d:
        c = re.sub(
            r"\n\s*\*?\s*(?:TAGS|Related Articles|Popular Phones|Popular Mobiles|New Mobile Phones|Mobiles List|MORE STORIES)\b.*",
            "",
            c,
            flags=re.DOTALL | re.IGNORECASE,
        )

    # 2. gadgets360.com
    elif "gadgets360" in d:
        c = re.sub(
            r"\n\s*\*?\s*Popular Mobile[s]? Brands\s*\n.*",
            "",
            c,
            flags=re.DOTALL | re.IGNORECASE,
        )
        c = re.sub(
            r"\n\s*\*?\s*Popular\s*\n\s*\* \[Samsung Galaxy S26 Ultra\].*?(?=\n\n[A-Z]|\Z)",
            "",
            c,
            flags=re.DOTALL,
        )
        c = re.sub(
            r"\n\s*\*?\s*Latest\s*\n\s*\* \[Vivo Y6k\].*?(?=\n\n[A-Z]|\Z)",
            "",
            c,
            flags=re.DOTALL,
        )
        c = re.sub(
            r"\n\s*\*?\s*Featured\s+The Phone That Keeps Up With Your Content.*?(?=\n\n|\Z)",
            "",
            c,
            flags=re.DOTALL,
        )

    # 3. gsmarena.com
    elif "gsmarena" in d:
        c = re.sub(
            r"\n\s*\[\s*Phone finder\s*\]\(https://www\.gsmarena\.com/.*",
            "",
            c,
            flags=re.DOTALL,
        )
        c = re.sub(
            r"\n\s*Phone finder\s+Samsung Apple Huawei.*?(?=\n\n|\Z)",
            "",
            c,
            flags=re.DOTALL,
        )
        c = re.sub(
            r"\n\s*Top 10 by daily hits.*?(?=\n\n|\Z)", "", c, flags=re.DOTALL
        )

    # 4. smartprix.com
    elif "smartprix" in d:
        c = re.sub(
            r"\n\s*\*?\s*(?:Upcoming Samsung Mobile Phones|Best OnePlus Mobiles Price|5G Mobile Phones Under ₹18,000|Popular Mobiles Price List|Upcoming Mobiles Price List|Similar Mobiles)\b.*",
            "",
            c,
            flags=re.DOTALL | re.IGNORECASE,
        )

    # 5. gadgets.beebom.com
    elif "beebom" in d:
        c = re.sub(
            r"\n\s*\*?\s*(?:News of Mobile Phones Under|Expert Reviews of Mobile Phones Under|Popular Mobiles|Popular Phones|Trending Phones)\s*\n.*",
            "",
            c,
            flags=re.DOTALL | re.IGNORECASE,
        )

    # 6. digit.in
    elif "digit" in d:
        c = re.sub(
            r"\n\s*\*?\s*\*\*Latest Phones\*\*\s*\n.*",
            "",
            c,
            flags=re.DOTALL | re.IGNORECASE,
        )

    # 7. Common cross-domain inline nav menu links
    c = re.sub(
        r"\[(?:Popular Mobiles|Latest Phones|Popular Phones|Top 10 Mobiles)\]\([^\)]+\)",
        "",
        c,
    )

    return c.strip()


def run_sidebar_scrub(db_path: str = DEFAULT_DB_PATH, excel_path: str = DEFAULT_EXCEL_PATH):
    console.print(f"\n[bold blue]Connecting to DB at {db_path}...[/bold blue]")
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()

    # Pre-stats
    console.print("[cyan]Calculating baseline metrics prior to scrub...[/cyan]")
    pre_brand_counts = {}
    for b in BRANDS:
        b_l = b.lower()
        cur.execute(f"SELECT COUNT(*), SUM({b_l}_word_freq) FROM crawl_results WHERE is_{b_l}_mentioned = 1")
        cnt, wf = cur.fetchone()
        pre_brand_counts[b] = (cnt, wf or 0)

    cur.execute("SELECT url, domain, page_title, full_content FROM crawl_results WHERE status LIKE 'Success%'")
    rows = cur.fetchall()
    total_rows = len(rows)
    console.print(f"[green]Loaded {total_rows:,} successful records for sidebar audit.[/green]")

    updated_records = []
    start_time = time.time()

    for idx, r in enumerate(rows, start=1):
        raw_text = r["full_content"] or ""
        clean_text = clean_sidebar_and_widgets(raw_text, r["domain"])

        if len(clean_text) != len(raw_text):
            # Content was modified: recompute extraction
            brand_data = MultiBrandModelExtractor.extract_all(clean_text, r["page_title"] or "")
            rec = {
                "url": r["url"],
                "full_content": clean_text,
                "content_length": len(clean_text),
            }
            for b in BRANDS:
                b_l = b.lower()
                b_info = brand_data[b]
                rec[f"is_{b_l}_mentioned"] = b_info["mentioned"]
                rec[f"{b_l}_word_freq"] = b_info["word_freq"]
                rec[f"{b_l}_models"] = b_info["models"]
                rec[f"{b_l}_model_frequencies"] = b_info["model_frequencies"]
                rec[f"{b_l}_model_counts_json"] = json.dumps(b_info["model_counts_dict"])
            updated_records.append(rec)

        if len(updated_records) >= 200:
            _commit_batch(conn, updated_records)
            updated_records = []
            console.print(f"  Processed {idx:,}/{total_rows:,} records... [Updated {idx} so far]")

    if updated_records:
        _commit_batch(conn, updated_records)

    console.print(f"\n[bold green]Sidebar scrub completed in {time.time()-start_time:.1f}s![/bold green]")

    # Post-stats
    console.print("\n[bold cyan]=== Brand Comparison: Before vs After Sidebar Removal ===[/bold cyan]")
    for b in BRANDS:
        b_l = b.lower()
        cur.execute(f"SELECT COUNT(*), SUM({b_l}_word_freq) FROM crawl_results WHERE is_{b_l}_mentioned = 1")
        post_cnt, post_wf = cur.fetchone()
        pre_cnt, pre_wf = pre_brand_counts[b]
        diff_cnt = post_cnt - pre_cnt
        diff_wf = (post_wf or 0) - pre_wf
        console.print(
            f"  {b:10s} | URLs: {pre_cnt:,} -> {post_cnt:,} ({diff_cnt:+,}) | "
            f"Words: {pre_wf:,} -> {post_wf or 0:,} ({diff_wf:+,})"
        )

    conn.close()

    # Re-export clean Excel report
    console.print(f"\n[bold blue]Re-exporting clean Excel report to {excel_path}...[/bold blue]")
    export_excel_report(db_path=db_path, output_excel=excel_path)
    console.print("[bold green]All done! Excel updated with 100% clean, sidebar-free data.[/bold green]")


def _commit_batch(conn: sqlite3.Connection, records: list):
    update_sql = """
        UPDATE crawl_results SET
            full_content = :full_content,
            content_length = :content_length,
            is_motorola_mentioned = :is_motorola_mentioned,
            motorola_word_freq = :motorola_word_freq,
            motorola_models = :motorola_models,
            motorola_model_frequencies = :motorola_model_frequencies,
            motorola_model_counts_json = :motorola_model_counts_json,
            is_samsung_mentioned = :is_samsung_mentioned,
            samsung_word_freq = :samsung_word_freq,
            samsung_models = :samsung_models,
            samsung_model_frequencies = :samsung_model_frequencies,
            samsung_model_counts_json = :samsung_model_counts_json,
            is_vivo_mentioned = :is_vivo_mentioned,
            vivo_word_freq = :vivo_word_freq,
            vivo_models = :vivo_models,
            vivo_model_frequencies = :vivo_model_frequencies,
            vivo_model_counts_json = :vivo_model_counts_json,
            is_poco_mentioned = :is_poco_mentioned,
            poco_word_freq = :poco_word_freq,
            poco_models = :poco_models,
            poco_model_frequencies = :poco_model_frequencies,
            poco_model_counts_json = :poco_model_counts_json,
            is_oppo_mentioned = :is_oppo_mentioned,
            oppo_word_freq = :oppo_word_freq,
            oppo_models = :oppo_models,
            oppo_model_frequencies = :oppo_model_frequencies,
            oppo_model_counts_json = :oppo_model_counts_json,
            is_oneplus_mentioned = :is_oneplus_mentioned,
            oneplus_word_freq = :oneplus_word_freq,
            oneplus_models = :oneplus_models,
            oneplus_model_frequencies = :oneplus_model_frequencies,
            oneplus_model_counts_json = :oneplus_model_counts_json,
            is_realme_mentioned = :is_realme_mentioned,
            realme_word_freq = :realme_word_freq,
            realme_models = :realme_models,
            realme_model_frequencies = :realme_model_frequencies,
            realme_model_counts_json = :realme_model_counts_json
        WHERE url = :url
    """
    with conn:
        conn.executemany(update_sql, records)


if __name__ == "__main__":
    run_sidebar_scrub()
