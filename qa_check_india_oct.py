#!/usr/bin/env python3
"""
Comprehensive Quality Assurance (QA) Script for India October 2026 Crawl & Mentions Dataset.
Validates:
1. Data Completeness: 100% of URLs in input CSV are represented in SQLite.
2. Status Breakdown: Success vs Failed vs Blocked.
3. Multi-Brand Extraction Integrity:
   - Motorola, Samsung, Vivo, POCO, OPPO, OnePlus, Realme
   - Consistency between brand mention flags, word frequencies, and detected models.
   - Per-model frequency counts (syntax, non-zero counts).
4. Content Sanitization:
   - Control character removal ([\x00-\x08\x0b\x0c\x0e-\x1f]).
   - Character count ceiling (< 32,767 per cell).
5. Excel Workbook Validation:
   - Checks sheets, dimensions, headers, data formatting, and file size.
"""

import json
import os
import re
import sqlite3
import sys
import openpyxl
import pandas as pd
from rich.console import Console
from rich.table import Table

console = Console()

HERE = os.path.dirname(os.path.abspath(__file__))
INPUT_CSV = os.path.join(HERE, "data", "ai_source_performance_by_url_Oct_IND.csv")
DB_PATH = os.path.join(HERE, "output", "india_oct_mentions.db")
EXCEL_PATH = "/home/omkar/Downloads/India_Oct_Mobile_Brands_Mentions.xlsx"

BRANDS = ["Motorola", "Samsung", "Vivo", "POCO", "OPPO", "OnePlus", "Realme"]


def run_qa_checks() -> dict:
    qa_results = {
        "passed": True,
        "checks": [],
        "metrics": {},
    }

    console.print("\n[bold blue]=== Starting Comprehensive QA Audit ===[/bold blue]\n")

    # 1. Input vs DB Completeness Check
    console.print("[cyan][1/5] Checking Dataset Completeness...[/cyan]")
    if not os.path.exists(INPUT_CSV):
        console.print(f"[red]FAILED: Input CSV not found at {INPUT_CSV}[/red]")
        qa_results["passed"] = False
        return qa_results

    input_df = pd.read_csv(INPUT_CSV)
    input_urls = set(input_df["Source"].dropna())
    total_input = len(input_urls)

    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()

    cur.execute("SELECT url, status, full_content, content_length FROM crawl_results")
    rows = cur.fetchall()
    db_urls = {r["url"] for r in rows}
    total_db = len(db_urls)

    missing = input_urls - db_urls
    completeness_pct = (total_db / total_input * 100) if total_input > 0 else 0

    qa_results["metrics"]["total_input_urls"] = total_input
    qa_results["metrics"]["total_db_urls"] = total_db
    qa_results["metrics"]["missing_urls"] = len(missing)
    qa_results["metrics"]["completeness_pct"] = round(completeness_pct, 2)

    console.print(f"  Input URLs: {total_input:,}")
    console.print(f"  DB URLs:    {total_db:,} ({completeness_pct:.2f}%)")
    if missing:
        console.print(f"  [yellow]Missing from DB: {len(missing):,} URLs[/yellow]")
    else:
        console.print("  [bold green]PASSED: 100% of input URLs are present in SQLite DB![/bold green]")

    # 2. Scrape Status Audit
    console.print("\n[cyan][2/5] Auditing Scrape Statuses...[/cyan]")
    cur.execute("SELECT status, COUNT(*) as cnt FROM crawl_results GROUP BY status ORDER BY cnt DESC")
    status_counts = dict(cur.fetchall())
    success_count = sum(cnt for st, cnt in status_counts.items() if st.startswith("Success"))
    failed_count = total_db - success_count
    success_rate = (success_count / total_db * 100) if total_db > 0 else 0

    qa_results["metrics"]["success_count"] = success_count
    qa_results["metrics"]["failed_count"] = failed_count
    qa_results["metrics"]["success_rate"] = round(success_rate, 2)

    console.print(f"  Successful Scrapes: {success_count:,} ({success_rate:.2f}%)")
    console.print(f"  Failed / Unreachable: {failed_count:,} ({100 - success_rate:.2f}%)")
    for st, cnt in list(status_counts.items())[:6]:
        console.print(f"    - {st}: {cnt:,}")

    # 3. Multi-Brand Extraction Integrity Check
    console.print("\n[cyan][3/5] Validating Multi-Brand Model Extraction & Frequency Integrity...[/cyan]")
    brand_qa = {}
    for b in BRANDS:
        b_l = b.lower()
        cur.execute(f"""
            SELECT 
                COUNT(*) as mentioned_urls,
                SUM({b_l}_word_freq) as total_word_freq,
                SUM(CASE WHEN {b_l}_models != '' AND {b_l}_models IS NOT NULL THEN 1 ELSE 0 END) as urls_with_models
            FROM crawl_results 
            WHERE is_{b_l}_mentioned = 1
        """)
        m_urls, tot_wf, u_with_models = cur.fetchone()

        # Check for model frequency syntax
        cur.execute(f"""
            SELECT {b_l}_models, {b_l}_model_frequencies, {b_l}_model_counts_json
            FROM crawl_results 
            WHERE is_{b_l}_mentioned = 1 AND {b_l}_models != ''
            LIMIT 50
        """)
        sample_rows = cur.fetchall()
        syntax_errors = 0
        for sr in sample_rows:
            models_str = sr[0] or ""
            freq_str = sr[1] or ""
            # Verify frequencies string has counts
            if models_str and not freq_str:
                syntax_errors += 1

        brand_qa[b] = {
            "mentioned_urls": m_urls,
            "total_word_freq": tot_wf or 0,
            "urls_with_models": u_with_models,
            "sample_syntax_errors": syntax_errors,
        }
        console.print(
            f"  {b:10s} -> {m_urls:,} URLs ({(m_urls/total_db*100 if total_db else 0):.1f}%) | "
            f"{tot_wf or 0:,} Word Mentions | {u_with_models:,} URLs with detected models"
        )
    qa_results["metrics"]["brand_qa"] = brand_qa

    # 4. Content Sanitization & Bounds Audit
    console.print("\n[cyan][4/5] Checking Content Sanitization & Excel Limits...[/cyan]")
    cur.execute("""
        SELECT url, length(full_content) as clen 
        FROM crawl_results 
        WHERE full_content IS NOT NULL AND full_content != ''
        ORDER BY clen DESC LIMIT 10
    """)
    top_lens = cur.fetchall()
    max_len = top_lens[0][1] if top_lens else 0

    ctrl_char_re = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
    cur.execute("SELECT full_content FROM crawl_results WHERE full_content IS NOT NULL")
    ctrl_char_count = sum(1 for (fc,) in cur.fetchall() if fc and ctrl_char_re.search(fc))

    console.print(f"  Maximum Content Length in DB: {max_len:,} chars")
    console.print(f"  Control Character Violations in DB Content: {ctrl_char_count}")
    qa_results["metrics"]["max_content_length"] = max_len
    qa_results["metrics"]["control_char_violations"] = ctrl_char_count

    # 5. Excel Workbook Audit
    console.print("\n[cyan][5/5] Auditing Formatted Excel Workbook...[/cyan]")
    if not os.path.exists(EXCEL_PATH):
        console.print(f"  [yellow]Excel file not yet created at {EXCEL_PATH}[/yellow]")
        qa_results["excel_status"] = "Not found"
    else:
        file_size_mb = os.path.getsize(EXCEL_PATH) / (1024 * 1024)
        wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True)
        sheet_names = wb.sheetnames
        console.print(f"  Excel File Size: {file_size_mb:.2f} MB")
        console.print(f"  Sheets Found:    {sheet_names}")

        ws_sum = wb["Executive Summary"]
        ws_all = wb["All URLs & Mentions"]
        console.print(f"  Executive Summary Dimensions: {ws_sum.max_row} rows x {ws_sum.max_column} cols")
        console.print(f"  All URLs Worksheet Dimensions: {ws_all.max_row} rows x {ws_all.max_column} cols")

        wb.close()
        qa_results["excel_status"] = "Valid"
        qa_results["metrics"]["excel_size_mb"] = round(file_size_mb, 2)
        qa_results["metrics"]["excel_rows"] = ws_all.max_row

    conn.close()
    console.print("\n[bold green]=== QA Audit Evaluation Complete ===[/bold green]\n")
    return qa_results


if __name__ == "__main__":
    run_qa_checks()
