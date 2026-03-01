"""
Job Market Scraper & Excel Report Generator
Scrapes Python/automation job listings from a public source and generates
a formatted Excel report — useful for market research and lead generation.
"""

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import argparse
import time
import re

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}


def scrape_remotive(keyword: str = "python automation", limit: int = 30) -> list[dict]:
    """
    Fetch remote job listings from Remotive public API.
    Returns a list of job dicts with title, company, tags, url, date.
    """
    url = "https://remotive.com/api/remote-jobs"
    params = {"search": keyword, "limit": limit}

    try:
        resp = requests.get(url, params=params, headers=HEADERS, timeout=10)
        resp.raise_for_status()
        data = resp.json()
        jobs = data.get("jobs", [])
        results = []
        for job in jobs:
            results.append({
                "title": job.get("title", ""),
                "company": job.get("company_name", ""),
                "location": job.get("candidate_required_location", "Anywhere"),
                "salary": job.get("salary", "Not listed"),
                "tags": ", ".join(job.get("tags", [])[:5]),
                "url": job.get("url", ""),
                "posted": job.get("publication_date", "")[:10] if job.get("publication_date") else "",
                "category": job.get("category", ""),
            })
        return results
    except Exception as e:
        print(f"⚠️  API error: {e}")
        return []


def generate_report(jobs: list[dict], keyword: str, output_path: str) -> str:
    """Generate a formatted Excel report from job listings."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Job Listings"

    # Styles
    thin = Side(style="thin", color="DDDDDD")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    header_fill = PatternFill("solid", fgColor="1F4E79")
    alt_fill = PatternFill("solid", fgColor="EBF3FB")

    # Column config: (header, width)
    columns = [
        ("Job Title", 35),
        ("Company", 22),
        ("Location", 18),
        ("Salary", 18),
        ("Tags / Skills", 35),
        ("Posted", 12),
        ("Apply Link", 40),
    ]

    # --- Title row ---
    ws.merge_cells(f"A1:{get_column_letter(len(columns))}1")
    ws["A1"] = f"Remote Job Market Report — \"{keyword}\""
    ws["A1"].font = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = header_fill
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f"A2:{get_column_letter(len(columns))}2")
    ws["A2"] = f"Generated: {datetime.now().strftime('%B %d, %Y %H:%M')}  |  Source: Remotive.com  |  Results: {len(jobs)}"
    ws["A2"].font = Font(name="Calibri", size=9, color="595959")
    ws["A2"].alignment = center
    ws.row_dimensions[2].height = 16

    # --- Column headers ---
    for col_idx, (header, width) in enumerate(columns, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.font = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2E75B6")
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[3].height = 22

    # --- Data rows ---
    for row_idx, job in enumerate(jobs, 4):
        fill = alt_fill if row_idx % 2 == 0 else None
        row_data = [
            job["title"],
            job["company"],
            job["location"],
            job["salary"] or "Not listed",
            job["tags"],
            job["posted"],
            job["url"],
        ]
        for col_idx, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = left if col_idx not in (3, 6) else center
            cell.border = border
            if fill:
                cell.fill = fill
        ws.row_dimensions[row_idx].height = 18

    # --- Summary sheet ---
    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "Summary Statistics"
    ws2["A1"].font = Font(name="Calibri", bold=True, size=13)

    from collections import Counter
    tag_counts = Counter()
    for job in jobs:
        for tag in job["tags"].split(", "):
            tag = tag.strip()
            if tag:
                tag_counts[tag] += 1

    ws2["A3"] = "Top Skills in Listings"
    ws2["A3"].font = Font(name="Calibri", bold=True, size=11)
    ws2["B3"] = "Count"
    ws2["B3"].font = Font(name="Calibri", bold=True, size=11)

    for i, (tag, count) in enumerate(tag_counts.most_common(15), 4):
        ws2[f"A{i}"] = tag
        ws2[f"B{i}"] = count

    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 10

    # Freeze header rows
    ws.freeze_panes = "A4"

    wb.save(output_path)
    return output_path


def main():
    parser = argparse.ArgumentParser(description="Job Market Scraper & Report Generator")
    parser.add_argument("--keyword", "-k", default="python automation", help="Search keyword")
    parser.add_argument("--limit", "-n", type=int, default=30, help="Max results")
    parser.add_argument("--output", "-o", default=None, help="Output Excel file path")
    args = parser.parse_args()

    keyword = args.keyword
    if args.output is None:
        slug = re.sub(r"[^a-z0-9]+", "-", keyword.lower()).strip("-")
        args.output = f"./report-{slug}-{datetime.now().strftime('%Y%m%d')}.xlsx"

    print(f"🔍 Searching remote jobs for: \"{keyword}\"")
    jobs = scrape_remotive(keyword=keyword, limit=args.limit)

    if not jobs:
        print("❌ No results found.")
        return

    print(f"✅ Found {len(jobs)} listings — generating report...")
    output = generate_report(jobs, keyword, args.output)
    print(f"📊 Report saved: {output}")

    # Preview top 5
    print(f"\nTop 5 results:")
    for i, job in enumerate(jobs[:5], 1):
        print(f"  {i}. {job['title']} @ {job['company']} — {job['location']}")


if __name__ == "__main__":
    main()
