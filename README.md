# Job Market Scraper & Excel Report Generator

A Python automation tool that scrapes remote job listings by keyword and generates a clean, formatted Excel report — useful for market research, lead generation, or tracking hiring trends.

## What it does

- Fetches remote job listings from [Remotive](https://remotive.com) public API by keyword
- Extracts title, company, location, salary, required skills, and apply link
- Generates a formatted **multi-sheet Excel report** with:
  - Full listings table with alternating row colors and frozen headers
  - Summary sheet showing top in-demand skills across all results
- Runs from the command line with a single command

## Example output

```
🔍 Searching remote jobs for: "python automation"
✅ Found 28 listings — generating report...
📊 Report saved: ./report-python-automation-20260301.xlsx

Top 5 results:
  1. Automation Engineer @ Stripe — Worldwide
  2. Python Developer @ Toptal — USA Only
  3. Backend Engineer (Python) @ GitLab — Anywhere
  4. Data Automation Specialist @ Zapier — USA
  5. RPA Developer @ UiPath — Worldwide
```

## Usage

```bash
# Install dependencies
pip install -r requirements.txt

# Run with default keyword (python automation)
python main.py

# Search a custom keyword
python main.py --keyword "web scraping" --limit 50

# Specify output file
python main.py --keyword "data automation" --output ./my-report.xlsx
```

## Options

| Flag | Default | Description |
|---|---|---|
| `--keyword` / `-k` | `python automation` | Search keyword |
| `--limit` / `-n` | `30` | Max number of results |
| `--output` / `-o` | auto-generated | Output `.xlsx` file path |

## Tech stack

- Python 3.8+
- `requests` — HTTP requests
- `beautifulsoup4` — HTML parsing
- `openpyxl` — Excel report generation
