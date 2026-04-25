# Web Price Monitor 🔍

A Python automation tool that scrapes product prices from websites, tracks price changes over time, and generates formatted Excel reports.

## Features
- Scrapes live product prices using requests and BeautifulSoup
- Tracks price history in a local JSON file
- Detects price increases, decreases, and new products
- Generates color-coded Excel reports with openpyxl and pandas
- Polite scraping with randomized delays

## Tech Stack
Python, requests, BeautifulSoup, pandas, openpyxl

## How to Run
1. Install dependencies: `pip install requests beautifulsoup4 pandas openpyxl`
2. Run: `python main.py`
3. Check `price_report.xlsx` for the generated report

## Output
- `price_history.json` — stores historical price data
- `price_report.xlsx` — color-coded Excel report showing price changes
