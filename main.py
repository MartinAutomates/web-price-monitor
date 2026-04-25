import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import json
import os
import time
import random

# ── CONFIGURATION ──────────────────────────────────────────────────
PRODUCTS = [
    {
        "name": "Python Crash Course Book",
        "url": "https://books.toscrape.com/catalogue/a-light-in-the-attic_1000/index.html",
        "store": "Books To Scrape"
    },
    {
        "name": "Mystery Classic",
        "url": "https://books.toscrape.com/catalogue/tipping-the-velvet_999/index.html",
        "store": "Books To Scrape"
    },
    {
        "name": "Science Fiction Pick",
        "url": "https://books.toscrape.com/catalogue/soumission_998/index.html",
        "store": "Books To Scrape"
    },
    {
        "name": "Business Strategy",
        "url": "https://books.toscrape.com/catalogue/sharp-objects_997/index.html",
        "store": "Books To Scrape"
    },
    {
        "name": "Self Development",
        "url": "https://books.toscrape.com/catalogue/sapiens-a-brief-history-of-humankind_996/index.html",
        "store": "Books To Scrape"
    },
]

HISTORY_FILE = "price_history.json"
REPORT_FILE  = "price_report.xlsx"

# ── 1. SCRAPE PRICES ───────────────────────────────────────────────
def scrape_price(url: str) -> dict:
    headers = {"User-Agent": "Mozilla/5.0 (compatible; PriceBot/1.0)"}
    try:
        time.sleep(random.uniform(1, 2))          # polite delay
        r = requests.get(url, headers=headers, timeout=10)
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")

        price_tag = soup.select_one("p.price_color")
        stock_tag = soup.select_one("p.availability")
        title_tag = soup.select_one("h1")

        price_text = price_tag.text.strip() if price_tag else "N/A"
        price_clean = float(
            price_text.replace("Â", "").replace("£", "").replace("€", "").strip()
        ) if price_tag else None

        return {
            "title":     title_tag.text.strip() if title_tag else "Unknown",
            "price":     price_clean,
            "price_str": f"£{price_clean:.2f}" if price_clean else "N/A",
            "stock":     stock_tag.text.strip() if stock_tag else "Unknown",
            "scraped_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "error":     None,
        }
    except Exception as e:
        return {
            "title": "Error", "price": None, "price_str": "N/A",
            "stock": "Unknown",
            "scraped_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "error": str(e),
        }

# ── 2. LOAD / SAVE HISTORY ─────────────────────────────────────────
def load_history() -> dict:
    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE, "r") as f:
            return json.load(f)
    return {}

def save_history(history: dict):
    with open(HISTORY_FILE, "w") as f:
        json.dump(history, f, indent=2)

# ── 3. BUILD EXCEL REPORT ──────────────────────────────────────────
def build_report(results: list):
    rows = []
    for r in results:
        rows.append({
            "Product Name":    r["name"],
            "Store":           r["store"],
            "Current Price":   r["price_str"],
            "Previous Price":  r["prev_price_str"],
            "Change":          r["change_str"],
            "Status":          r["status"],
            "Stock":           r["stock"],
            "Last Checked":    r["scraped_at"],
        })

    df = pd.DataFrame(rows)

    with pd.ExcelWriter(REPORT_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Price Monitor", index=False)

    wb = load_workbook(REPORT_FILE)
    ws = wb["Price Monitor"]

    # Styles
    thin   = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1A1A2E")
    header_font = Font(bold=True, color="FFFFFF", size=11)

    col_widths = [28, 20, 16, 16, 14, 14, 20, 18]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for row in ws.iter_rows():
        for cell in row:
            cell.border    = border
            cell.alignment = Alignment(horizontal="left", vertical="center")
            if cell.row == 1:
                cell.fill = header_fill
                cell.font = header_font
            else:
                # Colour-code by change status
                status_cell = row[5]  # "Status" column
                if status_cell.value == "🔴 PRICE UP":
                    cell.fill = PatternFill("solid", fgColor="FADBD8")
                elif status_cell.value == "🟢 PRICE DOWN":
                    cell.fill = PatternFill("solid", fgColor="D5F5E3")
                elif status_cell.value == "🆕 NEW":
                    cell.fill = PatternFill("solid", fgColor="D6EAF8")
                else:
                    if cell.row % 2 == 0:
                        cell.fill = PatternFill("solid", fgColor="F8F9FA")

    ws.row_dimensions[1].height = 22
    wb.save(REPORT_FILE)

# ── 4. MAIN ────────────────────────────────────────────────────────
def main():
    print("\n🔍 Price Monitor Starting...")
    print(f"   Checking {len(PRODUCTS)} products\n")

    history = load_history()
    results = []
    changes = []

    for product in PRODUCTS:
        name = product["name"]
        print(f"  Scraping: {name}...")
        data = scrape_price(product["url"])

        current_price = data["price"]
        prev_data     = history.get(name, {})
        prev_price    = prev_data.get("price")

        if data["error"]:
            status     = "❌ ERROR"
            change_str = "N/A"
        elif prev_price is None:
            status     = "🆕 NEW"
            change_str = "First check"
        elif current_price > prev_price:
            diff       = current_price - prev_price
            pct        = (diff / prev_price) * 100
            status     = "🔴 PRICE UP"
            change_str = f"+£{diff:.2f} (+{pct:.1f}%)"
            changes.append(f"{name}: {status} {change_str}")
        elif current_price < prev_price:
            diff       = prev_price - current_price
            pct        = (diff / prev_price) * 100
            status     = "🟢 PRICE DOWN"
            change_str = f"-£{diff:.2f} (-{pct:.1f}%)"
            changes.append(f"{name}: {status} {change_str}")
        else:
            status     = "✅ NO CHANGE"
            change_str = "—"

        prev_price_str = f"£{prev_price:.2f}" if prev_price else "No history"

        results.append({
            **product,
            **data,
            "prev_price_str": prev_price_str,
            "change_str":     change_str,
            "status":         status,
        })

        history[name] = {
            "price":      current_price,
            "price_str":  data["price_str"],
            "checked_at": data["scraped_at"],
        }

        print(f"    → {data['price_str']}  |  {status}")

    save_history(history)
    build_report(results)

    print(f"\n📊 Report saved → {REPORT_FILE}")

    if changes:
        print(f"\n🚨 {len(changes)} price change(s) detected:")
        for c in changes:
            print(f"   {c}")
    else:
        print("\n✅ No price changes detected this run.")

    print("\n💡 Run again to detect changes from current prices.")
    print("🎉 Done!\n")

if __name__ == "__main__":
    main()
