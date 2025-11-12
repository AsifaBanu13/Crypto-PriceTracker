import os
import argparse
import pandas as pd
import subprocess
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

# ---------- CREATE CHROME DRIVER ----------
def create_driver(headless=True):
    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-blink-features=AutomationControlled")

    chrome_driver_path = r"C:\Users\DELL\Downloads\chromedriver-win64\chromedriver.exe"
    service = Service(chrome_driver_path)
    driver = webdriver.Chrome(service=service, options=options)
    return driver

# ---------- SCRAPE TOP CRYPTO DATA ----------
def scrape_crypto_data(top_n=10, verbose=False, headless=True):
    url = "https://coinmarketcap.com/"
    driver = create_driver(headless=headless)
    driver.get(url)

    if verbose:
        print("[+] Loading CoinMarketCap page...")

    try:
        WebDriverWait(driver, 15).until(
            EC.presence_of_all_elements_located((By.XPATH, '//table//tbody/tr'))
        )
    except Exception as e:
        print("[!] Failed to load table:", e)
        driver.quit()
        return []

    crypto_data = []
    rows = driver.find_elements(By.XPATH, '//table//tbody/tr')[:top_n]
    for i, row in enumerate(rows, start=1):
        try:
            cols = row.find_elements(By.TAG_NAME, "td")
            rank = i
            name_full = cols[2].text.split("\n")
            name = name_full[0].strip()
            symbol = name_full[1].strip() if len(name_full) > 1 else ""
            price = cols[3].text.strip()
            change_24h = cols[4].text.strip()
            market_cap = cols[7].text.strip()

            crypto_data.append({
                "Rank": rank,
                "Name": name,
                "Symbol": symbol,
                "Price": price,
                "24h Change": change_24h,
                "Market Cap": market_cap
            })
        except Exception as e:
            if verbose:
                print(f"[!] Skipped a row due to: {e}")
            continue

    driver.quit()
    return crypto_data

# ---------- SAVE DATA TO EXCEL ----------
def save_to_excel(data, output_file):
    df = pd.DataFrame(data)
    df.to_excel(output_file, index=False)
    wb = load_workbook(output_file)
    ws = wb.active

    # Bold headers and center align
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        max_length = max(len(str(ws.cell(row=r, column=col).value)) for r in range(1, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(col)].width = max_length + 2

    # Conditional formatting for 24h Change
    change_col = None
    for i, cell in enumerate(ws[1], start=1):
        if cell.value == "24h Change":
            change_col = i
            break

    if change_col:
        for row in range(2, ws.max_row + 1):
            value = str(ws.cell(row=row, column=change_col).value)
            if value.startswith("-"):
                ws.cell(row=row, column=change_col).font = Font(color="FF0000")
            else:
                ws.cell(row=row, column=change_col).font = Font(color="008000")

    wb.save(output_file)
    print(f"[+] Data saved to {output_file}")

    # ---------- Try to open Excel file ----------
    try:
        abs_path = os.path.abspath(output_file)
        print(f"[+] Opening Excel file: {abs_path}")
        os.startfile(abs_path)  # Works on Windows
    except Exception:
        try:
            subprocess.run(["start", "excel", abs_path], shell=True)
        except Exception as e:
            print(f"[!] Could not open Excel automatically: {e}")

# ---------- DISPLAY IN TERMINAL ----------
def display_excel_style(data):
    if not data:
        print("No data to display.")
        return

    headers = list(data[0].keys())
    col_widths = {h: max(len(str(row[h])) for row in data + [dict(zip(headers, headers))]) for h in headers}

    print("\n=== Top Cryptocurrencies ===\n")
    header_line = "  ".join(f"{h:<{col_widths[h]}}" for h in headers)
    print(header_line)
    print("-" * len(header_line))

    for row in data:
        line = "  ".join(f"{str(row[h]):<{col_widths[h]}}" for h in headers)
        print(line)

# ---------- MAIN ----------
def main():
    parser = argparse.ArgumentParser(description="Cryptocurrency Price Tracker")
    parser.add_argument("--top", type=int, default=10, help="Number of top coins to track")
    parser.add_argument("--output", type=str, default="crypto_dashboard.xlsx", help="Output Excel filename")
    parser.add_argument("--verbose", action="store_true", help="Enable verbose output")
    args = parser.parse_args()

    output_path = os.path.abspath(args.output)

    if args.verbose:
        print("[*] Starting Cryptocurrency Price Tracker...")
        print(f"    Top coins: {args.top}")
        print(f"    Output file: {output_path}")

    data = scrape_crypto_data(top_n=args.top, verbose=args.verbose, headless=True)
    if not data:
        print("[!] No data scraped. Exiting.")
        return

    display_excel_style(data)
    save_to_excel(data, output_path)

if __name__ == "__main__":
    main()
