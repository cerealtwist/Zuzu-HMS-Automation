"""
Zuzu HMS Invoice Export Bot  (v4)
===================================
Fixes vs v3:
  - START_FROM_HOTEL now means "start FROM this hotel" (inclusive of its unprocessed rows)
    It finds the first row where hotel matches AND remarks is empty, and begins there.
  - Removed triple_click (not in Playwright Python) -- replaced with select_all + fill
  - Date picker now clicks individual calendar days as fallback if text input fails

Requirements:
    pip install playwright openpyxl
    playwright install chromium

Usage:
    python zuzu_invoice_bot.py
"""

import asyncio
import os
import re
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout

# ─────────────────────────────────────────────
# CONFIGURATION -- edit these before running
# ─────────────────────────────────────────────
EXCEL_PATH = r"C:\Users\FD Workspace\Downloads\SteadyPay - Invoice Update.xlsx"
SHEET_NAME       = "NEW OCT 2025"
DOWNLOAD_DIR     = str(Path.home() / "Downloads" / "zuzu_invoices")

# The script will start from the FIRST unprocessed row where hotel name
# contains this string. Set to None to process from the very beginning.
START_FROM_HOTEL = "Kampung 168"

ZUZU_URL         = "https://hms.zuzuhs.com/dashboard/payment"
TIMEOUT          = 20000
DOWNLOAD_TIMEOUT = 90000
PAUSE_BETWEEN    = 2000
# ─────────────────────────────────────────────


def get_hotels_to_process(excel_path, sheet_name, start_from):
    wb = load_workbook(excel_path, read_only=True, data_only=True)
    ws = wb[sheet_name]

    all_rows = []
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if row[0] is None:
            continue
        hotel_name = str(row[1]).strip() if row[1] else ""
        remarks    = str(row[2]).strip().lower() if row[2] else ""
        period     = str(row[3]).strip() if row[3] else ""

        if not hotel_name:
            continue

        if remarks in ("done", "not found"):
            continue  # already processed, skip

        match = re.match(r"(\d{4}-\d{2}-\d{2})\s+to\s+(\d{4}-\d{2}-\d{2})", period)
        if not match:
            continue

        all_rows.append({
            "row":        i,
            "hotel_name": hotel_name,
            "start_date": datetime.strptime(match.group(1), "%Y-%m-%d"),
            "end_date":   datetime.strptime(match.group(2), "%Y-%m-%d"),
            "period_str": period,
        })

    wb.close()

    if start_from is None:
        print(f"Found {len(all_rows)} hotels to process (from beginning).")
        return all_rows

    # Find the index of the FIRST unprocessed row matching start_from
    start_idx = None
    for idx, h in enumerate(all_rows):
        if start_from.lower() in h["hotel_name"].lower():
            start_idx = idx
            break

    if start_idx is None:
        print(f"WARNING: '{start_from}' not found in unprocessed rows. Processing all.")
        return all_rows

    hotels = all_rows[start_idx:]
    print(f"Found {len(hotels)} hotels to process (starting from row {hotels[0]['row']}: {hotels[0]['hotel_name']}).")
    return hotels


async def load_payment_page(page):
    """Navigate to payment dashboard and ensure the filter panel is open."""
    await page.goto(ZUZU_URL, wait_until="networkidle")
    await page.wait_for_timeout(1500)

    filter_toggle = page.locator("#filter-pnl-btn")
    try:
        await filter_toggle.wait_for(state="visible", timeout=TIMEOUT)
    except PlaywrightTimeout:
        raise RuntimeError("Filter toggle not found. Check login status.")

    # Open filter panel if it's collapsed
    search_div = page.locator("#search-div")
    if not await search_div.is_visible():
        await filter_toggle.click()
        await page.wait_for_timeout(800)

    await page.wait_for_selector("#hotel_id", state="visible", timeout=TIMEOUT)


async def select_hotel(page, hotel_name: str) -> bool:
    """Search and select hotel from Select2. Returns True if found."""
    rendered = page.locator("span#select2-hotel_id-container")
    await rendered.click()
    await page.wait_for_timeout(600)

    search_input = page.locator(".select2-search__field").last
    await search_input.fill(hotel_name[:12])
    await page.wait_for_timeout(2000)

    results = page.locator(".select2-results__option")
    count = await results.count()

    if count == 0:
        await page.keyboard.press("Escape")
        return False

    first_text = (await results.first.text_content() or "").strip().lower()
    if "no results" in first_text or "no matches" in first_text:
        await page.keyboard.press("Escape")
        return False

    for idx in range(min(count, 10)):
        text = (await results.nth(idx).text_content() or "").strip()
        if hotel_name.lower() in text.lower() or text.lower() in hotel_name.lower():
            await results.nth(idx).click()
            await page.wait_for_timeout(500)
            return True

    await results.first.click()
    await page.wait_for_timeout(500)
    return True


async def select_country_indonesia(page):
    """Set country to Indonesia."""
    rendered = page.locator("span#select2-country-container")
    await rendered.click()
    await page.wait_for_timeout(500)

    search_input = page.locator(".select2-search__field").last
    await search_input.fill("Indonesia")
    await page.wait_for_timeout(800)

    results = page.locator(".select2-results__option")
    count = await results.count()
    for idx in range(count):
        text = (await results.nth(idx).text_content() or "").strip()
        if text == "Indonesia":
            await results.nth(idx).click()
            await page.wait_for_timeout(400)
            return

    await results.first.click()
    await page.wait_for_timeout(400)


async def set_date_range(page, start_date: datetime, end_date: datetime):
    """Set check-in date range dengan penekanan Enter pada tiap field."""
    await page.click("#checked_in_date")
    await page.wait_for_timeout(1000)

    picker = page.locator(".daterangepicker:visible")
    await picker.wait_for(state="visible", timeout=TIMEOUT)

    # Gunakan format DD/MM/YYYY (Standar umum di sistem wilayah Indonesia)
    # Jika sistem ternyata tetap minta MM/DD/YYYY, ubah kembali ke "%m/%d/%Y"
    start_str = start_date.strftime("%d/%m/%Y")
    end_str   = end_date.strftime("%d/%m/%Y")

    # Input Start Date
    start_input = picker.locator("input[name='daterangepicker_start']")
    await start_input.click()
    await page.keyboard.press("Control+a")
    await page.keyboard.press("Backspace")
    await start_input.type(start_str, delay=50)
    await start_input.press("Enter") # Menekan Enter spesifik pada field ini
    await page.wait_for_timeout(500)

    # Input End Date
    end_input = picker.locator("input[name='daterangepicker_end']")
    await end_input.click()
    await page.keyboard.press("Control+a")
    await page.keyboard.press("Backspace")
    await end_input.type(end_str, delay=50)
    await end_input.press("Enter") # Menekan Enter spesifik pada field ini
    await page.wait_for_timeout(500)

    # Klik Apply
    await picker.locator(".applyBtn").click()

    # Tunggu hingga picker tertutup (tanda apply berhasil)
    try:
        await picker.wait_for(state="hidden", timeout=5000)
    except:
        # Jika belum tertutup, coba klik apply sekali lagi
        await picker.locator(".applyBtn").click()

    await page.wait_for_timeout(1500)

    # Verifikasi apakah input sudah terisi di field utama
    displayed = await page.input_value("#checked_in_date")
    if not displayed or len(displayed.strip()) == 0:
        raise ValueError(f"Date picker tidak menerima input: {start_str} to {end_str}. Periksa apakah format tanggal sudah sesuai (DD/MM atau MM/DD).")

async def get_export_url(page) -> bool:
    """
    Menunggu data muncul, mencentang semua, dan mengeklik tombol Export.
    Returns True jika proses download berhasil dipicu.
    """
    await page.wait_for_timeout(2000)

    # 1. Tunggu baris data muncul di panel yang sedang aktif
    row_locator = page.locator("tr.row-data:visible")
    try:
        await row_locator.first.wait_for(state="visible", timeout=15000)
    except PlaywrightTimeout:
        return False

    # 2. Scroll agar elemen terlihat
    await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")

    # 3. Klik 'Select All' pada panel yang aktif (:visible menghindari strict mode error)
    chk_all = page.locator("input.chk-all.download-excel:visible").first
    try:
        await chk_all.wait_for(state="visible", timeout=5000)
        if not await chk_all.is_checked():
            await chk_all.check()
    except:
        # Fallback: centang satu per satu jika tombol 'Select All' tidak ditemukan
        singles = await page.locator("input.chk-single.download-excel:visible").all()
        for chk in singles:
            await chk.check()

    await page.wait_for_timeout(1000) # Beri jeda agar link Export terupdate

    # 4. Cari tombol Export yang sedang terlihat
    export_btn = page.locator("a.download-excel:visible").first

    try:
        await export_btn.wait_for(state="visible", timeout=5000)
        # Kita tidak lagi me-return href, tapi langsung klik di fungsi process_hotel
        return True
    except PlaywrightTimeout:
        return False


async def process_hotel(page, hotel: dict, download_dir: str) -> str:
    print(f"  Hotel : {hotel['hotel_name']}")
    print(f"  Period: {hotel['period_str']}")

    await load_payment_page(page)

    found = await select_hotel(page, hotel["hotel_name"])
    if not found:
        print(f"  [NOT FOUND] Not in Zuzu dropdown.")
        return "not_found"

    await select_country_indonesia(page)

    try:
        await set_date_range(page, hotel["start_date"], hotel["end_date"])
    except (ValueError, PlaywrightTimeout) as e:
        print(f"  [DATE ERROR] {e}")
        return "error"

    # Beri jeda sejenak agar sistem Zuzu selesai memproses rentang waktu
    await page.wait_for_timeout(2000)

    can_download = await get_export_url(page)

    if not can_download:
        print(f"  [NO INVOICE] No completed payment found for this period.")
        return "error"

    # Proses download dipicu dengan klik tombol secara langsung
    try:
        async with page.expect_download(timeout=DOWNLOAD_TIMEOUT) as dl_info:
            await page.locator("a.download-excel:visible").first.click()

        download  = await dl_info.value
        filename  = download.suggested_filename or f"{hotel['hotel_name']}_{hotel['period_str']}.zip"
        save_path = os.path.join(download_dir, filename)
        await download.save_as(save_path)
        print(f"  [OK] {filename}")
        return "done"
    except Exception as e:
        print(f"  [TIMEOUT/ERROR] Download gagal: {e}")
        return "error"


async def main():
    os.makedirs(DOWNLOAD_DIR, exist_ok=True)

    hotels = get_hotels_to_process(EXCEL_PATH, SHEET_NAME, START_FROM_HOTEL)
    if not hotels:
        print("Nothing to process.")
        return

    log_path = os.path.join(DOWNLOAD_DIR, "run_log.txt")

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False, args=["--start-maximized"])
        context = await browser.new_context(
            accept_downloads=True,
            viewport={"width": 1400, "height": 900}
        )
        page = await context.new_page()

        await page.goto(ZUZU_URL)
        print("\n" + "="*60)
        print("Browser opened. Log in to Zuzu HMS.")
        print("Once on the PAYMENT DASHBOARD, press ENTER here.")
        print("="*60)
        input("\nPress ENTER when ready > ")

        results = {"done": 0, "not_found": 0, "error": 0}

        with open(log_path, "w", encoding="utf-8") as log:
            log.write(f"Run started: {datetime.now()}\n")
            log.write(f"Sheet: {SHEET_NAME} | Total: {len(hotels)}\n\n")

            for idx, hotel in enumerate(hotels, start=1):
                print(f"\n── {idx}/{len(hotels)} (row {hotel['row']}) ──")

                try:
                    status = await process_hotel(page, hotel, DOWNLOAD_DIR)
                except Exception as e:
                    print(f"  [EXCEPTION] {e}")
                    status = "error"
                    try:
                        shot = os.path.join(DOWNLOAD_DIR, f"error_row{hotel['row']}.png")
                        await page.screenshot(path=shot)
                        print(f"  Screenshot: {shot}")
                    except Exception:
                        pass

                results[status] = results.get(status, 0) + 1
                log.write(f"[{status.upper()}] row={hotel['row']} | {hotel['hotel_name']} | {hotel['period_str']}\n")
                log.flush()

                await page.wait_for_timeout(PAUSE_BETWEEN)

        print("\n" + "="*60)
        print("ALL DONE.")
        print(f"  Exported : {results.get('done', 0)}")
        print(f"  Not found: {results.get('not_found', 0)}")
        print(f"  Errors   : {results.get('error', 0)}")
        print(f"  Saved to : {DOWNLOAD_DIR}")
        print(f"  Log      : {log_path}")
        print("="*60)

        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())
