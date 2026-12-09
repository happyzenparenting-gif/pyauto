"""Collect ten NSE stock quotes and save them to a dated Excel report.

Run on Windows with Chrome and Microsoft Excel installed, and dependencies
from requirements.txt installed.
Move the mouse to the upper-left corner to trigger PyAutoGUI's fail-safe.
"""

from datetime import datetime
from pathlib import Path
import re
import time
import tkinter as tk
from typing import List, Tuple

import pyautogui
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


STOCK_URL = "https://www.nseindia.in/"
PAGE_LOAD_WAIT = 12
APP_START_WAIT = 3

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.5


def set_clipboard(text: str) -> None:
    """Put text on the Windows clipboard so PyAutoGUI can paste it.

    A hidden Tk window owns the clipboard operation: ``clipboard_clear`` and
    ``clipboard_append`` replace its contents, while ``update`` commits them
    before the window is destroyed.
    """
    root = tk.Tk()
    root.withdraw()
    try:
        root.clipboard_clear()
        root.clipboard_append(text)
        root.update()
    finally:
        root.destroy()


def get_clipboard() -> str:
    """Return text copied from Chrome using the system clipboard.

    ``update`` lets Tk read the current clipboard selection; ``clipboard_get``
    returns the copied page text, and ``finally`` closes the hidden Tk window.
    """
    root = tk.Tk()
    root.withdraw()
    try:
        root.update()
        return root.clipboard_get()
    finally:
        root.destroy()


def open_from_run_dialog(app_name: str) -> None:
    """Launch an installed Windows application through the Run dialog.

    The Win+R shortcut opens Run, ``write`` enters the app name, and Enter
    launches it; the final delay allows its window to appear before automation
    continues.
    """
    pyautogui.hotkey("win", "r")
    time.sleep(1)
    pyautogui.write(app_name, interval=0.05)
    pyautogui.press("enter")
    time.sleep(APP_START_WAIT)


def extract_top_ten_stocks(
    page_text: str,
) -> List[Tuple[str, str, str, str, float]]:
    """Find the ten highest daily percentage changes among NIFTY 50 stocks.

    Whitespace is normalized, then a regular expression matches each quote
    card's symbol, price, absolute change, and percentage change. Duplicate
    symbols are ignored, and the ten highest percentage changes are returned
    first. Raise an error if fewer than ten valid quotes were copied.
    """
    normalized_text = " ".join(page_text.split())
    stock_pattern = re.compile(
        r"\b(?P<symbol>[A-Z][A-Z0-9&-]{0,19})\s+"
        r"(?P<price>\d{1,3}(?:,\d{3})*\.\d{2})\s+"
        r"(?P<change>[+-]?\d{1,3}(?:,\d{3})*\.\d{2})\s+"
        r"\(\s*(?P<percent>[+-]?\d+(?:\.\d+)?%)\s*\)"
    )
    quotes: List[Tuple[str, str, str, str, float]] = []
    seen_symbols = set()
    for match in stock_pattern.finditer(normalized_text):
        symbol = match.group("symbol")
        if symbol in seen_symbols:
            continue
        percent_text = match.group("percent")
        quotes.append(
            (
                symbol,
                match.group("price"),
                match.group("change"),
                percent_text,
                float(percent_text.rstrip("%")),
            )
        )
        seen_symbols.add(symbol)

    if len(quotes) < 10:
        raise RuntimeError(
            f"Found only {len(quotes)} stock quotes; at least 10 are required. "
            "Check that the NSE homepage and its NIFTY 50 quote cards loaded."
        )

    quotes.sort(key=lambda quote: quote[4], reverse=True)
    return quotes[:10]


def create_excel_report(
    stock_quotes: List[Tuple[str, str, str, str, float]],
    captured_at: datetime,
    file_path: Path,
) -> None:
    """Write and validate the dated Excel workbook with openpyxl.

    The function creates a worksheet with one row per ranked quote, formats
    prices and percentage changes, and saves directly to ``file_path`` rather
    than relying on Excel's Save As dialog. It reopens the saved workbook to
    verify that the expected rows and columns are present.
    """
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Top 10 Stocks"
    worksheet.append(
        [
            "Rank",
            "Symbol",
            "Price (INR)",
            "Change (INR)",
            "Change (%)",
            "Date & time",
        ]
    )
    date_text = captured_at.strftime("%Y-%m-%d %H:%M:%S %Z")

    for rank, quote in enumerate(stock_quotes, start=1):
        worksheet.append(
            [
                rank,
                quote[0],
                float(quote[1].replace(",", "")),
                float(quote[2].replace(",", "")),
                quote[4] / 100,
                date_text,
            ]
        )

    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for row in worksheet.iter_rows(min_row=2):
        row[2].number_format = '#,##0.00;[Red]-#,##0.00'
        row[3].number_format = '#,##0.00;[Red]-#,##0.00'
        row[4].number_format = '0.00%;[Red]-0.00%'

    for column_index, column_cells in enumerate(worksheet.columns, start=1):
        longest_value = max(len(str(cell.value or "")) for cell in column_cells)
        worksheet.column_dimensions[get_column_letter(column_index)].width = min(
            longest_value + 2, 28
        )

    workbook.save(file_path)
    if not file_path.is_file() or file_path.stat().st_size == 0:
        raise RuntimeError(f"Excel workbook was not created: {file_path}")

    check_workbook = load_workbook(file_path, read_only=True, data_only=True)
    try:
        saved_sheet = check_workbook["Top 10 Stocks"]
        if saved_sheet.max_row != len(stock_quotes) + 1 or saved_sheet.max_column != 6:
            raise RuntimeError(
                f"Workbook validation failed; expected 1 header and "
                f"{len(stock_quotes)} stock rows: {file_path}"
            )
    finally:
        check_workbook.close()


def open_report_in_excel(file_path: Path) -> None:
    """Open the already-saved workbook in Excel for the final screenshot.

    The Windows Run dialog launches Excel with the workbook path as an
    argument. After a short load delay, the window is maximized and selection
    is moved to the first cell before the screenshot is taken.
    """
    pyautogui.hotkey("win", "r")
    time.sleep(1)
    set_clipboard(f'excel "{file_path}"')
    pyautogui.hotkey("ctrl", "v")
    pyautogui.press("enter")
    time.sleep(5)
    pyautogui.hotkey("win", "up")
    pyautogui.hotkey("ctrl", "home")
    time.sleep(1)


def main() -> None:
    """Capture and export a timestamped top-ten NIFTY 50 stock report.

    PyAutoGUI opens the NSE homepage in Chrome and copies its page text.
    ``extract_top_ten_stocks`` selects the ten highest daily percentage changes.
    The script writes a dated workbook directly with openpyxl, validates the
    saved rows, opens that workbook in Excel, and saves a screenshot of the
    finished sheet. Progress is printed at each stage so the run can be
    monitored in the terminal.
    """
    print("[1/6] Opening Chrome and loading the NSE homepage...", flush=True)
    open_from_run_dialog("chrome")
    pyautogui.hotkey("ctrl", "l")
    pyautogui.write(STOCK_URL, interval=0.02)
    pyautogui.press("enter")
    print(f"[2/6] Waiting {PAGE_LOAD_WAIT} seconds for stock quotes...", flush=True)
    time.sleep(PAGE_LOAD_WAIT)
    pyautogui.hotkey("ctrl", "a")
    pyautogui.hotkey("ctrl", "c")
    time.sleep(1)

    print("[3/6] Reading and ranking the displayed stock quotes...", flush=True)
    stock_quotes = extract_top_ten_stocks(get_clipboard())
    report_time = datetime.now().astimezone()
    date_text = report_time.strftime("%Y-%m-%d %H:%M:%S %Z")
    filename_date = report_time.strftime("%Y-%m-%d")
    output_dir = Path(__file__).resolve().parent
    workbook_path = output_dir / f"daily_report_{filename_date}.xlsx"
    screenshot_path = output_dir / f"daily_report_{filename_date}.png"

    print("Top 10 NIFTY 50 stocks by daily percentage change:", flush=True)
    for rank, quote in enumerate(stock_quotes, start=1):
        print(
            f"  {rank:>2}. {quote[0]}: INR {quote[1]} "
            f"({quote[3]}; change {quote[2]})",
            flush=True,
        )

    print(f"[4/6] Writing workbook to {workbook_path}...", flush=True)
    create_excel_report(stock_quotes, report_time, workbook_path)
    print(
        f"Workbook export verified ({workbook_path.stat().st_size} bytes).",
        flush=True,
    )

    print("[5/6] Opening the saved report in Excel...", flush=True)
    open_report_in_excel(workbook_path)
    print(f"[6/6] Saving screenshot to {screenshot_path}...", flush=True)
    pyautogui.screenshot().save(str(screenshot_path))
    if not screenshot_path.is_file() or screenshot_path.stat().st_size == 0:
        raise RuntimeError(f"Excel screenshot was not created: {screenshot_path}")
    print("Report completed successfully.", flush=True)
    print(f"Workbook: {workbook_path}", flush=True)
    print(f"Screenshot: {screenshot_path}", flush=True)


if __name__ == "__main__":
    main()