"""Download 835 remittance files for checks listed in an Excel workbook.

Install dependencies with: pip install playwright openpyxl
Then run: python Payerpathcheckdownload.py
"""

from __future__ import annotations

import re
import tkinter as tk
from datetime import date, datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog

from openpyxl import load_workbook
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


ALIASES = {
    "from_date": {"datefrom", "fromdate", "reportdatefrom", "reportdate.from", "startdate"},
    "through_date": {"datethrough", "throughdate", "reportdatethrough", "reportdate.through", "enddate"},
    "check_from": {"checkfrom", "checknumberfrom", "checknumber.from", "check#", "check#from", "checkno", "checknumber"},
    "check_through": {"checkthrough", "checknumberthrough", "checknumber.through", "check#through"},
}


def normalized(value: object) -> str:
    return re.sub(r"[\s_]+", "", str(value or "").strip().lower())


def display_value(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%m/%d/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def choose_workbook(root: tk.Tk) -> Path | None:
    selected = filedialog.askopenfilename(
        title="Select the Excel file with dates and check numbers",
        filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")],
    )
    return Path(selected) if selected else None


def read_rows(path: Path) -> list[dict[str, str]]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheet = workbook.active
    raw_headers = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
    headers = {normalized(label): index for index, label in enumerate(raw_headers) if label is not None}
    columns: dict[str, int | None] = {}
    for key, names in ALIASES.items():
        columns[key] = next((headers[normalized(name)] for name in names if normalized(name) in headers), None)
    if columns["check_from"] is None:
        workbook.close()
        raise ValueError("Could not find a Check# column. Use a header like Check#, Check From, or CheckNumber.From.")

    rows: list[dict[str, str]] = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        item = {key: display_value(row[index]) if index is not None and index < len(row) else "" for key, index in columns.items()}
        if item["check_from"] or item["check_through"]:
            if not item["check_through"]:
                item["check_through"] = item["check_from"]
            rows.append(item)
    workbook.close()
    if not rows:
        raise ValueError("No check numbers were found below the header row.")
    return rows


def set_field(page, selector: str, value: str) -> None:
    if value:
        page.locator(selector).fill(value)


def open_remittances(page) -> None:
    # The report list is in a dropdown that may need its menu button opened first.
    link = page.locator('a[name="Remittances"]')
    if not link.is_visible():
        toggles = page.locator(".dropdown-toggle, .dropdown-container").first
        try:
            if toggles.is_visible():
                toggles.click(timeout=1500)
        except PlaywrightTimeoutError:
            pass
        for candidate in ("Reports", "Report", "dropdown", "Reports Menu"):
            button = page.get_by_text(candidate, exact=True).first
            try:
                if button.is_visible():
                    button.click(timeout=1500)
                    break
            except PlaywrightTimeoutError:
                continue
    link.wait_for(state="visible", timeout=10000)
    link.click()
    page.locator("#SubmitFilter").wait_for(state="visible", timeout=30000)


def run() -> None:
    root = tk.Tk()
    root.withdraw()
    workbook_path = choose_workbook(root)
    if workbook_path is None:
        return
    try:
        rows = read_rows(workbook_path)
    except Exception as exc:
        messagebox.showerror("Excel input error", str(exc), parent=root)
        return

    start_url = simpledialog.askstring(
        "Payer portal", "Enter the payer portal URL to open:", parent=root
    )
    if not start_url:
        return
    output_dir = filedialog.askdirectory(title="Choose where to save the 835 files")
    if not output_dir:
        return
    download_dir = Path(output_dir)
    missing: list[str] = []
    failures: list[str] = []

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=False)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()
        page.goto(start_url)
        messagebox.showinfo(
            "Manual login required",
            "Log in to the payer portal and open the Remittances filter page.\n\n"
            "When the Report Date and Check# fields and Apply Filter button are visible, click OK to start.",
            parent=root,
        )

        for index, item in enumerate(rows, start=1):
            try:
                page.locator("#SubmitFilter").wait_for(state="visible", timeout=30000)
                set_field(page, "#ReportDate_From", item["from_date"])
                set_field(page, "#ReportDate_Through", item["through_date"])
                set_field(page, "#CheckNumber_From", item["check_from"])
                set_field(page, "#CheckNumber_Through", item["check_through"])
                page.locator("#SubmitFilter").click()
                try:
                    page.wait_for_load_state("networkidle", timeout=15000)
                except PlaywrightTimeoutError:
                    pass

                report = page.locator('img[alt="835"]')
                try:
                    report.wait_for(state="visible", timeout=8000)
                except PlaywrightTimeoutError:
                    missing.append(item["check_from"])
                    continue

                filename = f"835_{item['check_from']}.835"
                with page.expect_download(timeout=60000) as download_info:
                    report.click()
                download_info.value.save_as(download_dir / filename)
                if index < len(rows):
                    open_remittances(page)
            except Exception as exc:
                failures.append(f"Check {item['check_from']}: {exc}")
                if index < len(rows):
                    try:
                        open_remittances(page)
                    except Exception:
                        pass

        context.close()
        browser.close()

    summary = f"Finished processing {len(rows)} Excel row(s).\nFiles saved to: {download_dir}"
    if missing:
        summary += "\n\nNo 835 file available for: " + ", ".join(missing)
    if failures:
        summary += "\n\nItems needing attention:\n" + "\n".join(failures)
    messagebox.showinfo("835 download complete", summary, parent=root)
    root.destroy()


if __name__ == "__main__":
    run()
