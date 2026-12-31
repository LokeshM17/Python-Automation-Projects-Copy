"""
Download all UNREAD faxes from the Concord NEXTSTEP inbox and keep an Excel report.

Flow:
  1. Opens a visible Chromium window at https://nextstep.concord.net/
  2. YOU log in manually and open the inbox (grid with the fax list).
  3. Press Enter in the terminal.
  4. The script reads every row of the grid, then for each unread (bold) fax:
     right-click -> Download -> dialog "Download" button -> saves the file to
     ./Fax download/<YYYY-MM-DD>/ and marks the fax as read in the portal.
  5. It writes/updates ./Fax download/Fax Report.xlsx with every fax seen:
     Direction, Date & Time, From, To, Pages, Status (Downloaded / Not Downloaded),
     Download Date, Download Time, File Name.

Setup:
    pip install playwright openpyxl
    playwright install chromium

Run:
    python download_unread_faxes.py
"""

import json
import re
import sys
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from playwright.sync_api import (
    Page,
    TimeoutError as PWTimeout,
    sync_playwright,
)

PORTAL_URL = "https://nextstep.concord.net/"

BASE_DIR = Path.cwd() / "Fax download"
# <folder where you run python>/Fax download/<current date>/
DOWNLOAD_DIR = BASE_DIR / date.today().strftime("%Y-%m-%d")
PROFILE_DIR = Path.cwd() / ".nextstep_profile"  # keeps your session between runs

RECORDS_FILE = BASE_DIR / "fax_records.json"  # every fax ever seen + download status
OLD_LOG_FILE = BASE_DIR / "downloaded_log.json"  # from the previous script version
REPORT_FILE = BASE_DIR / "Fax Report.xlsx"

ROWS = "#faxgrid .k-grid-content tr.k-master-row"
DOWNLOAD_ITEM = "#download-context"  # right-click menu -> Download
DIALOG_DOWNLOAD_BTN = "#download-btn"  # "Download" button in the export dialog
MARK_READ_ITEM = "#markasread-context"  # right-click menu -> Mark as read

DOWNLOADED = "Downloaded"
NOT_DOWNLOADED = "Not Downloaded"


# --------------------------------------------------------------------------
# Records (local database of every fax seen) + Excel report
# --------------------------------------------------------------------------
def load_records() -> dict:
    records: dict = {}
    if RECORDS_FILE.exists():
        try:
            records = json.loads(RECORDS_FILE.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            records = {}

    # One-time migration of the older "downloaded_log.json"
    if OLD_LOG_FILE.exists():
        try:
            old = json.loads(OLD_LOG_FILE.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            old = {}
        for fid, v in old.items():
            rec = records.setdefault(fid, {})
            rec.setdefault("direction", "")
            rec.setdefault("date", v.get("date", ""))
            rec.setdefault("from", v.get("from", ""))
            rec.setdefault("to", "")
            rec.setdefault("pages", v.get("pages", ""))
            if rec.get("status") != DOWNLOADED:
                rec["status"] = DOWNLOADED
                rec["download_date"] = v.get("downloaded_on", "")
                rec["download_time"] = ""
                rec["file_name"] = ""
    return records


def save_records(records: dict) -> None:
    BASE_DIR.mkdir(parents=True, exist_ok=True)
    RECORDS_FILE.write_text(json.dumps(records, indent=2), encoding="utf-8")


def _sort_key(rec: dict):
    try:
        return datetime.strptime(rec.get("date", ""), "%m/%d/%Y %I:%M %p")
    except ValueError:
        return datetime.min


def write_report(records: dict) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Fax Report"

    headers = [
        "S.No", "Direction", "Date & Time", "From", "To", "Pages",
        "Status", "Download Date", "Download Time", "File Name", "Message ID",
    ]
    ws.append(headers)

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="1F4E78")
    green = PatternFill("solid", fgColor="C6EFCE")
    red = PatternFill("solid", fgColor="FFC7CE")

    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    ordered = sorted(records.items(), key=lambda kv: _sort_key(kv[1]), reverse=True)
    for n, (fid, r) in enumerate(ordered, start=1):
        status = r.get("status", NOT_DOWNLOADED)
        ws.append([
            n,
            r.get("direction", ""),
            r.get("date", ""),
            r.get("from", ""),
            r.get("to", ""),
            r.get("pages", ""),
            status,
            r.get("download_date", ""),
            r.get("download_time", ""),
            r.get("file_name", ""),
            fid,
        ])
        for c in ws[ws.max_row]:
            c.border = border
            c.alignment = Alignment(vertical="center")
        # keep phone numbers as text, pages as number
        for col in (4, 5):
            ws.cell(ws.max_row, col).number_format = "@"
        pages = ws.cell(ws.max_row, 6)
        if str(pages.value).isdigit():
            pages.value = int(pages.value)
        status_cell = ws.cell(ws.max_row, 7)
        status_cell.fill = green if status == DOWNLOADED else red
        status_cell.font = Font(bold=True)

    widths = [7, 12, 22, 16, 16, 8, 16, 15, 15, 60, 28]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    BASE_DIR.mkdir(parents=True, exist_ok=True)
    path = REPORT_FILE
    try:
        wb.save(path)
    except PermissionError:  # report is open in Excel
        path = BASE_DIR / f"Fax Report {datetime.now():%Y%m%d_%H%M%S}.xlsx"
        wb.save(path)
        print(f"  ! 'Fax Report.xlsx' is open in Excel - saved as {path.name} instead")
    return path


# --------------------------------------------------------------------------
# Portal helpers
# --------------------------------------------------------------------------
def safe(text: str) -> str:
    return re.sub(r"[^\w.\-]+", "_", text).strip("_")


def direction_of(row) -> str:
    cls = row.locator("td[role=gridcell] i.fa").first.get_attribute("class") or ""
    if "inbound" in cls:
        return "Inbound"
    if "outbound" in cls:
        return "Outbound"
    m = re.search(r"fa-([\w\-]+)", cls.replace("fa ", "", 1))
    return m.group(1) if m else ""


def scan_grid(page: Page) -> list[dict]:
    """Read every row of the grid (read and unread)."""
    items = []
    rows = page.locator(ROWS)
    for i in range(rows.count()):
        row = rows.nth(i)
        cells = row.locator("td[role=gridcell]")
        n = cells.count()
        # last 4 cells: Date & Time | From | To | Pages
        dt, frm, to, pages = (cells.nth(n - 4 + k).inner_text().strip() for k in range(4))
        items.append({
            "id": row.get_attribute("id"),
            "direction": direction_of(row),
            "date": dt,
            "from": frm,
            "to": to,
            "pages": pages,
            "unread": "k-bold-tr" in (row.get_attribute("class") or ""),
        })
    return items


def mark_as_read(page: Page, row_id: str) -> bool:
    """Right-click the fax and choose 'Mark as read' so it is no longer unread."""
    row = page.locator(f'tr[id="{row_id}"]')
    if row.count() == 0:
        return False
    if "k-bold-tr" not in (row.get_attribute("class") or ""):
        return True  # already read (the portal marked it when downloaded)

    row.locator("td[role=gridcell]").nth(-4).click(button="right")
    item = page.locator(MARK_READ_ITEM)
    try:
        item.wait_for(state="visible", timeout=5000)
    except PWTimeout:
        page.keyboard.press("Escape")  # hidden => portal already treats it as read
        return True
    item.click()
    page.wait_for_timeout(1500)
    return True


def download_one(page: Page, item: dict, index: int) -> str | None:
    """Returns the saved file name, or None on failure."""
    row = page.locator(f'tr[id="{item["id"]}"]')
    if row.count() == 0:
        print(f"  ! row {item['id']} not found (grid refreshed?) - skipping")
        return None

    row.scroll_into_view_if_needed()
    row.locator("td[role=gridcell]").nth(-4).click(button="right")

    menu_item = page.locator(DOWNLOAD_ITEM)
    try:
        menu_item.wait_for(state="visible", timeout=5000)
    except PWTimeout:
        print("  ! 'Download' option not visible (maybe disabled for this fax) - skipping")
        page.keyboard.press("Escape")
        return None

    menu_item.click()

    # A dialog opens; click its "Download" button to start the real download
    dialog_btn = page.locator(DIALOG_DOWNLOAD_BTN)
    try:
        dialog_btn.wait_for(state="visible", timeout=15_000)
        page.wait_for_function(
            "() => { const b = document.querySelector('#download-btn'); return b && !b.disabled; }",
            timeout=30_000,
        )
    except PWTimeout:
        print("  ! download dialog did not become ready - skipping")
        page.keyboard.press("Escape")
        return None

    try:
        with page.expect_download(timeout=120_000) as dl_info:
            dialog_btn.click()
        download = dl_info.value
    except PWTimeout:
        print("  ! no download started within 120s - skipping")
        return None

    try:  # let the dialog close before moving to the next fax
        dialog_btn.wait_for(state="hidden", timeout=10_000)
    except PWTimeout:
        page.keyboard.press("Escape")

    name = f"{index:02d}_{safe(item['date'])}_from_{safe(item['from'])}_{safe(download.suggested_filename)}"
    download.save_as(DOWNLOAD_DIR / name)
    print(f"  saved -> {DOWNLOAD_DIR / name}")
    return name


# --------------------------------------------------------------------------
def main() -> None:
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    records = load_records()

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(PROFILE_DIR),
            headless=False,
            accept_downloads=True,
            viewport={"width": 1600, "height": 900},
        )
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(PORTAL_URL)

        input(
            "\nLog in manually in the browser window and open the inbox.\n"
            "When the fax list is visible, press Enter here to continue... "
        )

        try:
            page.wait_for_selector(ROWS, timeout=30_000)
        except PWTimeout:
            print("Could not find the fax grid. Open the inbox folder and try again.")
            context.close()
            sys.exit(1)

        # 1) Snapshot the whole grid into the records (before anything gets marked read)
        grid = scan_grid(page)
        for it in grid:
            rec = records.setdefault(it["id"], {"status": NOT_DOWNLOADED})
            rec.update({k: it[k] for k in ("direction", "date", "from", "to", "pages")})
            rec.setdefault("status", NOT_DOWNLOADED)

        todo = [it for it in grid if it["unread"] and records[it["id"]]["status"] != DOWNLOADED]
        already = [it for it in grid if it["unread"] and records[it["id"]]["status"] == DOWNLOADED]
        if already:
            print(f"\nSkipping {len(already)} fax(es) already downloaded earlier.")
        print(f"\nFaxes in grid: {len(grid)}   New unread to download: {len(todo)}")
        for it in todo:
            print(f"  {it['date']}  from {it['from']}  ({it['pages']} pages)")

        # 2) Download + mark as read
        ok = 0
        try:
            for idx, item in enumerate(todo, start=1):
                print(f"\n[{idx}/{len(todo)}] {item['date']} from {item['from']}")
                name = download_one(page, item, idx)
                if name:
                    ok += 1
                    now = datetime.now()
                    records[item["id"]].update({
                        "status": DOWNLOADED,
                        "download_date": now.strftime("%Y-%m-%d"),
                        "download_time": now.strftime("%H:%M:%S"),
                        "file_name": name,
                    })
                    save_records(records)  # record first, then mark as read
                    if mark_as_read(page, item["id"]):
                        print("  marked as read")
                    else:
                        print("  ! could not mark as read (logged locally, will not re-download)")
                page.wait_for_timeout(1000)
        finally:
            save_records(records)
            report = write_report(records)
            print(f"\nDone. {ok}/{len(todo)} downloaded to {DOWNLOAD_DIR.resolve()}")
            print(f"Report: {report.resolve()}")
            context.close()


if __name__ == "__main__":
    main()
