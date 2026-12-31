import os
import csv
import time
import re
import traceback
import shutil
from datetime import datetime
from copy import copy

import tkinter as tk
from tkinter import messagebox, filedialog

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from selenium.common.exceptions import (
    TimeoutException,
    StaleElementReferenceException,
    ElementClickInterceptedException,
    ElementNotInteractableException,
    NoSuchElementException,
    WebDriverException
)

from webdriver_manager.chrome import ChromeDriverManager


# ============================================================
# CONFIGURATION
# ============================================================

LOGIN_URL = "https://login.ehryourway.com/"


# ============================================================
# TIMING
# ============================================================

PAGE_WAIT = 120

ELEMENT_WAIT = 30

PREVIEW_WAIT = 45

EFORMAT_WAIT = 45

DOWNLOAD_WAIT = 120

CLOSE_WAIT = 30

NEXT_PAGE_WAIT = 45

RETRY_DELAY = 1

SMALL_DELAY = 0.5

DOWNLOAD_STABLE_CHECKS = 4

FIRST_DOWNLOAD_EXTRA_WAIT = 3

DOWNLOAD_CLICK_RETRIES = 3


# ============================================================
# GLOBAL PATHS
# ============================================================

BASE_FOLDER = ""

DOWNLOAD_FOLDER = ""

E835_FOLDER = ""

EXCEL_FILE = ""

CSV_FILE = ""

DEBUG_FOLDER = ""


# ============================================================
# COLUMN NAMES
# ============================================================

EXCEL_COLUMNS = [
    "Page Number",
    "Row Number",
    "ERA File Name",
    "Check Received Date",
    "Health Plan Name",
    "Check Number",
    "Billed Amount",
    "Paid Amount",
    "Remaining Amount",
    "Download Status",
    "Downloaded File",
    "Downloaded Path",
    "Error",
    "Processed Date",
    "Processed Time"
]


# ============================================================
# LOGGING
# ============================================================

def log(message, level="INFO"):

    now = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    print(
        f"[{now}] [{level}] {message}"
    )


def section(title):

    print()
    print("=" * 100)
    print(title)
    print("=" * 100)


# ============================================================
# TEXT CLEANING
# ============================================================

def clean_text(value):

    if value is None:
        return ""

    value = str(value)

    value = value.replace("\r", " ")
    value = value.replace("\n", " ")
    value = value.replace("\t", " ")

    value = re.sub(
        r"\s+",
        " ",
        value
    )

    return value.strip()


# ============================================================
# SAFE TEXT
# ============================================================

def safe_text(element):

    try:

        value = element.text

        if value:
            return clean_text(value)

        value = element.get_attribute(
            "textContent"
        )

        return clean_text(value)

    except Exception:

        return ""


# ============================================================
# SAFE ATTRIBUTE
# ============================================================

def safe_attr(
    element,
    attribute
):

    try:

        return clean_text(
            element.get_attribute(
                attribute
            )
        )

    except Exception:

        return ""


# ============================================================
# GUI - SELECT FOLDER
# ============================================================

def select_folder_gui():

    selected_folder = {
        "path": ""
    }

    root = tk.Tk()

    root.title(
        "835 ERA Download Bot"
    )

    root.geometry(
        "620x300"
    )

    root.resizable(
        False,
        False
    )

    root.configure(
        bg="#1e1e1e"
    )

    root.update_idletasks()

    width = 620
    height = 300

    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()

    x = int(
        (screen_width - width) / 2
    )

    y = int(
        (screen_height - height) / 2
    )

    root.geometry(
        f"{width}x{height}+{x}+{y}"
    )

    title = tk.Label(
        root,
        text="835 ERA DOWNLOAD BOT",
        font=("Segoe UI", 18, "bold"),
        bg="#1e1e1e",
        fg="white"
    )

    title.pack(
        pady=(25, 10)
    )

    info = tk.Label(
        root,
        text=(
            "Select the folder where the bot should save\n"
            "the 835 ERA files and tracking reports."
        ),
        font=("Segoe UI", 10),
        bg="#1e1e1e",
        fg="#cccccc",
        justify="center"
    )

    info.pack(
        pady=(0, 15)
    )

    path_var = tk.StringVar()

    path_label = tk.Label(
        root,
        textvariable=path_var,
        font=("Segoe UI", 9),
        bg="#1e1e1e",
        fg="#00d7ff",
        wraplength=570,
        justify="center"
    )

    path_label.pack(
        pady=(0, 15)
    )

    def choose_folder():

        folder = filedialog.askdirectory(
            parent=root,
            title="Select 835 ERA Download Folder"
        )

        if folder:

            selected_folder["path"] = os.path.abspath(
                folder
            )

            path_var.set(
                selected_folder["path"]
            )

            log(
                f"Selected download folder: "
                f"{selected_folder['path']}",
                "PASS"
            )

    def start_automation():

        if not selected_folder["path"]:

            messagebox.showwarning(
                "Folder Required",
                "Please select the download folder before starting automation.",
                parent=root
            )

            return

        root.withdraw()
        root.quit()

    button_frame = tk.Frame(
        root,
        bg="#1e1e1e"
    )

    button_frame.pack(
        pady=10
    )

    select_button = tk.Button(
        button_frame,
        text="Select Download Folder",
        command=choose_folder,
        font=("Segoe UI", 10, "bold"),
        width=22,
        height=2,
        cursor="hand2"
    )

    select_button.grid(
        row=0,
        column=0,
        padx=8
    )

    start_button = tk.Button(
        button_frame,
        text="Start Automation",
        command=start_automation,
        font=("Segoe UI", 10, "bold"),
        width=20,
        height=2,
        cursor="hand2"
    )

    start_button.grid(
        row=0,
        column=1,
        padx=8
    )

    def close_launcher():

        selected_folder["path"] = ""

        root.quit()
        root.destroy()

    root.protocol(
        "WM_DELETE_WINDOW",
        close_launcher
    )

    root.mainloop()

    try:
        root.destroy()
    except Exception:
        pass

    return selected_folder["path"]


# ============================================================
# INITIALIZE PATHS
# ============================================================

def initialize_paths(folder):

    global BASE_FOLDER
    global DOWNLOAD_FOLDER
    global E835_FOLDER
    global EXCEL_FILE
    global CSV_FILE
    global DEBUG_FOLDER

    BASE_FOLDER = os.path.abspath(
        folder
    )

    # IMPORTANT:
    # Use a dedicated temporary download folder.
    DOWNLOAD_FOLDER = os.path.join(
        BASE_FOLDER,
        "Downloads"
    )

    E835_FOLDER = os.path.join(
        BASE_FOLDER,
        "835"
    )

    EXCEL_FILE = os.path.join(
        BASE_FOLDER,
        "835_ERA_Download_Tracking.xlsx"
    )

    CSV_FILE = os.path.join(
        BASE_FOLDER,
        "835_ERA_Download_Tracking.csv"
    )

    DEBUG_FOLDER = os.path.join(
        BASE_FOLDER,
        "Debug"
    )

    os.makedirs(
        BASE_FOLDER,
        exist_ok=True
    )

    os.makedirs(
        DOWNLOAD_FOLDER,
        exist_ok=True
    )

    os.makedirs(
        E835_FOLDER,
        exist_ok=True
    )

    os.makedirs(
        DEBUG_FOLDER,
        exist_ok=True
    )

    log(
        f"Base folder: {BASE_FOLDER}",
        "PASS"
    )

    log(
        f"Temporary download folder: {DOWNLOAD_FOLDER}",
        "PASS"
    )

    log(
        f"Final 835 folder: {E835_FOLDER}",
        "PASS"
    )

    log(
        f"Excel report: {EXCEL_FILE}",
        "PASS"
    )

    log(
        f"CSV report: {CSV_FILE}",
        "PASS"
    )


# ============================================================
# LOGIN MESSAGE
# ============================================================

def show_login_message():

    root = tk.Tk()

    root.withdraw()

    messagebox.showinfo(
        "Complete Login",
        (
            "Chrome has been opened.\n\n"
            "Please complete the login:\n\n"
            "• Username\n"
            "• Password\n"
            "• OTP / MFA\n\n"
            "After login is completely finished,\n"
            "click OK to continue."
        )
    )

    root.destroy()


# ============================================================
# NAVIGATION MESSAGE
# ============================================================

def show_navigation_message():

    root = tk.Tk()

    root.withdraw()

    messagebox.showinfo(
        "835 Page Required",
        (
            "Please manually navigate to the 835 ERA page.\n\n"
            "Make sure:\n\n"
            "1. The 835 grid is visible.\n"
            "2. Required date/filter is selected.\n"
            "3. First page of records is visible.\n"
            "4. Do NOT click Preview.\n\n"
            "After the 835 grid is ready,\n"
            "click OK."
        )
    )

    root.destroy()


# ============================================================
# CREATE DRIVER
# ============================================================

def create_driver():

    options = webdriver.ChromeOptions()

    options.add_argument(
        "--start-maximized"
    )

    options.add_argument(
        "--disable-blink-features=AutomationControlled"
    )

    options.add_experimental_option(
        "excludeSwitches",
        ["enable-automation"]
    )

    options.add_experimental_option(
        "useAutomationExtension",
        False
    )

    options.add_argument(
        "--disable-notifications"
    )

    options.add_argument(
        "--disable-popup-blocking"
    )

    download_path = os.path.abspath(
        DOWNLOAD_FOLDER
    )

    prefs = {

        "download.default_directory":
            download_path,

        "download.prompt_for_download":
            False,

        "download.directory_upgrade":
            True,

        "safebrowsing.enabled":
            True,

        "profile.default_content_setting_values.automatic_downloads":
            1
    }

    options.add_experimental_option(
        "prefs",
        prefs
    )

    driver = webdriver.Chrome(
        service=Service(
            ChromeDriverManager().install()
        ),
        options=options
    )

    driver.set_page_load_timeout(
        PAGE_WAIT
    )

    driver.implicitly_wait(
        1
    )

    # Configure Chrome download directory
    try:

        driver.execute_cdp_cmd(
            "Browser.setDownloadBehavior",
            {
                "behavior": "allow",
                "downloadPath": download_path,
                "eventsEnabled": True
            }
        )

        log(
            f"Chrome download path configured: {download_path}",
            "PASS"
        )

    except Exception as e:

        log(
            f"Browser.setDownloadBehavior failed: {e}",
            "WARN"
        )

        try:

            driver.execute_cdp_cmd(
                "Page.setDownloadBehavior",
                {
                    "behavior": "allow",
                    "downloadPath": download_path
                }
            )

            log(
                "Chrome Page download path configured.",
                "PASS"
            )

        except Exception as e2:

            log(
                f"Page.setDownloadBehavior failed: {e2}",
                "WARN"
            )

    return driver


# ============================================================
# WAIT FOR PAGE
# ============================================================

def wait_for_page(driver):

    try:

        WebDriverWait(
            driver,
            PAGE_WAIT
        ).until(
            lambda d:
            d.execute_script(
                "return document.readyState"
            ) == "complete"
        )

    except Exception:

        pass

    time.sleep(
        SMALL_DELAY
    )


# ============================================================
# FIND 835 FORM
# ============================================================

def find_835_form(driver):

    try:

        return WebDriverWait(
            driver,
            ELEMENT_WAIT
        ).until(
            EC.presence_of_element_located(
                (
                    By.ID,
                    "frmBilling835ERAChecksReportMainView"
                )
            )
        )

    except TimeoutException:

        return None


# ============================================================
# FIND GRID ROWS
# ============================================================

def find_grid_rows(driver):

    xpaths = [

        (
            "//form[@id='frmBilling835ERAChecksReportMainView']"
            "//tbody/tr[.//div[@ng-bind='dataItem.ERAFileName']]"
        ),

        (
            "//form[@id='frmBilling835ERAChecksReportMainView']"
            "//tr[.//div[@ng-bind='dataItem.ERAFileName']]"
        ),

        (
            "//tr[.//div[@ng-bind='dataItem.ERAFileName']]"
        )
    ]

    for xpath in xpaths:

        try:

            rows = driver.find_elements(
                By.XPATH,
                xpath
            )

            valid_rows = []

            for row in rows:

                try:

                    if not row.is_displayed():
                        continue

                    era_elements = row.find_elements(
                        By.XPATH,
                        ".//div[@ng-bind='dataItem.ERAFileName']"
                    )

                    if era_elements:

                        valid_rows.append(
                            row
                        )

                except Exception:

                    continue

            if valid_rows:

                return valid_rows

        except Exception:

            continue

    return []


# ============================================================
# EXTRACT ROW FIELD
# ============================================================

def extract_row_field(
    row,
    xpath,
    title=""
):

    try:

        element = row.find_element(
            By.XPATH,
            xpath
        )

        value = safe_text(
            element
        )

        if not value:

            value = safe_attr(
                element,
                "title"
            )

        return value

    except Exception:

        if title:

            log(
                f"{title} not found.",
                "WARN"
            )

        return ""


# ============================================================
# EXTRACT ALL PAGE ROWS
# ============================================================

def extract_all_page_rows(
    driver,
    page_number
):

    section(
        f"EXTRACTING TRACKING INFORMATION - PAGE {page_number}"
    )

    rows = find_grid_rows(
        driver
    )

    log(
        f"Grid rows detected: {len(rows)}",
        "PASS"
    )

    records = []

    for row_number, row in enumerate(
        rows,
        start=1
    ):

        try:

            era_file = extract_row_field(
                row,
                ".//div[@ng-bind='dataItem.ERAFileName']",
                "ERA File Name"
            )

            check_date = extract_row_field(
                row,
                ".//span[@ng-bind='dataItem.CheckReceivedDate']",
                "Check Received Date"
            )

            health_plan = extract_row_field(
                row,
                ".//div[@ng-bind='dataItem.HealthPlanName']",
                "Health Plan Name"
            )

            check_number = extract_row_field(
                row,
                ".//span[@ng-bind='dataItem.CheckNumber']",
                "Check Number"
            )

            amount_cells = row.find_elements(
                By.XPATH,
                ".//td[contains(@class,'gridImageAlign-right')]"
            )

            amounts = []

            for cell in amount_cells:

                value = safe_text(
                    cell
                )

                if value:

                    amounts.append(
                        value
                    )

            billed = (
                amounts[0]
                if len(amounts) >= 1
                else ""
            )

            paid = (
                amounts[1]
                if len(amounts) >= 2
                else ""
            )

            remaining = (
                amounts[2]
                if len(amounts) >= 3
                else ""
            )

            record = {

                "Page Number":
                    page_number,

                "Row Number":
                    row_number,

                "ERA File Name":
                    era_file,

                "Check Received Date":
                    check_date,

                "Health Plan Name":
                    health_plan,

                "Check Number":
                    check_number,

                "Billed Amount":
                    billed,

                "Paid Amount":
                    paid,

                "Remaining Amount":
                    remaining,

                "Download Status":
                    "Not Completed",

                "Downloaded File":
                    "",

                "Downloaded Path":
                    "",

                "Error":
                    "",

                "Processed Date":
                    "",

                "Processed Time":
                    ""
            }

            records.append(
                record
            )

            log(
                f"Row {row_number}: "
                f"{era_file} | "
                f"{check_date} | "
                f"{health_plan} | "
                f"Check: {check_number} | "
                f"Billed: {billed} | "
                f"Paid: {paid} | "
                f"Remaining: {remaining}",
                "PASS"
            )

        except Exception as e:

            log(
                f"Unable to extract row {row_number}: {e}",
                "WARN"
            )

    log(
        f"Total records captured on page {page_number}: "
        f"{len(records)}",
        "PASS"
    )

    return records


# ============================================================
# CREATE WORKBOOK
# ============================================================

def create_new_workbook():

    wb = Workbook()

    ws = wb.active

    ws.title = "835 Tracking"

    for column_index, column_name in enumerate(
        EXCEL_COLUMNS,
        start=1
    ):

        cell = ws.cell(
            row=1,
            column=column_index,
            value=column_name
        )

        font = copy(
            cell.font
        )

        font.bold = True

        cell.font = font

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    ws.freeze_panes = "A2"

    return wb


# ============================================================
# FIND EXISTING EXCEL RECORD
# ============================================================

def find_existing_excel_record(
    ws,
    era_file,
    check_number
):

    era_file = clean_text(
        era_file
    )

    check_number = clean_text(
        check_number
    )

    for row_index in range(
        2,
        ws.max_row + 1
    ):

        existing_era = clean_text(
            ws.cell(
                row=row_index,
                column=3
            ).value
        )

        existing_check = clean_text(
            ws.cell(
                row=row_index,
                column=6
            ).value
        )

        if (
            existing_era == era_file
            and
            existing_check == check_number
        ):

            return row_index

    return None


# ============================================================
# FORMAT EXCEL SHEET
# ============================================================

def format_excel_sheet(ws):

    widths = {

        1: 12,
        2: 10,
        3: 55,
        4: 20,
        5: 50,
        6: 20,
        7: 18,
        8: 18,
        9: 20,
        10: 20,
        11: 55,
        12: 100,
        13: 70,
        14: 18,
        15: 18
    }

    for column_index, width in widths.items():

        ws.column_dimensions[
            get_column_letter(
                column_index
            )
        ].width = width

    for row in ws.iter_rows():

        for cell in row:

            cell.alignment = Alignment(
                vertical="center"
            )

    for cell in ws[1]:

        font = copy(
            cell.font
        )

        font.bold = True

        cell.font = font

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    ws.freeze_panes = "A2"

    ws.auto_filter.ref = ws.dimensions


# ============================================================
# APPEND RECORDS TO EXCEL
# ============================================================

def append_records_to_excel(records):

    if not records:
        return

    try:

        if os.path.exists(
            EXCEL_FILE
        ):

            wb = load_workbook(
                EXCEL_FILE
            )

            if "835 Tracking" in wb.sheetnames:

                ws = wb["835 Tracking"]

            else:

                ws = wb.create_sheet(
                    "835 Tracking"
                )

                for index, column_name in enumerate(
                    EXCEL_COLUMNS,
                    start=1
                ):

                    ws.cell(
                        row=1,
                        column=index,
                        value=column_name
                    )

        else:

            wb = create_new_workbook()

            ws = wb["835 Tracking"]

        for record in records:

            era_file = clean_text(
                record.get(
                    "ERA File Name",
                    ""
                )
            )

            check_number = clean_text(
                record.get(
                    "Check Number",
                    ""
                )
            )

            existing_row = find_existing_excel_record(
                ws,
                era_file,
                check_number
            )

            if existing_row:

                existing_status = clean_text(
                    ws.cell(
                        row=existing_row,
                        column=10
                    ).value
                )

                if existing_status == "Completed":

                    continue

                row_index = existing_row

            else:

                row_index = ws.max_row + 1

            for column_index, column_name in enumerate(
                EXCEL_COLUMNS,
                start=1
            ):

                ws.cell(
                    row=row_index,
                    column=column_index,
                    value=record.get(
                        column_name,
                        ""
                    )
                )

        format_excel_sheet(
            ws
        )

        wb.save(
            EXCEL_FILE
        )

        wb.close()

        log(
            f"Tracking information saved: {EXCEL_FILE}",
            "PASS"
        )

    except Exception as e:

        log(
            f"Excel save failed: {e}",
            "FAIL"
        )


# ============================================================
# UPDATE EXCEL STATUS
# ============================================================

def update_excel_status(
    era_file,
    check_number,
    status,
    downloaded_file="",
    downloaded_path="",
    error=""
):

    try:

        if not os.path.exists(
            EXCEL_FILE
        ):

            return

        wb = load_workbook(
            EXCEL_FILE
        )

        ws = wb["835 Tracking"]

        row_index = find_existing_excel_record(
            ws,
            era_file,
            check_number
        )

        if row_index is None:

            log(
                f"Excel record not found: "
                f"{era_file} / {check_number}",
                "WARN"
            )

            wb.close()

            return

        ws.cell(
            row=row_index,
            column=10,
            value=status
        )

        ws.cell(
            row=row_index,
            column=11,
            value=downloaded_file
        )

        ws.cell(
            row=row_index,
            column=12,
            value=downloaded_path
        )

        ws.cell(
            row=row_index,
            column=13,
            value=error
        )

        now = datetime.now()

        ws.cell(
            row=row_index,
            column=14,
            value=now.strftime(
                "%m/%d/%Y"
            )
        )

        ws.cell(
            row=row_index,
            column=15,
            value=now.strftime(
                "%H:%M:%S"
            )
        )

        format_excel_sheet(
            ws
        )

        wb.save(
            EXCEL_FILE
        )

        wb.close()

    except Exception as e:

        log(
            f"Unable to update Excel status: {e}",
            "WARN"
        )


# ============================================================
# EXPORT CSV
# ============================================================

def export_excel_to_csv():

    try:

        if not os.path.exists(
            EXCEL_FILE
        ):

            return

        wb = load_workbook(
            EXCEL_FILE,
            data_only=True
        )

        ws = wb["835 Tracking"]

        with open(
            CSV_FILE,
            "w",
            newline="",
            encoding="utf-8-sig"
        ) as f:

            writer = csv.writer(
                f
            )

            for row in ws.iter_rows(
                values_only=True
            ):

                writer.writerow(
                    row
                )

        wb.close()

        log(
            f"CSV report created: {CSV_FILE}",
            "PASS"
        )

    except Exception as e:

        log(
            f"CSV export failed: {e}",
            "WARN"
        )


# ============================================================
# FIND CURRENT ROW
# ============================================================

def find_current_row(
    driver,
    era_file,
    check_number
):

    rows = find_grid_rows(
        driver
    )

    for row in rows:

        try:

            era = extract_row_field(
                row,
                ".//div[@ng-bind='dataItem.ERAFileName']"
            )

            check = extract_row_field(
                row,
                ".//span[@ng-bind='dataItem.CheckNumber']"
            )

            if (
                era == era_file
                and
                check == check_number
            ):

                return row

        except Exception:

            continue

    return None


# ============================================================
# SCROLL TO ELEMENT
# ============================================================

def scroll_to_element(
    driver,
    element
):

    try:

        driver.execute_script(
            """
            arguments[0].scrollIntoView({
                behavior: 'instant',
                block: 'center',
                inline: 'center'
            });
            """,
            element
        )

        time.sleep(
            SMALL_DELAY
        )

        return True

    except Exception:

        return False


# ============================================================
# SAFE CLICK
# ============================================================

def safe_click(
    driver,
    element,
    element_name="Element"
):

    try:

        scroll_to_element(
            driver,
            element
        )

    except Exception:

        pass

    try:

        element.click()

        log(
            f"{element_name} clicked.",
            "PASS"
        )

        return True

    except (
        ElementClickInterceptedException,
        ElementNotInteractableException
    ):

        pass

    except StaleElementReferenceException:

        return False

    except Exception:

        pass

    try:

        driver.execute_script(
            "arguments[0].click();",
            element
        )

        log(
            f"{element_name} clicked using JavaScript.",
            "PASS"
        )

        return True

    except Exception as e:

        log(
            f"{element_name} click failed: {e}",
            "WARN"
        )

        return False


# ============================================================
# FIND PREVIEW ICON
# ============================================================

def find_preview_icon(row):

    xpath = (
        ".//span[contains(@class,'PreviewIcon') "
        "and @ng-click="
        "'billing835ERAChecksReportMainViewGridViewClick();']"
    )

    try:

        elements = row.find_elements(
            By.XPATH,
            xpath
        )

        for element in elements:

            try:

                if element.is_displayed():

                    return element

            except Exception:

                continue

    except Exception:

        pass

    return None


# ============================================================
# WAIT FOR PREVIEW
# ============================================================

def wait_for_preview(driver):

    xpaths = [

        (
            "//a[@ng-click="
            "'billing835FileContentViewerTabClick(1)']"
        ),

        (
            "//a[normalize-space()='835 Electronic Format']"
        ),

        (
            "//div[contains(@class,'emrWebCloseIcon') "
            "and @title='Close']"
        )
    ]

    end_time = (
        time.time()
        + PREVIEW_WAIT
    )

    while time.time() < end_time:

        for xpath in xpaths:

            try:

                elements = driver.find_elements(
                    By.XPATH,
                    xpath
                )

                for element in elements:

                    try:

                        if element.is_displayed():

                            return True

                    except Exception:

                        continue

            except Exception:

                continue

        time.sleep(
            0.3
        )

    return False


# ============================================================
# OPEN PREVIEW
# ============================================================

def open_preview(
    driver,
    era_file,
    check_number
):

    section(
        f"OPENING PREVIEW\n{era_file}"
    )

    for attempt in range(
        1,
        3
    ):

        log(
            f"Preview attempt {attempt}/2"
        )

        row = find_current_row(
            driver,
            era_file,
            check_number
        )

        if row is None:

            log(
                "Current ERA row not found.",
                "WARN"
            )

            time.sleep(
                RETRY_DELAY
            )

            continue

        preview = find_preview_icon(
            row
        )

        if preview is None:

            log(
                "PreviewIcon element not found.",
                "WARN"
            )

            time.sleep(
                RETRY_DELAY
            )

            continue

        if safe_click(
            driver,
            preview,
            "Preview"
        ):

            if wait_for_preview(
                driver
            ):

                log(
                    "Preview popup opened.",
                    "PASS"
                )

                return True

        time.sleep(
            RETRY_DELAY
        )

    return False


# ============================================================
# FIND 835 ELECTRONIC FORMAT
# ============================================================

def find_electronic_format_button(driver):

    xpaths = [

        (
            "//a[@ng-click="
            "'billing835FileContentViewerTabClick(1)']"
        ),

        (
            "//a[normalize-space()='835 Electronic Format']"
        )
    ]

    end_time = (
        time.time()
        + EFORMAT_WAIT
    )

    while time.time() < end_time:

        for xpath in xpaths:

            try:

                elements = driver.find_elements(
                    By.XPATH,
                    xpath
                )

                for element in elements:

                    try:

                        if element.is_displayed():

                            return element

                    except Exception:

                        continue

            except Exception:

                continue

        time.sleep(
            0.3
        )

    return None


# ============================================================
# DOWNLOAD ELEMENT
# ============================================================

DOWNLOAD_XPATH = (
    "//span[@ng-click="
    "'billing835FileContentViewerDownloadingInfo();']"
)


# ============================================================
# FIND DOWNLOAD ELEMENT
# ============================================================

def find_download_element(
    driver,
    silent=False
):

    try:

        elements = driver.find_elements(
            By.XPATH,
            DOWNLOAD_XPATH
        )

        for element in elements:

            try:

                if element.is_displayed():

                    if not silent:

                        log(
                            "Exact Download element found.",
                            "PASS"
                        )

                    return element

            except Exception:

                continue

    except Exception:

        pass

    # Fallback
    try:

        elements = driver.find_elements(
            By.XPATH,
            "//span[starts-with("
            "@id,"
            "'btnBilling835FileContentViewerDownloadIcon_')]"
        )

        for element in elements:

            try:

                if element.is_displayed():

                    if not silent:

                        log(
                            "Download found using ID.",
                            "PASS"
                        )

                    return element

            except Exception:

                continue

    except Exception:

        pass

    # Tooltip fallback
    try:

        elements = driver.find_elements(
            By.XPATH,
            "//span[@uib-tooltip='Download']"
        )

        for element in elements:

            try:

                if element.is_displayed():

                    if not silent:

                        log(
                            "Download found using tooltip.",
                            "PASS"
                        )

                    return element

            except Exception:

                continue

    except Exception:

        pass

    return None


# ============================================================
# CLICK ELECTRONIC FORMAT
# ============================================================

def click_electronic_format(driver):

    section(
        "CLICKING 835 ELECTRONIC FORMAT"
    )

    button = find_electronic_format_button(
        driver
    )

    if button is None:

        log(
            "835 Electronic Format button not found.",
            "FAIL"
        )

        return False

    if not safe_click(
        driver,
        button,
        "835 Electronic Format"
    ):

        return False

    end_time = (
        time.time()
        + EFORMAT_WAIT
    )

    while time.time() < end_time:

        download = find_download_element(
            driver,
            silent=True
        )

        if download:

            log(
                "835 Electronic Format loaded successfully.",
                "PASS"
            )

            time.sleep(
                FIRST_DOWNLOAD_EXTRA_WAIT
            )

            return True

        time.sleep(
            0.3
        )

    log(
        "Download icon did not appear.",
        "FAIL"
    )

    return False


# ============================================================
# DOWNLOAD FILE HELPERS
# ============================================================

def get_download_files():

    files = []

    try:

        for filename in os.listdir(
            DOWNLOAD_FOLDER
        ):

            path = os.path.abspath(
                os.path.join(
                    DOWNLOAD_FOLDER,
                    filename
                )
            )

            if os.path.isfile(
                path
            ):

                files.append(
                    path
                )

    except Exception as e:

        log(
            f"Unable to read download folder: {e}",
            "WARN"
        )

    return files


def get_download_snapshot():

    snapshot = {}

    try:

        for filename in os.listdir(
            DOWNLOAD_FOLDER
        ):

            path = os.path.abspath(
                os.path.join(
                    DOWNLOAD_FOLDER,
                    filename
                )
            )

            if not os.path.isfile(
                path
            ):

                continue

            try:

                snapshot[path] = {
                    "size": os.path.getsize(path),
                    "mtime": os.path.getmtime(path)
                }

            except Exception:

                continue

    except Exception:

        pass

    return snapshot


def get_crdownload_files():

    files = []

    try:

        for filename in os.listdir(
            DOWNLOAD_FOLDER
        ):

            if filename.lower().endswith(
                ".crdownload"
            ):

                path = os.path.abspath(
                    os.path.join(
                        DOWNLOAD_FOLDER,
                        filename
                    )
                )

                if os.path.isfile(
                    path
                ):

                    files.append(
                        path
                    )

    except Exception:

        pass

    return files


# ============================================================
# IS VALID DOWNLOAD FILE
# ============================================================

def is_valid_download_file(path):

    if not path:
        return False

    if not os.path.isfile(path):
        return False

    filename = os.path.basename(
        path
    ).lower()

    if filename.endswith(
        ".crdownload"
    ):

        return False

    if filename.endswith(
        ".tmp"
    ):

        return False

    try:

        return os.path.getsize(
            path
        ) > 0

    except Exception:

        return False


# ============================================================
# WAIT FOR DOWNLOAD
#
# IMPORTANT FIX:
#
# Never accept an old file.
# Only accept:
#
# 1. A NEW file
# 2. An existing file whose size/mtime changed
# 3. File stable after download
# 4. No .crdownload remaining
# ============================================================

def wait_for_download(
    before_snapshot,
    expected_file_name=""
):

    section(
        "WAITING FOR DOWNLOAD"
    )

    if before_snapshot is None:

        before_snapshot = {}

    start_time = time.time()

    end_time = (
        start_time
        + DOWNLOAD_WAIT
    )

    stable_file = None

    stable_size = None

    stable_count = 0

    expected_base = ""

    if expected_file_name:

        expected_base = os.path.splitext(
            os.path.basename(
                expected_file_name
            )
        )[0].lower()

    while time.time() < end_time:

        current_snapshot = get_download_snapshot()

        crdownloads = get_crdownload_files()

        if crdownloads:

            for path in crdownloads:

                try:

                    size = os.path.getsize(
                        path
                    )

                    log(
                        f"Download in progress: "
                        f"{os.path.basename(path)} "
                        f"({size:,} bytes)"
                    )

                except Exception:

                    pass

        candidates = []

        for path, info in current_snapshot.items():

            filename = os.path.basename(
                path
            )

            lower_name = filename.lower()

            if lower_name.endswith(
                ".crdownload"
            ):

                continue

            if lower_name.endswith(
                ".tmp"
            ):

                continue

            if not is_valid_download_file(
                path
            ):

                continue

            before_info = before_snapshot.get(
                path
            )

            is_new = (
                before_info is None
            )

            changed = False

            if before_info:

                if (
                    info["size"]
                    !=
                    before_info["size"]
                ):

                    changed = True

                elif (
                    info["mtime"]
                    >
                    before_info["mtime"]
                    + 0.1
                ):

                    changed = True

            if is_new or changed:

                candidates.append(
                    path
                )

        # ----------------------------------------------------
        # Prefer RMT files
        # ----------------------------------------------------

        if candidates:

            rmt_candidates = [

                path
                for path in candidates

                if path.lower().endswith(
                    ".rmt"
                )
            ]

            if rmt_candidates:

                candidates = rmt_candidates

            # Prefer expected basename
            if expected_base:

                matching = []

                for path in candidates:

                    filename_base = os.path.splitext(
                        os.path.basename(path)
                    )[0].lower()

                    if (
                        expected_base in filename_base
                        or
                        filename_base in expected_base
                    ):

                        matching.append(
                            path
                        )

                if matching:

                    candidates = matching

            newest = max(
                candidates,
                key=lambda p:
                os.path.getmtime(p)
            )

            try:

                current_size = os.path.getsize(
                    newest
                )

                if (
                    stable_file == newest
                    and
                    stable_size == current_size
                ):

                    stable_count += 1

                else:

                    stable_file = newest

                    stable_size = current_size

                    stable_count = 1

                log(
                    f"New download candidate: "
                    f"{os.path.basename(newest)} "
                    f"({current_size:,} bytes)",
                    "PASS"
                )

                if (
                    stable_count
                    >=
                    DOWNLOAD_STABLE_CHECKS
                    and
                    not get_crdownload_files()
                ):

                    log(
                        f"Download completed: "
                        f"{os.path.basename(newest)}",
                        "PASS"
                    )

                    return newest

            except Exception as e:

                log(
                    f"Unable to inspect download: {e}",
                    "WARN"
                )

        elapsed = int(
            time.time()
            - start_time
        )

        if (
            elapsed > 0
            and
            elapsed % 5 == 0
        ):

            log(
                f"Download waiting... "
                f"{elapsed}/{DOWNLOAD_WAIT} seconds"
            )

        time.sleep(
            0.5
        )

    # ========================================================
    # TIMEOUT DEBUG
    # ========================================================

    log(
        "DOWNLOAD TIMEOUT",
        "FAIL"
    )

    log(
        f"Expected ERA file: {expected_file_name}",
        "FAIL"
    )

    log(
        f"Download folder: {DOWNLOAD_FOLDER}",
        "FAIL"
    )

    try:

        for filename in os.listdir(
            DOWNLOAD_FOLDER
        ):

            path = os.path.join(
                DOWNLOAD_FOLDER,
                filename
            )

            try:

                size = os.path.getsize(
                    path
                )

                log(
                    f"    {filename} "
                    f"({size:,} bytes)"
                )

            except Exception:

                log(
                    f"    {filename}"
                )

    except Exception as e:

        log(
            f"Unable to inspect download folder: {e}",
            "WARN"
        )

    return None


# ============================================================
# MOVE FILE TO 835 FOLDER
# ============================================================

def move_to_835_folder(
    downloaded_path
):

    if not downloaded_path:

        return None

    try:

        downloaded_path = os.path.abspath(
            downloaded_path
        )

        if not os.path.exists(
            downloaded_path
        ):

            log(
                f"Downloaded file does not exist: "
                f"{downloaded_path}",
                "FAIL"
            )

            return None

        os.makedirs(
            E835_FOLDER,
            exist_ok=True
        )

        filename = os.path.basename(
            downloaded_path
        )

        destination = os.path.abspath(
            os.path.join(
                E835_FOLDER,
                filename
            )
        )

        # Same physical file
        if (
            downloaded_path
            ==
            destination
        ):

            return destination

        # ----------------------------------------------------
        # If destination exists, never assume same file
        # simply because size is equal.
        # ----------------------------------------------------

        if os.path.exists(
            destination
        ):

            base, extension = os.path.splitext(
                filename
            )

            counter = 1

            while os.path.exists(
                destination
            ):

                new_filename = (
                    f"{base}_{counter}{extension}"
                )

                destination = os.path.abspath(
                    os.path.join(
                        E835_FOLDER,
                        new_filename
                    )
                )

                counter += 1

        shutil.move(
            downloaded_path,
            destination
        )

        log(
            "835 file moved successfully.",
            "PASS"
        )

        log(
            f"    From: {downloaded_path}"
        )

        log(
            f"    To  : {destination}",
            "PASS"
        )

        return destination

    except Exception as e:

        log(
            f"Unable to move file: {e}",
            "FAIL"
        )

        return None


# ============================================================
# CHECK NEW DOWNLOAD
# ============================================================

def has_new_download(
    before_snapshot
):

    if before_snapshot is None:

        before_snapshot = {}

    current_snapshot = get_download_snapshot()

    for path, info in current_snapshot.items():

        before_info = before_snapshot.get(
            path
        )

        if before_info is None:

            return True

        if (
            info["size"]
            !=
            before_info["size"]
        ):

            return True

        if (
            info["mtime"]
            >
            before_info["mtime"]
            + 0.1
        ):

            return True

    return False


# ============================================================
# CLICK DOWNLOAD
# ============================================================

def click_download(
    driver,
    before_snapshot=None
):

    section(
        "CLICKING DOWNLOAD"
    )

    if before_snapshot is None:

        before_snapshot = get_download_snapshot()

    for attempt in range(
        1,
        DOWNLOAD_CLICK_RETRIES + 1
    ):

        log(
            f"Download click attempt "
            f"{attempt}/{DOWNLOAD_CLICK_RETRIES}"
        )

        download = None

        try:

            download = WebDriverWait(
                driver,
                EFORMAT_WAIT
            ).until(
                lambda d:
                find_download_element(
                    d,
                    silent=True
                )
            )

        except TimeoutException:

            pass

        if download is None:

            log(
                "Download element not available.",
                "WARN"
            )

            time.sleep(
                RETRY_DELAY
            )

            continue

        try:

            driver.execute_script(
                """
                arguments[0].scrollIntoView({
                    behavior: 'instant',
                    block: 'center',
                    inline: 'center'
                });
                """,
                download
            )

        except Exception:

            pass

        time.sleep(
            0.7
        )

        # ----------------------------------------------------
        # Normal click
        # ----------------------------------------------------

        try:

            download.click()

            log(
                "Download clicked using Selenium.",
                "PASS"
            )

            time.sleep(
                1
            )

            if has_new_download(
                before_snapshot
            ):

                log(
                    "Download activity detected.",
                    "PASS"
                )

                return True

        except Exception as e:

            log(
                f"Normal click failed: {e}",
                "WARN"
            )

        # ----------------------------------------------------
        # JavaScript click
        # ----------------------------------------------------

        try:

            driver.execute_script(
                "arguments[0].click();",
                download
            )

            log(
                "Download clicked using JavaScript.",
                "PASS"
            )

            time.sleep(
                1
            )

            if has_new_download(
                before_snapshot
            ):

                log(
                    "Download activity detected.",
                    "PASS"
                )

                return True

        except Exception as e:

            log(
                f"JavaScript click failed: {e}",
                "WARN"
            )

        # ----------------------------------------------------
        # MouseEvent
        # ----------------------------------------------------

        try:

            driver.execute_script(
                """
                var element = arguments[0];

                element.dispatchEvent(
                    new MouseEvent(
                        'click',
                        {
                            bubbles: true,
                            cancelable: true,
                            view: window
                        }
                    )
                );
                """,
                download
            )

            log(
                "MouseEvent dispatched.",
                "PASS"
            )

            time.sleep(
                1
            )

            if has_new_download(
                before_snapshot
            ):

                log(
                    "Download activity detected.",
                    "PASS"
                )

                return True

        except Exception as e:

            log(
                f"MouseEvent failed: {e}",
                "WARN"
            )

        if attempt < DOWNLOAD_CLICK_RETRIES:

            log(
                "Download did not start. Retrying...",
                "WARN"
            )

            time.sleep(
                RETRY_DELAY
            )

    log(
        "All download click attempts failed.",
        "FAIL"
    )

    return False


# ============================================================
# CLOSE POPUP
# ============================================================

def close_835_popup(driver):

    section(
        "CLOSING 835 POPUP"
    )

    xpaths = [

        (
            "//div[contains(@class,'emrWebCloseIcon') "
            "and @title='Close' "
            "and @ng-click="
            "'billing835FileContentViewerCancel();']"
        ),

        (
            "//div[contains(@class,'emrWebCloseIcon') "
            "and @title='Close']"
        )
    ]

    end_time = (
        time.time()
        + CLOSE_WAIT
    )

    while time.time() < end_time:

        for xpath in xpaths:

            try:

                elements = driver.find_elements(
                    By.XPATH,
                    xpath
                )

                for element in elements:

                    try:

                        if element.is_displayed():

                            if safe_click(
                                driver,
                                element,
                                "835 Popup Close"
                            ):

                                time.sleep(
                                    0.7
                                )

                                return True

                    except StaleElementReferenceException:

                        return True

                    except Exception:

                        continue

            except Exception:

                continue

        time.sleep(
            0.3
        )

    log(
        "Unable to confirm popup closure.",
        "WARN"
    )

    return False


# ============================================================
# POPUP STATUS
# ============================================================

def popup_is_open(driver):

    xpath = (
        "//div[contains(@class,'emrWebCloseIcon') "
        "and @title='Close']"
    )

    try:

        elements = driver.find_elements(
            By.XPATH,
            xpath
        )

        for element in elements:

            try:

                if element.is_displayed():

                    return True

            except Exception:

                continue

    except Exception:

        pass

    return False


# ============================================================
# PROCESS SINGLE DOWNLOAD
# ============================================================

def process_single_download(
    driver,
    record
):

    era_file = clean_text(
        record.get(
            "ERA File Name",
            ""
        )
    )

    check_number = clean_text(
        record.get(
            "Check Number",
            ""
        )
    )

    if not era_file:

        return False

    section(
        f"PROCESSING FILE\n{era_file}"
    )

    log(
        f"Check Number: {check_number}"
    )

    # ========================================================
    # STEP 1
    # ========================================================

    if not open_preview(
        driver,
        era_file,
        check_number
    ):

        update_excel_status(
            era_file,
            check_number,
            "Not Completed",
            error="Unable to open Preview"
        )

        return False

    # ========================================================
    # STEP 2
    # ========================================================

    if not click_electronic_format(
        driver
    ):

        update_excel_status(
            era_file,
            check_number,
            "Not Completed",
            error="Unable to open 835 Electronic Format"
        )

        close_835_popup(
            driver
        )

        return False

    # ========================================================
    # STEP 3
    # IMPORTANT:
    # Take snapshot immediately before download.
    # ========================================================

    before_snapshot = get_download_snapshot()

    log(
        f"Files in temporary download folder: "
        f"{len(before_snapshot)}"
    )

    # ========================================================
    # STEP 4
    # ========================================================

    if not click_download(
        driver,
        before_snapshot
    ):

        update_excel_status(
            era_file,
            check_number,
            "Not Completed",
            error="Unable to click Download / download did not start"
        )

        close_835_popup(
            driver
        )

        return False

    # ========================================================
    # STEP 5
    # ========================================================

    downloaded_file = wait_for_download(
        before_snapshot,
        expected_file_name=era_file
    )

    if not downloaded_file:

        update_excel_status(
            era_file,
            check_number,
            "Not Completed",
            error="Download timeout - file not detected"
        )

        close_835_popup(
            driver
        )

        return False

    downloaded_filename = os.path.basename(
        downloaded_file
    )

    log(
        f"Downloaded temporary file: "
        f"{downloaded_filename}",
        "PASS"
    )

    # ========================================================
    # STEP 6
    # MOVE
    # ========================================================

    final_path = move_to_835_folder(
        downloaded_file
    )

    if not final_path:

        update_excel_status(
            era_file,
            check_number,
            "Not Completed",
            downloaded_file=downloaded_filename,
            downloaded_path=downloaded_file,
            error="Download completed but unable to move file into 835 folder"
        )

        close_835_popup(
            driver
        )

        return False

    final_filename = os.path.basename(
        final_path
    )

    final_absolute_path = os.path.abspath(
        final_path
    )

    log(
        f"FINAL 835 FILE: {final_filename}",
        "PASS"
    )

    log(
        f"FINAL 835 PATH: {final_absolute_path}",
        "PASS"
    )

    # ========================================================
    # STEP 7
    # CLOSE POPUP
    # ========================================================

    close_835_popup(
        driver
    )

    # ========================================================
    # STEP 8
    # UPDATE EXCEL
    # ========================================================

    update_excel_status(
        era_file,
        check_number,
        "Completed",
        downloaded_file=final_filename,
        downloaded_path=final_absolute_path,
        error=""
    )

    log(
        f"COMPLETED: {era_file}",
        "PASS"
    )

    return True


# ============================================================
# NEXT BUTTON
# ============================================================

def is_next_button_disabled(
    driver,
    button
):

    try:

        disabled = safe_attr(
            button,
            "disabled"
        )

        classes = safe_attr(
            button,
            "class"
        ).lower()

        if disabled:
            return True

        if "fc-state-disabled" in classes:
            return True

        aria_disabled = safe_attr(
            button,
            "aria-disabled"
        )

        if aria_disabled.lower() == "true":
            return True

        actual_disabled = driver.execute_script(
            "return arguments[0].disabled === true;",
            button
        )

        if actual_disabled:
            return True

    except Exception:

        pass

    return False


def find_next_button(driver):

    xpaths = [

        (
            "//span[@uib-tooltip='Next' "
            "and contains(@class,'fc-button-next') "
            "and contains(@ng-click,"
            "'billing835ERAChecksReportMainViewNextClick')]"
        ),

        (
            "//span[contains(@id,"
            "'btnBilling835ERAChecksReportMainViewNext_')]"
        ),

        (
            "//span[@uib-tooltip='Next' "
            "and contains(@class,'fc-button-next')]"
        )
    ]

    for xpath in xpaths:

        try:

            elements = driver.find_elements(
                By.XPATH,
                xpath
            )

            for element in elements:

                try:

                    if element.is_displayed():

                        return element

                except Exception:

                    continue

        except Exception:

            continue

    return None


# ============================================================
# PAGE SIGNATURE
# ============================================================

def get_page_signature(driver):

    rows = find_grid_rows(
        driver
    )

    values = []

    for row in rows[:3]:

        try:

            era = extract_row_field(
                row,
                ".//div[@ng-bind='dataItem.ERAFileName']"
            )

            check = extract_row_field(
                row,
                ".//span[@ng-bind='dataItem.CheckNumber']"
            )

            values.append(
                era + "|" + check
            )

        except Exception:

            pass

    return "|".join(
        values
    )


# ============================================================
# CLICK NEXT PAGE
# ============================================================

def click_next_page(driver):

    section(
        "MOVING TO NEXT PAGE"
    )

    next_button = find_next_button(
        driver
    )

    if next_button is None:

        log(
            "Next button not found. Assuming last page.",
            "PASS"
        )

        return False

    if is_next_button_disabled(
        driver,
        next_button
    ):

        log(
            "Next button disabled. Last page reached.",
            "PASS"
        )

        return False

    old_signature = get_page_signature(
        driver
    )

    log(
        f"Current page signature: {old_signature}"
    )

    if not safe_click(
        driver,
        next_button,
        "Next Page"
    ):

        return False

    end_time = (
        time.time()
        + NEXT_PAGE_WAIT
    )

    while time.time() < end_time:

        time.sleep(
            0.5
        )

        new_signature = get_page_signature(
            driver
        )

        if (
            new_signature
            and
            new_signature != old_signature
        ):

            log(
                "Next page loaded.",
                "PASS"
            )

            return True

    log(
        "Unable to confirm next page.",
        "WARN"
    )

    return False


# ============================================================
# EXCEL SUMMARY
# ============================================================

def get_excel_summary():

    summary = {
        "total": 0,
        "completed": 0,
        "not_completed": 0
    }

    try:

        if not os.path.exists(
            EXCEL_FILE
        ):

            return summary

        wb = load_workbook(
            EXCEL_FILE,
            data_only=True
        )

        ws = wb["835 Tracking"]

        for row in range(
            2,
            ws.max_row + 1
        ):

            era = clean_text(
                ws.cell(
                    row=row,
                    column=3
                ).value
            )

            if not era:
                continue

            summary["total"] += 1

            status = clean_text(
                ws.cell(
                    row=row,
                    column=10
                ).value
            )

            if status == "Completed":

                summary["completed"] += 1

            else:

                summary["not_completed"] += 1

        wb.close()

    except Exception as e:

        log(
            f"Unable to generate summary: {e}",
            "WARN"
        )

    return summary


# ============================================================
# DEBUG
# ============================================================

def save_debug(
    driver,
    prefix
):

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    try:

        source_path = os.path.join(
            DEBUG_FOLDER,
            f"{prefix}_{timestamp}.html"
        )

        with open(
            source_path,
            "w",
            encoding="utf-8"
        ) as f:

            f.write(
                driver.page_source
            )

        log(
            f"Debug HTML saved: {source_path}",
            "PASS"
        )

    except Exception:

        pass

    try:

        screenshot_path = os.path.join(
            DEBUG_FOLDER,
            f"{prefix}_{timestamp}.png"
        )

        driver.save_screenshot(
            screenshot_path
        )

        log(
            f"Debug screenshot saved: {screenshot_path}",
            "PASS"
        )

    except Exception:

        pass


# ============================================================
# PROCESS CURRENT PAGE
# ============================================================

def process_current_page(
    driver,
    page_number
):

    section(
        f"PROCESSING PAGE {page_number}"
    )

    records = extract_all_page_rows(
        driver,
        page_number
    )

    if not records:

        log(
            f"No records found on page {page_number}.",
            "WARN"
        )

        return 0, 0

    append_records_to_excel(
        records
    )

    completed_count = 0

    failed_count = 0

    for index, record in enumerate(
        records,
        start=1
    ):

        era_file = clean_text(
            record.get(
                "ERA File Name",
                ""
            )
        )

        check_number = clean_text(
            record.get(
                "Check Number",
                ""
            )
        )

        print()
        print("-" * 100)

        log(
            f"DOWNLOAD QUEUE "
            f"{index}/{len(records)}"
        )

        log(
            f"ERA File: {era_file}"
        )

        log(
            f"Check Number: {check_number}"
        )

        # ----------------------------------------------------
        # RESUME CHECK
        # ----------------------------------------------------

        should_skip = False

        try:

            wb = load_workbook(
                EXCEL_FILE,
                data_only=True
            )

            ws = wb["835 Tracking"]

            row_index = find_existing_excel_record(
                ws,
                era_file,
                check_number
            )

            if row_index:

                status = clean_text(
                    ws.cell(
                        row=row_index,
                        column=10
                    ).value
                )

                if status == "Completed":

                    should_skip = True

            wb.close()

        except Exception as e:

            log(
                f"Resume check failed: {e}",
                "WARN"
            )

        if should_skip:

            log(
                f"Already completed. Skipping: {era_file}",
                "PASS"
            )

            completed_count += 1

            continue

        # ----------------------------------------------------
        # DOWNLOAD
        # ----------------------------------------------------

        try:

            success = process_single_download(
                driver,
                record
            )

            if success:

                completed_count += 1

            else:

                failed_count += 1

        except Exception as e:

            failed_count += 1

            error_message = (
                f"{type(e).__name__}: {e}"
            )

            log(
                error_message,
                "FAIL"
            )

            update_excel_status(
                era_file,
                check_number,
                "Not Completed",
                error=error_message
            )

            try:

                if popup_is_open(
                    driver
                ):

                    close_835_popup(
                        driver
                    )

            except Exception:

                pass

        time.sleep(
            SMALL_DELAY
        )

    return completed_count, failed_count


# ============================================================
# FINAL MESSAGE
# ============================================================

def show_final_message(
    status,
    total,
    completed,
    not_completed,
    total_pages
):

    export_excel_to_csv()

    root = tk.Tk()

    root.withdraw()

    if (
        status == "COMPLETED"
        and
        total > 0
        and
        not_completed == 0
    ):

        messagebox.showinfo(
            "835 ERA Download Bot - Completed",
            (
                "AUTOMATION COMPLETED SUCCESSFULLY\n\n"
                f"Total Pages   : {total_pages}\n"
                f"Total Files   : {total}\n"
                f"Completed     : {completed}\n"
                f"Not Completed : {not_completed}\n\n"
                "STATUS: COMPLETED\n\n"
                f"835 Files Folder:\n{E835_FOLDER}\n\n"
                f"Excel Report:\n{EXCEL_FILE}\n\n"
                f"CSV Report:\n{CSV_FILE}"
            )
        )

    else:

        messagebox.showwarning(
            "835 ERA Download Bot - Not Completed",
            (
                "AUTOMATION FINISHED WITH EXCEPTIONS\n\n"
                f"Total Pages   : {total_pages}\n"
                f"Total Files   : {total}\n"
                f"Completed     : {completed}\n"
                f"Not Completed : {not_completed}\n\n"
                "STATUS: NOT COMPLETED\n\n"
                f"835 Files Folder:\n{E835_FOLDER}\n\n"
                f"Excel Report:\n{EXCEL_FILE}\n\n"
                f"CSV Report:\n{CSV_FILE}"
            )
        )

    root.destroy()


# ============================================================
# MAIN
# ============================================================

def main():

    section(
        "EHRYOURWAY 835 ERA DOWNLOAD BOT"
    )

    driver = None

    total_pages = 0

    try:

        # ====================================================
        # SELECT FOLDER
        # ====================================================

        selected_path = select_folder_gui()

        if not selected_path:

            print(
                "No folder selected. Automation cancelled."
            )

            return

        initialize_paths(
            selected_path
        )

        # ====================================================
        # START CHROME
        # ====================================================

        section(
            "STARTING CHROME"
        )

        driver = create_driver()

        log(
            "Chrome started.",
            "PASS"
        )

        # ====================================================
        # LOGIN
        # ====================================================

        driver.get(
            LOGIN_URL
        )

        wait_for_page(
            driver
        )

        show_login_message()

        log(
            "Login completed by user.",
            "PASS"
        )

        # ====================================================
        # MANUAL NAVIGATION
        # ====================================================

        show_navigation_message()

        wait_for_page(
            driver
        )

        log(
            "835 page confirmed.",
            "PASS"
        )

        # ====================================================
        # CHECK FORM
        # ====================================================

        form = find_835_form(
            driver
        )

        if form is None:

            raise Exception(
                "835 form not found. "
                "Please make sure the 835 ERA page is open."
            )

        log(
            "835 form detected.",
            "PASS"
        )

        # ====================================================
        # PAGE LOOP
        # ====================================================

        page_number = 1

        while True:

            total_pages += 1

            section(
                f"PAGE {page_number}"
            )

            # ------------------------------------------------
            # WAIT FOR GRID
            # ------------------------------------------------

            try:

                WebDriverWait(
                    driver,
                    ELEMENT_WAIT
                ).until(
                    lambda d:
                    len(
                        find_grid_rows(d)
                    ) > 0
                )

            except TimeoutException:

                log(
                    "835 grid rows were not found.",
                    "FAIL"
                )

                save_debug(
                    driver,
                    f"835_PAGE_{page_number}_GRID_ERROR"
                )

                break

            # ------------------------------------------------
            # PROCESS PAGE
            # ------------------------------------------------

            completed, failed = process_current_page(
                driver,
                page_number
            )

            log(
                f"Page {page_number} result: "
                f"Completed={completed}, "
                f"Failed={failed}"
            )

            # ------------------------------------------------
            # NEXT PAGE
            # ------------------------------------------------

            if not click_next_page(
                driver
            ):

                break

            page_number += 1

        # ====================================================
        # FINAL SUMMARY
        # ====================================================

        section(
            "ALL PAGES PROCESSED"
        )

        summary = get_excel_summary()

        total = summary["total"]

        completed = summary["completed"]

        not_completed = summary["not_completed"]

        export_excel_to_csv()

        print()
        print(
            f"TOTAL PAGES PROCESSED : {total_pages}"
        )

        print(
            f"TOTAL FILES           : {total}"
        )

        print(
            f"COMPLETED             : {completed}"
        )

        print(
            f"NOT COMPLETED         : {not_completed}"
        )

        print()
        print(
            f"835 FILES FOLDER:\n{E835_FOLDER}"
        )

        print()
        print(
            f"EXCEL REPORT:\n{EXCEL_FILE}"
        )

        print()
        print(
            f"CSV REPORT:\n{CSV_FILE}"
        )

        # ====================================================
        # STATUS
        # ====================================================

        if (
            total > 0
            and
            not_completed == 0
        ):

            status = "COMPLETED"

            section(
                "STATUS: COMPLETED"
            )

        else:

            status = "NOT COMPLETED"

            section(
                "STATUS: NOT COMPLETED"
            )

        # ====================================================
        # FINAL MESSAGE
        # ====================================================

        show_final_message(
            status,
            total,
            completed,
            not_completed,
            total_pages
        )

        # ====================================================
        # CLOSE CHROME
        # ====================================================

        root = tk.Tk()

        root.withdraw()

        close_chrome = messagebox.askyesno(
            "Automation Completed",
            (
                "835 ERA automation has finished.\n\n"
                "Do you want to close Chrome?"
            )
        )

        root.destroy()

        if close_chrome:

            try:

                driver.quit()

                driver = None

                log(
                    "Chrome closed.",
                    "PASS"
                )

            except Exception:

                pass

        else:

            log(
                "Chrome left open by user.",
                "INFO"
            )

            input(
                "\nPress ENTER when you want to close Chrome..."
            )

    except KeyboardInterrupt:

        section(
            "STOPPED BY USER"
        )

        log(
            "Bot stopped manually.",
            "WARN"
        )

        try:

            export_excel_to_csv()

        except Exception:

            pass

    except Exception as e:

        section(
            "UNEXPECTED ERROR"
        )

        log(
            f"{type(e).__name__}: {e}",
            "FAIL"
        )

        traceback.print_exc()

        if driver:

            save_debug(
                driver,
                "835_FATAL_ERROR"
            )

        try:

            export_excel_to_csv()

        except Exception:

            pass

        try:

            root = tk.Tk()

            root.withdraw()

            messagebox.showerror(
                "835 ERA Download Bot - Error",
                (
                    "The bot stopped because of an unexpected error.\n\n"
                    f"Error:\n{type(e).__name__}: {e}\n\n"
                    "Please check the Debug folder and Excel report."
                )
            )

            root.destroy()

        except Exception:

            pass

    finally:

        pass


# ============================================================
# RUN
# ============================================================

if __name__ == "__main__":

    main()
