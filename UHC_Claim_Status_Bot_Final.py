# ==============================================================================
# UHC CLAIM STATUS BOT - UPDATED
#
# WHAT'S NEW
#   1. AUTO-REFRESH (F5): a stuck page / Chrome error page / UHC error banner
#      is refreshed automatically (see STUCK_REFRESH_SECONDS, MAX_PAGE_REFRESHES).
#      If the results disappear after F5 the claim search is entered again.
#   2. NO MORE MID-CLAIM HANGS: page-load timeout 90s -> 45s, a watchdog
#      (NO_PROGRESS_LIMIT) and an automatic retry of failed claims
#      (ROW_RETRY_LIMIT).
#   3. FASTER: "eager" page loading, claim detail read in ONE browser call
#      instead of hundreds, and result #2/#3 use browser Back instead of
#      searching again.
#   4. "AR Notes" = LAST column of the output (PORTAL_NAME sets the wording).
#      "CPT Code" is now filled as well.
#
#   5. CLAIMS LINK BEFORE F5: on the Claims search / results pages the bot
#      first looks for <a href="/" data-discover="true">Claims</a> and clicks
#      it. F5 is pressed only when that link cannot be found.
#      (On the claim detail page F5 stays F5.)
#   6. RESULT #2, #3 ...: the bot clicks the "Claims search results" link
#      (<a href="/results/..." data-discover="true">) to get back to the
#      same results list instead of searching for the claims again.
#      Falls back to browser Back, then to a new search.
#   7. MEMBER-NUMBER BUTTON: if the search shows a member-number button
#      (digits only, e.g. <button class="... hyperlink abyss-link-root">
#      13246164001</button>) it is clicked first to open the claim screen,
#      then the claim link (claim-number-link-0 ...) is clicked as usual.
#      No such button -> skipped and the normal flow continues.
#
# TUNING (top of the file): CLAIMS_LINK_CHECK_SECONDS, RESULTS_LINK_CHECK_SECONDS, STUCK_REFRESH_SECONDS, MAX_PAGE_REFRESHES,
#                           NO_PROGRESS_LIMIT, ROW_RETRY_LIMIT, PORTAL_NAME
# ==============================================================================

import os
import re
import base64
import json
from urllib.parse import unquote
import time
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from selenium.common.exceptions import (
    TimeoutException,
    StaleElementReferenceException,
    ElementClickInterceptedException,
    NoSuchElementException,
    WebDriverException
)


# ============================================================
# UHC CONFIGURATION
# ============================================================

UHC_URL = "https://www.uhcprovider.com/"

NORMAL_WAIT = 45
PRACTICE_WAIT = 30
PROVIDER_WAIT = 15
RESULT_WAIT = 45
SAVE_WAIT = 20
CLAIM_DETAIL_WAIT = 45

# After the first claim link appears, keep watching the results list until
# the number of links stops changing for this many seconds. This makes sure
# ALL results (e.g. Denial + Denial + Payment) have rendered before capture.
RESULT_STABLE_SECONDS = 2
RESULT_POLL_SECONDS = 0.5

SHORT_WAIT = 0.5
MEDIUM_WAIT = 1
LONG_WAIT = 2


# ============================================================
# STUCK-PAGE RECOVERY (AUTO "F5") + WATCHDOG
# ============================================================
#
# The bot no longer just waits for a link/page. Every wait step now:
#   * detects a Chrome error page (site can't be reached, ERR_*, 5xx ...)
#   * detects a portal error banner ("something went wrong" ...)
#   * detects a page that shows nothing new for STUCK_REFRESH_SECONDS
# and then presses F5 (driver.refresh()). If the search form / results
# are gone after F5 it re-enters the search automatically.
# ============================================================

STUCK_REFRESH_SECONDS = 20          # nothing new for this long -> press F5
MAX_PAGE_REFRESHES = 3              # F5 attempts per step before giving up
RESUBMIT_AFTER_REFRESH_SECONDS = 6  # results not restored after F5 -> re-search
LINK_WAIT = 15                      # wait for the "Claims" menu link
BACK_TO_RESULTS_WAIT = 10           # wait for the results list for result #2, #3 ...
CLAIMS_LINK_CHECK_SECONDS = 3       # before F5: how long to look for the "Claims" link
RESULTS_LINK_CHECK_SECONDS = 5      # how long to look for the "Claims search results" link
MEMBER_BUTTON_MIN_DIGITS = 8        # member-number button = digits only, at least this long
MEMBER_BUTTON_RETRY_SECONDS = 4     # wait before clicking the member button again
MEMBER_BUTTON_MAX_CLICKS = 3        # per wait, so the bot never loops on it

NO_PROGRESS_LIMIT = 300             # watchdog: no progress at all for 5 min -> fail row
ROW_RETRY_LIMIT = 1                 # a failed input row is retried this many times

PAGE_LOAD_TIMEOUT = 45              # was 90 - a hung page load now fails faster
SCRIPT_TIMEOUT = 30


# ============================================================
# AR NOTES SETTINGS
# ============================================================

PORTAL_NAME = "UHC"                 # used in: "Checked UHC portal and ..."
MAX_DEBUG_DUMPS = 5                 # page dumps saved when AR fields are missing


# ============================================================
# GLOBAL STATE
# ============================================================

current_practice = ""
current_provider = ""

# Selected input workbook and its original columns. These are used to
# update ONLY the input tracking/status workbook without adding claim
# extraction columns to it.
source_input_excel_file = ""
source_input_columns = []

# Recovery state
claims_search_url = ""      # last URL where the Claims search form was seen
last_good_url = ""          # last URL that was NOT a Chrome error page
last_progress_time = 0.0    # watchdog timestamp
debug_folder = ""           # where page dumps are written
debug_dump_count = 0

# Result #2, #3 ... of an input claim are written to the main output as
# their OWN ROWS directly under the input row.
#
#   { input_row_index : [ {column: value, ...}, ... ] }
#
extra_result_rows = {}


# ============================================================
# REQUIRED EXCEL COLUMNS
# ============================================================

REQUIRED_COLUMNS = [
    "Patient First Name",
    "Patient Last Name",
    "Claim Number",
    "MEMBER ID",
    "Provider Name",
    "Practice Name",
    "DOB",
    "FROM DOS",
    "TO DOS"
]

PROCESSING_STATUS_COLUMN = "Processing Status"
PROCESSING_NOT_PROCESSED = "Not Processed"
PROCESSING_PROCESSED = "Processed"
PROCESSING_FAILED = "Failed"


# ============================================================
# OUTPUT COLUMNS
# ============================================================

OUTPUT_COLUMNS = [
    "Result Sequence",
    "Result Type",
    "UHC Claim Number",
    "Claim Status",
    "StatusDefinitions",
    "Processed Date",
    "Check Date",
    "Patient Name",
    "From DOS",
    "To DOS",
    "CPT Code",
    "Billed Amount",
    "Paid Amount",
    "UHC Member ID",
    "Patient Account Number",
    "Remark Code",
    "CARC",
    "Total Paid",
    "UHC Check Number",
    "Check Amount",
    "Bot Status",
    "Bot Error",
    "AR Notes"
]





# ============================================================
# EXCEL SELECT
# ============================================================

def select_excel():

    root = tk.Tk()
    root.withdraw()

    file_path = filedialog.askopenfilename(
        title="Select UHC Claim Excel",
        filetypes=[
            ("Excel Files", "*.xlsx"),
            ("Excel Files", "*.xls")
        ]
    )

    root.destroy()

    return file_path


# ============================================================
# POPUP
# ============================================================

def show_popup(title, message):

    try:

        root = tk.Tk()
        root.withdraw()

        messagebox.showinfo(
            title,
            message
        )

        root.destroy()

    except Exception:
        pass


# ============================================================
# SAFE EXCEL VALUE
# ============================================================

def excel_value(value):

    if value is None:
        return ""

    try:

        if pd.isna(value):
            return ""

    except Exception:
        pass

    return str(value).strip()


# ============================================================
# NORMALIZE TEXT
# ============================================================

def normalize_text(value):

    value = excel_value(value)

    return re.sub(
        r"[^a-z0-9]",
        "",
        value.lower()
    )


def normalize_practice_name(value):
    """
    Normalize practice name for UHC matching.

    Rules:
    - Use text before the first comma.
    - Remove UHC Tax ID / number shown inside parentheses.
    - Remove punctuation and spaces.
    - Convert common UHC abbreviations to the same standard form.
    """
    value = excel_value(value)

    # Remove everything after the first comma.
    if "," in value:
        value = value.split(",", 1)[0]

    # Remove UHC Tax ID / number in parentheses.
    value = re.sub(r"\([^)]*\)", "", value)

    # Standardize common naming differences.
    value = value.lower()
    value = value.replace("mgt", "management")
    value = value.replace("virgina", "virginia")

    # Remove "of" because UHC sometimes omits it.
    value = re.sub(r"\bof\b", "", value)

    # Remove company suffixes.
    value = re.sub(r"\bpc\b", "", value)
    value = re.sub(r"\bllc\b", "", value)

    # Normalize remaining text.
    return re.sub(r"[^a-z0-9]", "", value)


# ============================================================
# CREATE DRIVER
# ============================================================

def create_driver():

    options = Options()

    options.add_argument("--start-maximized")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-popup-blocking")

    # "eager" = do not wait for every image / tracker to finish loading.
    # Pages become usable much sooner; the bot already uses explicit waits.
    options.page_load_strategy = "eager"

    # Hide Selenium automation banner.
    options.add_experimental_option(
        "excludeSwitches",
        ["enable-automation"]
    )

    options.add_experimental_option(
        "useAutomationExtension",
        False
    )

    driver = webdriver.Chrome(
        options=options
    )

    driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)
    driver.set_script_timeout(SCRIPT_TIMEOUT)

    return driver


# ============================================================
# MANUAL LOGIN
# ============================================================

def wait_for_manual_login():

    root = tk.Tk()
    root.withdraw()

    messagebox.showinfo(
        "UHC Login",
        "Please complete the UHC login manually.\n\n"
        "After successful login, click OK."
    )

    root.destroy()


# ============================================================
# SAVE MAIN OUTPUT EXCEL
# ============================================================

def result_sequence_number(value):

    """Returns the Result Sequence as an int, or 0 when blank/invalid."""

    try:

        return int(float(excel_value(value)))

    except Exception:

        return 0


def build_output_dataframe(df, extra_rows):

    """
    Main output = one row per UHC RESULT.

    Result #1 lives in the input row itself.
    Result #2, #3 ... are inserted directly below it, carrying the
    same input columns (Patient, Member ID, DOS ...) plus their own
    result columns.
    """

    if not extra_rows or not any(extra_rows.values()):

        return df

    records = []

    for index, record in zip(
        df.index,
        df.to_dict("records")
    ):

        records.append(record)

        records.extend(
            extra_rows.get(index, [])
        )

    return pd.DataFrame(
        records,
        columns=list(df.columns)
    )


def build_result_output_row(df, index, data):

    """
    Creates the main-output row for result #2, #3 ...
    Input columns are copied from the input row; result/output
    columns come from the extracted data.
    """

    base = df.loc[index].to_dict()

    record = {}

    for column in df.columns:

        if column in OUTPUT_COLUMNS:

            record[column] = excel_value(
                data.get(column, "")
            )

        else:

            record[column] = base.get(column, "")

    return record


def drop_stale_continuation_rows(df):

    """
    When a previous OUTPUT file is used as input again, result #2/#3
    rows are already inside it.

    - If their input row is Completed  -> keep them (they are skipped).
    - If their input row will be re-run -> drop them, because the re-run
      creates them again (prevents duplicates).
    """

    if "Result Sequence" not in df.columns:

        return df

    keep = []

    base_completed = False

    for _, row in df.iterrows():

        if result_sequence_number(
            row.get("Result Sequence", "")
        ) > 1:

            keep.append(base_completed)

        else:

            keep.append(True)

            base_completed = (
                excel_value(
                    row.get("Bot Status", "")
                ).lower()
                == "completed"
            )

    if all(keep):

        return df

    return df[keep].reset_index(drop=True)


def save_input_status(df):
    """
    Update the selected INPUT Excel with only its original input columns
    plus the final Processing Status column.

    This prevents the input workbook from becoming an extraction/output
    workbook while still allowing the bot to remember which rows were
    already processed.
    """
    global source_input_excel_file
    global source_input_columns

    if not source_input_excel_file or not source_input_columns:
        return True

    try:
        columns = [
            column
            for column in source_input_columns
            if column in df.columns
            and column != PROCESSING_STATUS_COLUMN
        ]

        status_df = df[columns].copy()

        if PROCESSING_STATUS_COLUMN not in status_df.columns:
            status_df[PROCESSING_STATUS_COLUMN] = (
                df[PROCESSING_STATUS_COLUMN]
                if PROCESSING_STATUS_COLUMN in df.columns
                else PROCESSING_NOT_PROCESSED
            )
        else:
            status_df[PROCESSING_STATUS_COLUMN] = df[
                PROCESSING_STATUS_COLUMN
            ]

        # Processing Status must always be the final column.
        status_values = status_df[PROCESSING_STATUS_COLUMN].copy()
        status_df = status_df.drop(columns=[PROCESSING_STATUS_COLUMN])
        status_df[PROCESSING_STATUS_COLUMN] = status_values

        status_df.to_excel(
            source_input_excel_file,
            index=False,
            sheet_name="Input"
        )

        return True

    except PermissionError:
        print(
            "WARNING: Input Excel is OPEN. "
            "Close it so Processing Status can be updated."
        )
        return False

    except Exception as exc:
        print(f"Input status save error: {exc}")
        return False


def save_progress(df, excel_file):

    try:

        output_df = build_output_dataframe(
            df,
            extra_result_rows
        )

        output_df.to_excel(
            excel_file,
            index=False,
            sheet_name="Input_Processing"
        )

        # Keep the selected INPUT workbook clean: only original input
        # fields + Processing Status are written back to it.
        save_input_status(df)

        print(
            f"Excel updated successfully: {excel_file}"
        )

        return True

    except PermissionError:

        print(
            "WARNING: Excel file is OPEN. "
            "Please close Excel. Bot will continue."
        )

        return False

    except Exception as exc:

        print(
            f"Excel save error: {exc}"
        )

        return False


# ============================================================
# SAVE EXTRACTION WORKBOOK
# ============================================================
#
# IMPORTANT:
# ONE SHEET ONLY.
#
# All:
#   tracking_rows
#   raw_detail_rows
#   extraction_details
#
# are combined into:
#
#   Claim Tracking
#
# No Payment sheet.
# No Denial sheet.
# No Error sheet.
# No Other sheet.
# ============================================================

def save_extraction_workbook(
    tracking_rows,
    raw_detail_rows,
    extraction_details,
    output_file
):
    """Save only captured Claim Detail information."""

    try:
        claim_detail_columns = [
            "Run Timestamp",
            "Input Row",
            "Patient First Name",
            "Patient Last Name",
            "Patient Name",
            "MEMBER ID",
            "UHC Member ID",
            "Practice Name",
            "Provider Name",
            "DOB",
            "FROM DOS",
            "TO DOS",
            "From DOS",
            "To DOS",
            "Result Sequence",
            "Result Type",
            "UHC Claim Number",
            "Claim Status",
            "StatusDefinitions",
            "Processed Date",
            "Check Date",
            "CPT Code",
            "Billed Amount",
            "Paid Amount",
            "Total Paid",
            "Patient Account Number",
            "UHC Check Number",
            "Check Amount",
            "Remark Code",
            "CARC",
            "Bot Status",
            "Bot Error",
            "AR Notes"
        ]

        rows = []
        for item in extraction_details or []:
            if isinstance(item, dict):
                rows.append({
                    column: excel_value(item.get(column, ""))
                    for column in claim_detail_columns
                })

        df = pd.DataFrame(
            rows,
            columns=claim_detail_columns
        ).fillna("")

        with pd.ExcelWriter(
            output_file,
            engine="openpyxl",
            mode="w"
        ) as writer:

            df.to_excel(
                writer,
                sheet_name="Claim Detail",
                index=False
            )

            worksheet = writer.sheets["Claim Detail"]
            worksheet.freeze_panes = "A2"

            if worksheet.max_row >= 1:
                worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:
                max_length = 0
                for cell in column_cells:
                    try:
                        value = "" if cell.value is None else str(cell.value)
                        max_length = max(max_length, len(value))
                    except Exception:
                        pass

                worksheet.column_dimensions[
                    column_cells[0].column_letter
                ].width = min(max(max_length + 2, 10), 50)

        print(
            f"[CLAIM DETAIL] Saved {len(df)} rows into ONE sheet: Claim Detail"
        )
        print(f"[CLAIM DETAIL] File: {output_file}")
        return True

    except PermissionError:
        print(
            "WARNING: Extraction workbook is OPEN. "
            "Please close it so Claim Detail can be saved."
        )
        return False

    except Exception as exc:
        print(f"Claim Detail workbook save error: {exc}")
        return False


# ============================================================
# BODY TEXT
# ============================================================

def get_body_text(driver):

    try:

        return driver.find_element(
            By.TAG_NAME,
            "body"
        ).text

    except Exception:

        return ""


# ============================================================
# STUCK PAGE / CHROME ERROR RECOVERY  (auto "F5")
# ============================================================

CHROME_ERROR_URL_PREFIXES = (
    "chrome-error://",
    "about:neterror"
)

CHROME_ERROR_MARKERS = [
    "this site can't be reached",
    "this site can\u2019t be reached",
    "this page isn't working",
    "this page isn\u2019t working",
    "aw, snap",
    "your connection was interrupted",
    "took too long to respond",
    "refused to connect",
    "unable to connect",
    "no internet",
    "err_connection",
    "err_timed_out",
    "err_name_not_resolved",
    "err_internet_disconnected",
    "err_network_changed",
    "err_empty_response",
    "err_http2",
    "err_ssl",
    "err_too_many_redirects",
    "err_failed",
    "http error 5",
    "502 bad gateway",
    "503 service unavailable",
    "504 gateway",
    "gateway time-out",
    "gateway timeout"
]

# UHC's own "try again" banners. These are transient -> refresh helps.
TRANSIENT_PORTAL_ERROR_PHRASES = [
    "something went wrong",
    "unexpected error",
    "unable to process",
    "error occurred",
    "error has occurred",
    "we're sorry",
    "we\u2019re sorry",
    "try again later",
    "temporarily unavailable",
    "service unavailable"
]


# Wrong member / DOB / date typed in -> refreshing cannot fix it.
INPUT_ERROR_PHRASES = [
    "invalid information",
    "invalid member",
    "invalid date",
    "please enter valid"
]


def body_has_input_error(body):

    body = (body or "").lower()

    return any(
        phrase in body
        for phrase in INPUT_ERROR_PHRASES
    )


def mark_progress():

    """Tells the watchdog the bot is still moving."""

    global last_progress_time

    last_progress_time = time.time()


def check_progress_watchdog():

    """
    Whole-bot watchdog. If nothing has progressed for NO_PROGRESS_LIMIT
    seconds the current input row is failed (and retried) instead of the
    bot hanging forever in the middle of a claim.
    """

    if (
        last_progress_time
        and time.time() - last_progress_time
        > NO_PROGRESS_LIMIT
    ):

        mark_progress()

        raise Exception(
            f"Bot was stuck - no progress for "
            f"{NO_PROGRESS_LIMIT} seconds."
        )


def stop_page_loading(driver):

    try:

        driver.execute_script(
            "window.stop();"
        )

    except Exception:

        pass


def wait_for_document_ready(driver, timeout=20):

    end_time = time.time() + timeout

    while time.time() < end_time:

        try:

            state = driver.execute_script(
                "return document.readyState;"
            )

            if state in ("interactive", "complete"):

                return True

        except Exception:

            pass

        time.sleep(0.5)

    return False


def is_chrome_error_page(driver):

    """
    True when Chrome itself is showing an error page
    ("This site can't be reached", ERR_*, 502/503/504 ...) or the
    tab is not answering at all.
    """

    global last_good_url

    try:

        url = (driver.current_url or "").lower()

    except Exception:

        return True

    if url.startswith(CHROME_ERROR_URL_PREFIXES):

        return True

    try:

        title = (driver.title or "").lower()

    except Exception:

        title = ""

    body = get_body_text(driver).lower()

    # Real claim pages are long. Error pages are short.
    if len(body) < 1500:

        if any(
            marker in body or marker in title
            for marker in CHROME_ERROR_MARKERS
        ):

            return True

        if re.search(r"\berr_[a-z0-9_]+\b", body):

            return True

    if url.startswith("http"):

        last_good_url = driver.current_url

    return False


def is_transient_portal_error(driver, body=None):

    if body is None:

        body = get_body_text(driver)

    body = body.lower()

    return any(
        phrase in body
        for phrase in TRANSIENT_PORTAL_ERROR_PHRASES
    )


def hard_reload(driver):

    """
    F5 did not help (Chrome error page still showing) -> load the last
    good page by URL. The practice selection is re-checked afterwards.
    """

    target = (
        last_good_url
        or claims_search_url
        or UHC_URL
    )

    print(
        f"[AUTO-REFRESH] Reloading page by URL: {target}"
    )

    try:

        driver.get(
            target
        )

    except TimeoutException:

        stop_page_loading(
            driver
        )

    except Exception as exc:

        print(
            f"[AUTO-REFRESH] Reload error: {exc}"
        )

    reset_practice_state()

    wait_for_document_ready(
        driver,
        20
    )

    time.sleep(
        MEDIUM_WAIT
    )


# ============================================================
# NAVIGATION LINKS (Claims menu / Claims search results)
# ============================================================
#
#   <a href="/" data-discover="true">Claims</a>
#       Top menu -> opens a fresh Claims search form.
#
#   <a href="/results/<token>" data-discover="true">Claims search results</a>
#       Shown on the claim detail page -> goes back to the results
#       list of the SAME search (no need to type the search again).
#       The <token> is different for every search, so the link is
#       found by its text / "/results/" prefix - never hard-coded.
# ============================================================

def click_visible_link(
    driver,
    locators,
    text_contains="",
    wait_seconds=0,
    text_regex=""
):

    """
    Finds the first visible link matching one of `locators`
    [(By.X, "selector"), ...] (containing `text_contains` and / or whose
    WHOLE text matches `text_regex`, when given) and clicks it.
    Returns True when it was clicked.
    """

    end_time = time.time() + wait_seconds

    while True:

        for by, selector in locators:

            try:

                elements = driver.find_elements(
                    by,
                    selector
                )

            except Exception:

                continue

            for element in elements:

                try:

                    if not element.is_displayed():
                        continue

                    if (
                        text_contains
                        and text_contains.lower()
                        not in excel_value(
                            element.text
                        ).lower()
                    ):
                        continue

                    if (
                        text_regex
                        and not re.fullmatch(
                            text_regex,
                            excel_value(
                                element.text
                            )
                        )
                    ):
                        continue

                    driver.execute_script(
                        "arguments[0].scrollIntoView("
                        "{block:'center'});",
                        element
                    )

                    time.sleep(
                        SHORT_WAIT
                    )

                    try:

                        element.click()

                    except TimeoutException:

                        # Page load hung after the click.
                        stop_page_loading(
                            driver
                        )

                        return True

                    except Exception:

                        driver.execute_script(
                            "arguments[0].click();",
                            element
                        )

                    return True

                except StaleElementReferenceException:

                    continue

                except Exception:

                    continue

        if time.time() >= end_time:

            return False

        time.sleep(
            0.5
        )


def click_member_number_button(
    driver,
    wait_seconds=0
):

    """
    Some searches show a member-number BUTTON first, e.g.

        <button type="button" class="... hyperlink abyss-link-root">
            13246164001</button>

    Clicking it opens the claim screen where the claim links
    (<a data-testid="claim-number-link-0-..." href="/summary/...">)
    are listed. The number is different for every member, so the button
    is recognised by its shape (a button link whose text is only digits),
    never by a fixed number.

    Returns True when a member button was found and clicked, False when
    there is none (the caller then simply carries on as before).
    """

    return click_visible_link(
        driver,
        [
            (
                By.CSS_SELECTOR,
                "button.abyss-link-root"
            ),
            (
                By.CSS_SELECTOR,
                "button.hyperlink"
            )
        ],
        text_regex=(
            r"\d{%d,}" % MEMBER_BUTTON_MIN_DIGITS
        ),
        wait_seconds=wait_seconds
    )


def click_claims_menu_link(
    driver,
    wait_seconds=CLAIMS_LINK_CHECK_SECONDS
):

    """Clicks <a href="/" data-discover="true">Claims</a>."""

    return click_visible_link(
        driver,
        [
            (
                By.CSS_SELECTOR,
                'a[href="/"][data-discover="true"]'
            ),
            (
                By.XPATH,
                "//a[normalize-space()='Claims']"
            )
        ],
        text_contains="claims",
        wait_seconds=wait_seconds
    )


def click_claims_search_results_link(
    driver,
    wait_seconds=RESULTS_LINK_CHECK_SECONDS
):

    """
    Clicks <a href="/results/..." data-discover="true">
    Claims search results</a>  (results list of the same search).
    """

    return click_visible_link(
        driver,
        [
            (
                By.XPATH,
                "//a[contains(@href,'/results/') and "
                "normalize-space()='Claims search results']"
            ),
            (
                By.XPATH,
                "//a[normalize-space()='Claims search results']"
            ),
            (
                By.CSS_SELECTOR,
                'a[href^="/results/"][data-discover="true"]'
            )
        ],
        text_contains="results",
        wait_seconds=wait_seconds
    )


def refresh_page(driver, reason="", claims_first=False):

    """
    Presses F5 (refresh). Falls back to a URL reload.

    claims_first=True -> BEFORE pressing F5 the "Claims" menu link is
    looked for. If it is there it is clicked (F5 is skipped) and True is
    returned. If it cannot be found F5 is pressed as before.

    Only use claims_first on the Claims search / results pages. On the
    claim DETAIL page F5 must stay F5 - the Claims link would leave the
    page the bot is waiting for.
    """

    if claims_first:

        on_error_page = False

        try:

            on_error_page = is_chrome_error_page(
                driver
            )

        except Exception:

            on_error_page = True

        # A Chrome error page has no Claims link -> straight to F5.
        if not on_error_page:

            print(
                f"[AUTO-REFRESH] {reason} -> looking for the "
                f"Claims link before F5..."
            )

            if click_claims_menu_link(
                driver
            ):

                print(
                    "[AUTO-REFRESH] Claims link found and clicked "
                    "(F5 not needed)."
                )

                wait_for_document_ready(
                    driver,
                    20
                )

                time.sleep(
                    MEDIUM_WAIT
                )

                return True

            print(
                "[AUTO-REFRESH] Claims link not found."
            )

    print(
        f"[AUTO-REFRESH] {reason} -> pressing F5 (refresh)..."
    )

    try:

        driver.refresh()

    except TimeoutException:

        stop_page_loading(
            driver
        )

    except Exception as exc:

        print(
            f"[AUTO-REFRESH] F5 failed ({exc})."
        )

        hard_reload(
            driver
        )

        return False

    wait_for_document_ready(
        driver,
        20
    )

    if is_chrome_error_page(
        driver
    ):

        print(
            "[AUTO-REFRESH] Chrome error page is "
            "still showing after F5."
        )

        hard_reload(
            driver
        )

        return False

    time.sleep(
        MEDIUM_WAIT
    )

    return False


def ensure_page_healthy(driver):

    """Called before every input row: never start on a broken page."""

    try:

        if is_chrome_error_page(
            driver
        ):

            refresh_page(
                driver,
                "Chrome error page before starting the claim"
            )

    except Exception as exc:

        print(
            f"[AUTO-REFRESH] Health check error: {exc}"
        )


def wait_with_refresh(
    driver,
    is_ready,
    description,
    refresh_after=STUCK_REFRESH_SECONDS,
    max_refreshes=MAX_PAGE_REFRESHES,
    poll=1.0,
    claims_first=False
):

    """
    Waits until is_ready() is True - but instead of only waiting it
    presses F5 when

        * Chrome shows an error page, or
        * nothing became ready for `refresh_after` seconds.

    Returns True when ready, False after max_refreshes F5 attempts.
    """

    attempt_start = time.time()

    refreshes = 0

    while True:

        check_progress_watchdog()

        try:

            if is_ready():

                return True

        except Exception:

            pass

        error_page = False

        try:

            error_page = is_chrome_error_page(
                driver
            )

        except Exception:

            error_page = True

        stuck = (
            time.time() - attempt_start
            >= refresh_after
        )

        if error_page or stuck:

            if refreshes >= max_refreshes:

                return False

            refreshes += 1

            refresh_page(
                driver,
                f"{description}: "
                + (
                    "Chrome error page"
                    if error_page
                    else f"stuck {refresh_after}s"
                )
                + f" (F5 {refreshes}/{max_refreshes})",
                claims_first=claims_first
            )

            attempt_start = time.time()

            continue

        time.sleep(
            poll
        )


def recover_claim_search(driver, search_args):

    """
    After F5 / reload the claim search form may be empty or the results
    gone. Get back to a filled-in, submitted claim search.
    """

    if not wait_for_claim_search_page(
        driver,
        refresh_after=15,
        max_refreshes=1
    ):

        hard_reload(
            driver
        )

        if not wait_for_claim_search_page(
            driver,
            refresh_after=15,
            max_refreshes=1
        ):

            practice = search_args.get(
                "practice_name",
                ""
            )

            if not practice or not change_practice_provider(
                driver,
                practice,
                search_args.get(
                    "provider_name",
                    ""
                )
            ):

                raise Exception(
                    "Unable to get back to the Claims "
                    "search page after refresh."
                )

    enter_claim_search_details(
        driver,
        search_args.get("member_id", ""),
        search_args.get("dob", ""),
        search_args.get("from_dos", ""),
        search_args.get("to_dos", "")
    )


# ============================================================
# CLAIM SEARCH PAGE
# ============================================================

def wait_for_claim_search_page(
    driver,
    refresh_after=STUCK_REFRESH_SECONDS,
    max_refreshes=MAX_PAGE_REFRESHES
):

    global claims_search_url

    def search_form_visible():

        return bool(
            driver.find_elements(
                By.CSS_SELECTOR,
                'input[name="search.claim.memberId"]'
            )
        )

    if wait_with_refresh(
        driver,
        search_form_visible,
        "Claims search page",
        refresh_after,
        max_refreshes,
        claims_first=True
    ):

        print(
            "Claims search page loaded."
        )

        try:

            url = driver.current_url

            if url.lower().startswith("http"):

                claims_search_url = url

        except Exception:

            pass

        mark_progress()

        return True

    print(
        "Claims search page did not load."
    )

    return False


# ============================================================
# OPEN PRACTICE / PROVIDER DRAWER
# ============================================================

def open_provider_selection(driver):

    try:

        button = WebDriverWait(
            driver,
            NORMAL_WAIT
        ).until(
            EC.presence_of_element_located(
                (
                    By.CSS_SELECTOR,
                    '[data-testid="provider-label"]'
                )
            )
        )

        driver.execute_script(
            """
            arguments[0].scrollIntoView({
                block:'center',
                inline:'center'
            });
            """,
            button
        )

        time.sleep(SHORT_WAIT)

        driver.execute_script(
            "arguments[0].click();",
            button
        )

        print(
            "Practice / Provider drawer opened."
        )

        return True

    except Exception as exc:

        print(
            f"Unable to open Practice / Provider drawer: {exc}"
        )

        return False


# ============================================================
# CANCEL PROVIDER DRAWER
# ============================================================

def cancel_provider_drawer(driver):

    try:

        cancel_button = WebDriverWait(
            driver,
            10
        ).until(
            EC.presence_of_element_located(
                (
                    By.CSS_SELECTOR,
                    '[data-testid="provider-drawer-cancel-button-abyss-button-content-container"]'
                )
            )
        )

        driver.execute_script(
            """
            arguments[0].scrollIntoView({
                block:'center'
            });
            """,
            cancel_button
        )

        time.sleep(SHORT_WAIT)

        driver.execute_script(
            "arguments[0].click();",
            cancel_button
        )

        print(
            "Provider drawer Cancel clicked successfully."
        )

        time.sleep(MEDIUM_WAIT)

        return True

    except Exception as exc:

        print(
            f"Cancel button error: {exc}"
        )

        return False


# ============================================================
# SELECT PRACTICE
# ============================================================

def select_practice(
    driver,
    practice_name
):

    practice_name = excel_value(
        practice_name
    )

    requested = normalize_practice_name(
        practice_name
    )

    print(
        f"Selecting Practice: {practice_name}"
    )

    print(
        f"Normalized requested practice: {requested}"
    )

    try:

        rows = WebDriverWait(
            driver,
            PRACTICE_WAIT
        ).until(
            EC.presence_of_all_elements_located(
                (
                    By.CSS_SELECTOR,
                    '[data-testid="corporate-taxid-table-row"]'
                )
            )
        )

    except TimeoutException:

        print(
            "Practice list did not load."
        )

        cancel_provider_drawer(
            driver
        )

        return False

    print(
        f"Practice rows found: {len(rows)}"
    )

    for row in rows:

        try:

            text = row.text.strip()

            if not text:
                continue

            print(
                f"Practice option: {text}"
            )

            normalized = normalize_practice_name(
                text
            )

            print(
                f"Normalized UHC practice: {normalized}"
            )

            if requested and normalized == requested:

                print(
                    f"Practice MATCHED: {text}"
                )

                driver.execute_script(
                    """
                    arguments[0].scrollIntoView({
                        block: 'center'
                    });
                    """,
                    row
                )

                time.sleep(SHORT_WAIT)

                driver.execute_script(
                    "arguments[0].click();",
                    row
                )

                print(
                    "Practice selected successfully."
                )

                time.sleep(LONG_WAIT)

                return True

        except StaleElementReferenceException:

            continue

        except Exception as e:

            print(
                f"Error checking practice row: {e}"
            )

            continue

    print(
        f"Practice NOT MATCHED: {practice_name}"
    )

    cancel_provider_drawer(
        driver
    )

    return False


# ============================================================
# SELECT FIRST PROVIDER
# ============================================================

def select_first_provider(driver):

    """
    Provider selection logic:

    SELECTED
        Provider list exists and first provider selected.

    NOT_OPEN
        Provider tab/list does not exist or did not open.

    FAILED
        Provider list exists but no provider could be selected.
    """

    print()
    print(
        "Checking whether Provider tab/list is available..."
    )

    try:

        rows = WebDriverWait(
            driver,
            8
        ).until(
            EC.presence_of_all_elements_located(
                (
                    By.CSS_SELECTOR,
                    '[data-testid="care-provider-table-row"]'
                )
            )
        )

    except TimeoutException:

        print(
            "Provider tab/list is NOT open."
        )

        print(
            "Provider selection will be skipped."
        )

        return "NOT_OPEN"

    except Exception as exc:

        print(
            f"Provider list check error: {exc}"
        )

        return "NOT_OPEN"

    if not rows:

        print(
            "Provider list is empty."
        )

        return "NOT_OPEN"

    print(
        f"Provider rows found: {len(rows)}"
    )

    # ========================================================
    # ALWAYS SELECT FIRST VISIBLE PROVIDER
    # ========================================================

    for row in rows:

        try:

            if not row.is_displayed():
                continue

            provider_text = excel_value(
                row.text
            )

            if not provider_text:
                continue

            print(
                f"FIRST PROVIDER AVAILABLE: "
                f"{provider_text}"
            )

            driver.execute_script(
                """
                arguments[0].scrollIntoView({
                    block:'center',
                    inline:'center'
                });
                """,
                row
            )

            time.sleep(SHORT_WAIT)

            try:

                row.click()

            except Exception:

                driver.execute_script(
                    "arguments[0].click();",
                    row
                )

            print(
                "First provider selected successfully."
            )

            time.sleep(MEDIUM_WAIT)

            return "SELECTED"

        except StaleElementReferenceException:

            continue

        except Exception as exc:

            print(
                f"Unable to select provider row: {exc}"
            )

            continue

    print(
        "Provider list was available, "
        "but provider could not be selected."
    )

    return "FAILED"


# ============================================================
# OLD PROVIDER MATCH FUNCTION
# ============================================================
# Kept for compatibility if used elsewhere.
# The current workflow does NOT use provider-name matching.
# ============================================================

def select_provider_if_matched(
    driver,
    provider_name
):

    provider_name = excel_value(
        provider_name
    )

    requested = normalize_text(
        provider_name
    )

    print(
        f"Looking for Provider: {provider_name}"
    )

    try:

        rows = WebDriverWait(
            driver,
            PROVIDER_WAIT
        ).until(
            EC.presence_of_all_elements_located(
                (
                    By.CSS_SELECTOR,
                    '[data-testid="care-provider-table-row"]'
                )
            )
        )

    except TimeoutException:

        print(
            "Provider screen/list did not load."
        )

        return "NOT_LOADED"

    if not rows:

        return "NOT_MATCHED"

    for row in rows:

        try:

            text = row.text.strip()

            if not text:
                continue

            normalized = normalize_text(
                text
            )

            if (
                requested == normalized
                or requested in normalized
                or normalized in requested
            ):

                driver.execute_script(
                    """
                    arguments[0].scrollIntoView({
                        block:'center'
                    });
                    """,
                    row
                )

                time.sleep(SHORT_WAIT)

                driver.execute_script(
                    "arguments[0].click();",
                    row
                )

                return "MATCHED"

        except Exception:

            continue

    return "NOT_MATCHED"


# ============================================================
# SAVE PRACTICE / PROVIDER
# ============================================================

def click_provider_save(driver):

    try:

        save_button = WebDriverWait(
            driver,
            SAVE_WAIT
        ).until(
            EC.presence_of_element_located(
                (
                    By.CSS_SELECTOR,
                    '[data-testid="provider-drawer-save-button-abyss-button-content-container"]'
                )
            )
        )

        driver.execute_script(
            """
            arguments[0].scrollIntoView({
                block:'center'
            });
            """,
            save_button
        )

        time.sleep(SHORT_WAIT)

        try:

            save_button.click()

        except Exception:

            driver.execute_script(
                "arguments[0].click();",
                save_button
            )

        print(
            "Save button clicked successfully."
        )

        time.sleep(LONG_WAIT)

        return True

    except Exception as exc:

        print(
            f"Save button error: {exc}"
        )

        return False


# ============================================================
# CHANGE PRACTICE / PROVIDER
# ============================================================

def change_practice_provider(
    driver,
    practice_name,
    provider_name
):

    global current_practice
    global current_provider

    practice_name = excel_value(
        practice_name
    )

    provider_name = excel_value(
        provider_name
    )

    # ========================================================
    # SAME PRACTICE
    # ========================================================

    if (
        current_practice
        and
        normalize_practice_name(current_practice)
        == normalize_practice_name(practice_name)
    ):

        print(
            f"Practice already selected: {practice_name}"
        )

        return True

    # ========================================================
    # OPEN DRAWER
    # ========================================================

    if not open_provider_selection(
        driver
    ):

        return False

    # ========================================================
    # SELECT PRACTICE
    # ========================================================

    practice_selected = select_practice(
        driver,
        practice_name
    )

    if not practice_selected:

        print(
            f"Practice was NOT matched: "
            f"{practice_name}"
        )

        return False

    print()
    print(
        f"Practice selected: {practice_name}"
    )

    # ========================================================
    # PROVIDER LOGIC
    #
    # If Provider tab/list exists:
    #     select FIRST provider.
    #
    # If Provider tab/list doesn't exist:
    #     don't fail.
    #     click Save directly.
    # ========================================================

    provider_result = select_first_provider(
        driver
    )

    if provider_result == "SELECTED":

        current_provider = "FIRST PROVIDER"

        print(
            "Provider tab available."
        )

        print(
            "FIRST provider selected."
        )

    elif provider_result == "NOT_OPEN":

        current_provider = "NOT AVAILABLE"

        print(
            "Provider tab/list is NOT available."
        )

        print(
            "Provider selection will be skipped."
        )

        print(
            "Proceeding directly to Save."
        )

    else:

        current_provider = "NOT SELECTED"

        print(
            "Provider list was available, "
            "but provider selection failed."
        )

        print(
            "Attempting Save directly."
        )

    # ========================================================
    # ALWAYS SAVE
    # ========================================================

    print()
    print(
        "Clicking Save after Practice selection..."
    )

    if not click_provider_save(
        driver
    ):

        raise Exception(
            f"Unable to save Practice: "
            f"{practice_name}"
        )

    # ========================================================
    # WAIT FOR CLAIM SEARCH
    # ========================================================

    if not wait_for_claim_search_page(
        driver
    ):

        raise Exception(
            "Claims search page did not load after "
            f"saving Practice: {practice_name}"
        )

    # ========================================================
    # UPDATE GLOBAL STATE
    # ========================================================

    current_practice = practice_name

    print()
    print(
        f"Practice changed successfully: "
        f"{practice_name}"
    )

    print(
        f"Provider selection: {current_provider}"
    )

    return True


# ============================================================
# SAFE CLICK FIELD
# ============================================================

def safe_click_field(
    driver,
    selector,
    timeout=30
):

    end_time = time.time() + timeout
    last_error = ""

    while time.time() < end_time:

        try:

            field = WebDriverWait(
                driver,
                3
            ).until(
                EC.presence_of_element_located(
                    (
                        By.CSS_SELECTOR,
                        selector
                    )
                )
            )

            drawer_visible = False

            drawer_selectors = [
                '[data-testid*="provider-drawer"]',
                '.abyss-modal-container'
            ]

            for drawer_selector in drawer_selectors:

                try:

                    drawers = driver.find_elements(
                        By.CSS_SELECTOR,
                        drawer_selector
                    )

                    for drawer in drawers:

                        try:

                            if drawer.is_displayed():

                                drawer_visible = True
                                break

                        except Exception:

                            continue

                    if drawer_visible:
                        break

                except Exception:

                    continue

            if drawer_visible:

                time.sleep(1)

                continue

            driver.execute_script(
                """
                arguments[0].scrollIntoView({
                    block:'center',
                    inline:'center'
                });
                """,
                field
            )

            time.sleep(0.3)

            driver.execute_script(
                "arguments[0].click();",
                field
            )

            return field

        except Exception as exc:

            last_error = str(exc)

            time.sleep(0.5)

    raise Exception(
        f"Unable to click field {selector}: "
        f"{last_error}"
    )


# ============================================================
# ENTER CLAIM SEARCH
# ============================================================

def enter_claim_search_details(
    driver,
    member_id,
    dob,
    from_dos,
    to_dos
):

    if not wait_for_claim_search_page(
        driver
    ):

        raise Exception(
            "Claim search page did not load"
        )

    member_id = excel_value(
        member_id
    )

    dob = excel_value(
        dob
    )

    from_dos = excel_value(
        from_dos
    )

    to_dos = excel_value(
        to_dos
    )

    print(
        f"Member ID: {member_id}"
    )

    print(
        f"DOB: {dob}"
    )

    print(
        f"From DOS: {from_dos}"
    )

    print(
        f"To DOS: {to_dos}"
    )

    fields = [

        (
            'input[name="search.claim.memberId"]',
            member_id
        ),

        (
            'input[name="search.claim.dateOfBirth"]',
            dob
        ),

        (
            'input[name="search.dates.firstServiceDate"]',
            from_dos
        ),

        (
            'input[name="search.dates.lastServiceDate"]',
            to_dos
        )
    ]

    for selector, value in fields:

        field = safe_click_field(
            driver,
            selector,
            30
        )

        field.clear()

        field.send_keys(
            value
        )

        time.sleep(0.3)

    submit = WebDriverWait(
        driver,
        NORMAL_WAIT
    ).until(
        EC.presence_of_element_located(
            (
                By.XPATH,
                "//span[normalize-space()='Submit search']"
                "/ancestor::button[1]"
            )
        )
    )

    driver.execute_script(
        """
        arguments[0].scrollIntoView({
            block:'center'
        });
        """,
        submit
    )

    time.sleep(SHORT_WAIT)

    try:

        submit.click()

    except TimeoutException:

        stop_page_loading(
            driver
        )

    except Exception:

        driver.execute_script(
            "arguments[0].click();",
            submit
        )

    print(
        "Submit Search clicked successfully."
    )

    return True


# ============================================================
# NO CLAIM
# ============================================================

def is_no_claim_message_visible(driver, body=None):

    if body is None:

        body = get_body_text(
            driver
        )

    body = body.lower()

    phrases = [

        "please check the member information entered",

        "a claim cannot be found matching the information entered",

        "member found, but no claim found",

        "no claim found",

        "no claims found",

        "no results found",

        "no results"
    ]

    return any(
        phrase in body
        for phrase in phrases
    )


# ============================================================
# MISDIRECTED
# ============================================================

def is_misdirected_claim(driver, body=None):

    if body is None:

        body = get_body_text(
            driver
        )

    body = body.lower()

    return any(
        phrase in body
        for phrase in [
            "misdirected",
            "misdirected claim",
            "claim is misdirected"
        ]
    )


# ============================================================
# CLAIM NUMBER FROM TEXT
# ============================================================

def extract_claim_number_from_text(text):

    if not text:
        return ""

    text = str(text).strip()

    patterns = [

        r"\bRC\d{6,}\b",

        r"\bRC[A-Z0-9\-]{6,}\b",

        r"\b[A-Z]{2}\d{8,}\b",

        r"\b\d{7,}\b"
    ]

    for pattern in patterns:

        match = re.search(
            pattern,
            text,
            re.IGNORECASE
        )

        if match:

            return match.group(0).strip()

    return ""


# ============================================================
# DECODE CLAIM HREF
# ============================================================

def decode_claim_href(href):

    if not href:
        return {}

    try:

        token = (
            href
            .split("/summary/", 1)[1]
            .split("?", 1)[0]
            .strip()
        )

        token = unquote(
            token
        )

        padding = "=" * (
            -len(token) % 4
        )

        decoded = base64.urlsafe_b64decode(
            token + padding
        ).decode(
            "utf-8"
        )

        return json.loads(
            decoded
        )

    except Exception:

        return {}


# ============================================================
# CLASSIFY CLAIM RESULT
# ============================================================

def classify_claim_result(
    claim_info
):

    status = excel_value(
        claim_info.get("Status")
        or claim_info.get("claimStatus")
        or claim_info.get("claimStatus507")
        or ""
    ).lower()

    paid = excel_value(
        claim_info.get("totalPaidAmount")
        or claim_info.get("totalPaid")
        or ""
    )

    if (
        "denied" in status
        or status == "denial"
    ):

        return "Denial"

    if (
        "finalized" in status
        or "paid" in status
        or (
            is_money_value(paid)
            and paid not in {
                "$0.00",
                "0.00",
                "0"
            }
        )
    ):

        return "Payment"

    return "Other"


# ============================================================
# VISIBLE RESULT LINK ELEMENTS
# ============================================================
#
# Single source of truth for "which links are the results".
# The ORDER of this list is the result position. Every result is
# kept - even when two results have the SAME href or the SAME
# claim number - because each one is a separate UHC result.
# ============================================================

def get_visible_result_link_elements(
    driver
):

    selectors = [
        'a[data-testid^="claim-number-link-"]',
        'a[href*="/summary/"]'
    ]

    for selector in selectors:

        try:

            elements = driver.find_elements(
                By.CSS_SELECTOR,
                selector
            )

        except Exception:

            continue

        visible = []

        for element in elements:

            try:

                if not element.is_displayed():
                    continue

                if not excel_value(
                    element.get_attribute("href")
                ):
                    continue

                visible.append(
                    element
                )

            except Exception:

                continue

        if visible:

            return visible

    return []


# ============================================================
# GET ALL CLAIM RESULT LINKS
# ============================================================

def get_all_claim_result_links(
    driver
):

    elements = get_visible_result_link_elements(
        driver
    )

    results = []

    href_counts = {}
    claim_counts = {}

    for position, element in enumerate(
        elements
    ):

        try:

            href = excel_value(
                element.get_attribute("href")
            )

            text = excel_value(
                element.text
            )

            if not href:
                continue

            info = decode_claim_href(
                href
            )

            if not isinstance(info, dict):

                info = {}

            claim_number = (
                excel_value(
                    info.get("actualClaimNumber")
                )
                or excel_value(
                    info.get("claimNumber")
                )
                or extract_claim_number_from_text(
                    text
                )
                or text
            )

            # NOTE:
            # Results are NOT de-duplicated by href / claim number.
            # If a claim was submitted 3 times, all 3 results are kept.
            href_occurrence = href_counts.get(
                href,
                0
            )

            href_counts[href] = (
                href_occurrence + 1
            )

            claim_occurrence = claim_counts.get(
                claim_number,
                0
            )

            claim_counts[claim_number] = (
                claim_occurrence + 1
            )

            info["_href"] = href
            info["_link_text"] = text
            info["_claim_number"] = claim_number
            info["_position"] = position
            info["_href_occurrence"] = href_occurrence
            info["_claim_occurrence"] = claim_occurrence
            info["_total_results"] = len(
                elements
            )
            info["_result_type"] = (
                classify_claim_result(
                    info
                )
            )

            results.append(
                info
            )

        except StaleElementReferenceException:

            continue

        except Exception:

            continue

    return results


# ============================================================
# FIND THE SAME RESULT AGAIN AFTER RE-RUNNING THE SEARCH
# ============================================================
#
# Result #2 / #3 are opened after returning to Claims and searching
# again. The result is located by POSITION first (and href to verify),
# then by "n-th occurrence" of the same href / claim number, so
# identical-looking results are never mixed up with result #1.
# ============================================================

def pick_refreshed_result(
    refreshed_links,
    original
):

    if not refreshed_links:

        return None

    target_href = original.get(
        "_href",
        ""
    )

    target_claim = original.get(
        "_claim_number",
        ""
    )

    position = original.get(
        "_position"
    )

    # 1. Same position AND same href.
    if (
        isinstance(position, int)
        and 0 <= position < len(refreshed_links)
    ):

        candidate = refreshed_links[position]

        if (
            target_href
            and candidate.get("_href") == target_href
        ):

            return candidate

    # 2. n-th occurrence of the same href.
    if target_href:

        same_href = [
            item
            for item in refreshed_links
            if item.get("_href") == target_href
        ]

        if same_href:

            occurrence = original.get(
                "_href_occurrence",
                0
            ) or 0

            return same_href[
                min(
                    occurrence,
                    len(same_href) - 1
                )
            ]

    # 3. n-th occurrence of the same claim number.
    if target_claim:

        same_claim = [
            item
            for item in refreshed_links
            if item.get("_claim_number") == target_claim
        ]

        if same_claim:

            occurrence = original.get(
                "_claim_occurrence",
                0
            ) or 0

            return same_claim[
                min(
                    occurrence,
                    len(same_claim) - 1
                )
            ]

    # 4. Same number of results -> trust the position.
    if (
        isinstance(position, int)
        and original.get("_total_results")
        == len(refreshed_links)
        and 0 <= position < len(refreshed_links)
    ):

        return refreshed_links[position]

    return None


# ============================================================
# WAIT FOR ALL CLAIM RESULTS
# ============================================================

def wait_for_all_claim_results(
    driver,
    search_args=None
):

    """
    Waits for the claim result list. It does NOT only wait:

      * Chrome error page / portal error banner  -> F5 immediately
      * nothing on screen for STUCK_REFRESH_SECONDS -> F5
      * after F5 the results are not restored    -> the claim search is
        entered and submitted again (needs `search_args`)

    Returns (status, links) with status one of:
    CLAIM_FOUND / NO_CLAIM / MISDIRECTED / TIMEOUT
    """

    print(
        "Waiting for all claim result links..."
    )

    last_signature = None
    stable_since = None
    latest_links = []

    attempt_start = time.time()
    refreshes = 0
    resubmit_pending = False
    refreshed_at = 0.0

    member_clicks = 0
    member_clicked_at = 0.0

    while True:

        check_progress_watchdog()

        body = ""

        try:

            body = get_body_text(
                driver
            )

            if is_misdirected_claim(
                driver,
                body
            ):

                return (
                    "MISDIRECTED",
                    []
                )

            links = get_all_claim_result_links(
                driver
            )

            if links:

                # ------------------------------------------------
                # Do NOT return on the first link that appears.
                # Wait until the list of results stops changing so
                # every result (Denial, Denial, Payment ...) is
                # captured, not only the first one that rendered.
                # ------------------------------------------------

                signature = tuple(
                    (
                        item.get("_href", ""),
                        item.get("_claim_number", "")
                    )
                    for item in links
                )

                if signature != last_signature:

                    last_signature = signature
                    stable_since = time.time()
                    latest_links = links

                elif (
                    time.time() - stable_since
                    >= RESULT_STABLE_SECONDS
                ):

                    break

                time.sleep(
                    RESULT_POLL_SECONDS
                )

                continue

            if latest_links:

                # Links disappeared while stabilising - use last good list.
                break

            if is_no_claim_message_visible(
                driver,
                body
            ):

                return (
                    "NO_CLAIM",
                    []
                )

        except Exception:

            pass

        if body_has_input_error(
            body
        ):

            raise Exception(
                "UHC rejected the entered search "
                "information (invalid member / date)."
            )

        # ====================================================
        # MEMBER-NUMBER BUTTON (only when no claim link is shown)
        # ====================================================
        #
        # If the page shows a member-number button, click it - it opens
        # the claim screen, and the claim link is then clicked as usual.
        # No button on the page -> nothing happens, flow continues.

        now = time.time()

        if (
            member_clicks < MEMBER_BUTTON_MAX_CLICKS
            and now - member_clicked_at
            >= MEMBER_BUTTON_RETRY_SECONDS
        ):

            try:

                if click_member_number_button(
                    driver
                ):

                    member_clicks += 1
                    member_clicked_at = time.time()
                    attempt_start = member_clicked_at

                    print(
                        "Member number button found and clicked "
                        "- waiting for the claim screen..."
                    )

                    mark_progress()

                    continue

            except Exception:

                pass

        # ====================================================
        # NOTHING USABLE ON SCREEN YET
        # ====================================================

        now = time.time()

        # After an F5 the search form may be empty / results gone:
        # enter the claim search again.
        if (
            resubmit_pending
            and search_args
            and now - refreshed_at
            >= RESUBMIT_AFTER_REFRESH_SECONDS
        ):

            resubmit_pending = False

            try:

                print(
                    "[AUTO-REFRESH] Results not restored after "
                    "F5 -> entering the claim search again..."
                )

                recover_claim_search(
                    driver,
                    search_args
                )

            except Exception as exc:

                print(
                    f"[AUTO-REFRESH] Could not re-run the "
                    f"search: {exc}"
                )

            attempt_start = time.time()

            continue

        try:

            error_page = is_chrome_error_page(
                driver
            )

        except Exception:

            error_page = True

        portal_error = (
            not error_page
            and is_transient_portal_error(
                driver,
                body
            )
        )

        stuck = (
            now - attempt_start
            >= STUCK_REFRESH_SECONDS
        )

        if error_page or portal_error or stuck:

            if refreshes >= MAX_PAGE_REFRESHES:

                print(
                    "[AUTO-REFRESH] Results still missing "
                    f"after {MAX_PAGE_REFRESHES} refreshes."
                )

                break

            refreshes += 1

            if error_page:

                reason = "Chrome error page"

            elif portal_error:

                reason = "UHC error message"

            else:

                reason = (
                    f"no results for "
                    f"{STUCK_REFRESH_SECONDS}s"
                )

            # Claims link first (only when the search can be re-entered
            # afterwards); F5 when the link cannot be found.
            used_claims_link = refresh_page(
                driver,
                f"Claim results: {reason} "
                f"(F5 {refreshes}/{MAX_PAGE_REFRESHES})",
                claims_first=bool(search_args)
            )

            refreshed_at = time.time()
            attempt_start = refreshed_at
            resubmit_pending = True

            member_clicks = 0
            member_clicked_at = 0.0

            if used_claims_link:

                # The Claims link always opens a BLANK search form,
                # so enter the search again right away.
                refreshed_at -= RESUBMIT_AFTER_REFRESH_SECONDS

            continue

        time.sleep(1)

    if latest_links:

        print(
            f"Claim results found: "
            f"{len(latest_links)}"
        )

        for number, item in enumerate(
            latest_links,
            start=1
        ):

            print(
                f"  Result {number}: "
                f"{item.get('_claim_number', '')} | "
                f"{item.get('_result_type', 'Other')} | "
                f"{item.get('Status', item.get('claimStatus', ''))}"
            )

        mark_progress()

        return (
            "CLAIM_FOUND",
            latest_links
        )

    return (
        "TIMEOUT",
        []
    )


# ============================================================
# FAST PATH FOR RESULT #2, #3 ...
# ============================================================
#
# Old flow for every extra result:
#     Claims menu -> type the search again -> wait -> click result
# New flow tries browser "Back" first (results list is still there).
# If the list is not back within BACK_TO_RESULTS_WAIT seconds the old
# flow is used - nothing is lost.
# ============================================================

def go_back_to_results(
    driver,
    original
):

    """
    Back to the results list of the SAME search, so result #2, #3 ...
    can be opened without finding the claims from the beginning.

      1. Click <a href="/results/..." >Claims search results</a>
      2. Browser Back (fallback)
      3. None -> the caller re-runs the claim search (old behaviour)
    """

    expected = original.get(
        "_total_results"
    ) or 1

    def wait_for_list():

        end_time = (
            time.time()
            + BACK_TO_RESULTS_WAIT
        )

        member_clicks = 0
        member_clicked_at = 0.0

        while time.time() < end_time:

            try:

                links = get_all_claim_result_links(
                    driver
                )

                if len(links) >= expected:

                    picked = pick_refreshed_result(
                        links,
                        original
                    )

                    if picked is not None:

                        return picked

                elif (
                    not links
                    and member_clicks < MEMBER_BUTTON_MAX_CLICKS
                    and time.time() - member_clicked_at
                    >= MEMBER_BUTTON_RETRY_SECONDS
                ):

                    # Member-number button shown first -> click it to
                    # reach the claim screen again.
                    if click_member_number_button(
                        driver
                    ):

                        member_clicks += 1
                        member_clicked_at = time.time()

                        print(
                            "Member number button clicked "
                            "- waiting for the claim screen..."
                        )

            except Exception:

                pass

            time.sleep(
                RESULT_POLL_SECONDS
            )

        return None

    # --------------------------------------------------------
    # 1. "Claims search results" LINK
    # --------------------------------------------------------

    if click_claims_search_results_link(
        driver
    ):

        print(
            "Clicked 'Claims search results' link."
        )

        picked = wait_for_list()

        if picked is None:

            # We are on /results/<token>, so F5 reloads the SAME
            # results list - no need to search again.
            refresh_page(
                driver,
                "Results list did not load after the "
                "'Claims search results' link"
            )

            picked = wait_for_list()

        if picked is not None:

            print(
                "Back to results list "
                "(no re-search needed)."
            )

            return picked

        return None

    print(
        "'Claims search results' link not found - "
        "using browser Back."
    )

    # --------------------------------------------------------
    # 2. BROWSER BACK
    # --------------------------------------------------------

    try:

        driver.back()

    except TimeoutException:

        stop_page_loading(
            driver
        )

    except Exception:

        return None

    picked = wait_for_list()

    if picked is not None:

        print(
            "Back to results list "
            "(no re-search needed)."
        )

    return picked


# ============================================================
# CLICK CLAIM RESULT
# ============================================================

def find_result_link_element(
    elements,
    claim_info
):

    """
    Finds the exact link of ONE result in the current results list.

    1. Same position (+ same href).
    2. n-th occurrence of the same href.
    3. n-th occurrence of the same claim number.

    Two results with the same href / claim number are therefore never
    confused - each is opened by its own position.
    """

    target_href = claim_info.get(
        "_href",
        ""
    )

    target_claim = claim_info.get(
        "_claim_number",
        ""
    )

    position = claim_info.get(
        "_position"
    )

    def href_of(element):

        try:

            return excel_value(
                element.get_attribute("href")
            )

        except Exception:

            return ""

    def claim_of(element):

        try:

            text = excel_value(
                element.text
            )

            return (
                extract_claim_number_from_text(
                    text
                )
                or text
            )

        except Exception:

            return ""

    # 1. Position (+ href check).
    if (
        isinstance(position, int)
        and 0 <= position < len(elements)
    ):

        candidate = elements[position]

        if (
            not target_href
            or href_of(candidate) == target_href
        ):

            return candidate

    # 2. n-th occurrence of same href.
    if target_href:

        same_href = [
            element
            for element in elements
            if href_of(element) == target_href
        ]

        if same_href:

            occurrence = claim_info.get(
                "_href_occurrence",
                0
            ) or 0

            return same_href[
                min(
                    occurrence,
                    len(same_href) - 1
                )
            ]

    # 3. n-th occurrence of same claim number.
    if target_claim:

        same_claim = [
            element
            for element in elements
            if claim_of(element) == target_claim
        ]

        if same_claim:

            occurrence = claim_info.get(
                "_claim_occurrence",
                0
            ) or 0

            return same_claim[
                min(
                    occurrence,
                    len(same_claim) - 1
                )
            ]

    return None


def claim_detail_is_loaded(driver):

    numbers = driver.find_elements(
        By.CSS_SELECTOR,
        '[data-testid="cs-claim-number"]'
    )

    for element in numbers:

        try:

            if element.is_displayed():

                print(
                    "Claim detail page loaded."
                )

                return True

        except Exception:

            continue

    cells = [
        value
        for value, _ in get_detail_cells(
            driver
        )
        if value
    ]

    if len(cells) >= 2:

        print(
            "Claim detail row content detected."
        )

        return True

    return False


def click_claim_result_by_href(
    driver,
    target_href,
    target_claim_number="",
    claim_info=None
):

    claim_info = dict(
        claim_info or {}
    )

    claim_info.setdefault(
        "_href",
        target_href
    )

    claim_info.setdefault(
        "_claim_number",
        target_claim_number
    )

    print(
        f"Opening result: "
        f"{target_claim_number or target_href}"
        + (
            f" (position "
            f"{claim_info.get('_position') + 1})"
            if isinstance(
                claim_info.get("_position"),
                int
            )
            else ""
        )
    )

    start = time.time()

    while (
        time.time() - start
        < RESULT_WAIT
    ):

        try:

            links = get_visible_result_link_elements(
                driver
            )

            link = find_result_link_element(
                links,
                claim_info
            )

            if link is not None:

                try:

                    driver.execute_script(
                        """
                        arguments[0].scrollIntoView({
                            block:'center',
                            inline:'center'
                        });
                        """,
                        link
                    )

                    time.sleep(
                        SHORT_WAIT
                    )

                    try:

                        link.click()

                    except TimeoutException:

                        # Page load hung after the click - stop it and
                        # let the detail wait below press F5 if needed.
                        stop_page_loading(
                            driver
                        )

                    except Exception:

                        driver.execute_script(
                            "arguments[0].click();",
                            link
                        )

                    print(
                        f"Claim {target_claim_number} "
                        f"clicked successfully."
                    )

                    # Waits for the detail page, but presses F5 when it
                    # is stuck / Chrome shows an error page.
                    if wait_with_refresh(
                        driver,
                        lambda: claim_detail_is_loaded(
                            driver
                        ),
                        "Claim detail page"
                    ):

                        mark_progress()

                        return True

                    raise Exception(
                        f"Claim detail page did not load "
                        f"for {target_claim_number}"
                    )

                except StaleElementReferenceException:

                    continue

            time.sleep(1)

        except Exception as exc:

            if (
                "detail page did not load"
                in str(exc).lower()
            ):

                raise

            time.sleep(1)

    raise Exception(
        f"Claim result not found: "
        f"{target_claim_number}"
    )


# ============================================================
# DETAIL VALUE HELPERS
# ============================================================

DETAIL_CELLS_JS = """
return Array.from(
    document.querySelectorAll('td[data-testid="row-content"]')
).filter(function (el) {
    return el.getClientRects().length > 0
        && window.getComputedStyle(el).visibility !== 'hidden';
}).map(function (el) {
    var tr = el.closest('tr');
    return [
        (el.innerText || '').trim(),
        tr ? (tr.innerText || '').trim() : ''
    ];
});
"""


def get_detail_cells(driver):

    """
    Returns [(cell_text, row_text), ...] for every visible detail cell.

    One JavaScript call replaces hundreds of separate Selenium calls
    (is_displayed / text / find ancestor per cell) - this is the main
    speed-up for claim detail extraction.
    """

    try:

        rows = driver.execute_script(
            DETAIL_CELLS_JS
        )

        return [
            (
                excel_value(cell),
                excel_value(context)
            )
            for cell, context in (rows or [])
        ]

    except Exception:

        pass

    # Fallback: slow element-by-element read.
    result = []

    try:

        elements = driver.find_elements(
            By.CSS_SELECTOR,
            'td[data-testid="row-content"]'
        )

    except Exception:

        return result

    for element in elements:

        try:

            if not element.is_displayed():
                continue

            result.append(
                (
                    excel_value(element.text),
                    get_detail_row_context(element)
                )
            )

        except Exception:

            continue

    return result


def get_detail_row_context(
    element
):

    try:

        row = element.find_element(
            By.XPATH,
            "./ancestor::tr[1]"
        )

        return excel_value(
            row.text
        )

    except Exception:

        return ""


# ============================================================
# PATIENT ACCOUNT CANDIDATE
# ============================================================

def is_patient_account_candidate(
    value,
    claim_number="",
    member_id=""
):

    value = excel_value(
        value
    )

    if not value:
        return False

    if (
        is_date_value(value)
        or
        is_money_value(value)
    ):

        return False

    normalized = re.sub(
        r"[^A-Za-z0-9]",
        "",
        value
    )

    if normalized.lower() in {
        normalize_text(claim_number),
        normalize_text(member_id),
        "checknumber",
        "checkno",
        "check",
        "date",
        "amount"
    }:

        return False

    return bool(
        re.fullmatch(
            r"[A-Za-z0-9][A-Za-z0-9\-_]{7,}",
            value
        )
    )


# ============================================================
# EXTRACT MANDATORY DETAIL FIELDS
# ============================================================

def extract_mandatory_detail_fields(
    driver,
    claim_number="",
    member_id=""
):

    patient_account = ""
    billed_amount = ""

    all_values = []

    for value, context in get_detail_cells(
        driver
    ):

        try:

            if not value:
                continue

            all_values.append(
                (
                    value,
                    context
                )
            )

            context_lower = context.lower()

            # ====================================================
            # PATIENT ACCOUNT
            # ====================================================

            if not patient_account:

                if any(
                    label in context_lower
                    for label in [
                        "patient account",
                        "account number",
                        "account #"
                    ]
                ):

                    candidate = value

                    if is_patient_account_candidate(
                        candidate,
                        claim_number,
                        member_id
                    ):

                        patient_account = candidate

            # ====================================================
            # BILLED AMOUNT
            # ====================================================

            if not billed_amount:

                if any(
                    label in context_lower
                    for label in [
                        "billed amount",
                        "total billed",
                        "billed"
                    ]
                ):

                    if is_money_value(
                        value
                    ):

                        billed_amount = value

        except Exception:

            continue

    # ========================================================
    # FALLBACK PATIENT ACCOUNT
    # ========================================================

    if not patient_account:

        for value, _ in all_values:

            if is_patient_account_candidate(
                value,
                claim_number,
                member_id
            ):

                patient_account = value

                break

    # ========================================================
    # FALLBACK BILLED AMOUNT
    # ========================================================

    if not billed_amount:

        for value, context in all_values:

            if is_money_value(
                value
            ):

                context_lower = context.lower()

                if (
                    "paid" not in context_lower
                    and
                    "check" not in context_lower
                ):

                    billed_amount = value

                    break

    # ========================================================
    # FINAL MONEY FALLBACK
    # ========================================================

    if not billed_amount:

        for value, _ in all_values:

            if is_money_value(
                value
            ):

                billed_amount = value

                break

    return (
        patient_account,
        billed_amount,
        all_values
    )


# ============================================================
# RESULT DATA FROM HREF
# ============================================================

def extract_result_data_from_href(
    claim_info
):

    status = (
        excel_value(
            claim_info.get("claimStatus")
        )
        or
        excel_value(
            claim_info.get("Status")
        )
    )

    if status.lower() == "denied":

        status_output = "Denial"

    elif status.lower() == "finalized":

        status_output = "Finalized"

    else:

        status_output = status

    return {

        "UHC Claim Number":
            (
                excel_value(
                    claim_info.get(
                        "actualClaimNumber"
                    )
                )
                or
                excel_value(
                    claim_info.get(
                        "claimNumber"
                    )
                )
                or
                excel_value(
                    claim_info.get(
                        "_claim_number"
                    )
                )
            ),

        "Claim Status":
            status_output,

        "StatusDefinitions":
            status_output,

        "Processed Date":
            excel_value(
                claim_info.get(
                    "processedDate"
                )
            ),

        "Patient Name":
            excel_value(
                claim_info.get(
                    "patientName"
                )
            ),

        "From DOS":
            (
                excel_value(
                    claim_info.get(
                        "firstServiceDate"
                    )
                )
                or
                excel_value(
                    claim_info.get(
                        "fromDos"
                    )
                )
            ),

        "To DOS":
            (
                excel_value(
                    claim_info.get(
                        "lastServiceDate"
                    )
                )
                or
                excel_value(
                    claim_info.get(
                        "toDos"
                    )
                )
            ),

        "Paid Amount":
            (
                excel_value(
                    claim_info.get(
                        "totalPaidAmount"
                    )
                )
                or
                excel_value(
                    claim_info.get(
                        "totalPaid"
                    )
                )
            ),

        "UHC Member ID":
            (
                excel_value(
                    claim_info.get(
                        "memberId"
                    )
                )
                or
                excel_value(
                    claim_info.get(
                        "subscriberId"
                    )
                )
            ),

        "Patient Account Number":
            excel_value(
                claim_info.get(
                    "patientAccountNumber"
                )
            ),

        "Billed Amount":
            excel_value(
                claim_info.get(
                    "totalBilledAmount"
                )
            ),

        "Bot Status": "",

        "Bot Error": ""
    }


# ============================================================
# EXTRACT CLAIM DETAILS
# ============================================================

def extract_claim_details(
    driver,
    claim_info=None
):

    print()
    print(
        "Extracting claim details..."
    )

    claim_info = (
        claim_info
        or {}
    )

    data = extract_result_data_from_href(
        claim_info
    )

    # Make sure every OUTPUT column exists.
    for column in OUTPUT_COLUMNS:

        data.setdefault(
            column,
            ""
        )

    claim_number = data.get(
        "UHC Claim Number",
        ""
    )

    member_id = data.get(
        "UHC Member ID",
        ""
    )

    body = get_body_text(
        driver
    )

    # ========================================================
    # CLAIM STATUS FALLBACK
    # ========================================================

    if not data["Claim Status"]:

        data["Claim Status"] = determine_status(
            body
        )

    if (
        data["Claim Status"]
        .lower()
        == "denied"
    ):

        data["Claim Status"] = "Denial"

    data["StatusDefinitions"] = (
        data["Claim Status"]
    )

    # ========================================================
    # PROCESSED DATE
    # ========================================================

    if not data["Processed Date"]:

        for pattern in [

            r"PROCESSED DATE\s*[:\-]?\s*"
            r"(\d{1,2}/\d{1,2}/\d{4})",

            r"Processed\s*[:\-]?\s*"
            r"(\d{1,2}/\d{1,2}/\d{4})"
        ]:

            match = re.search(
                pattern,
                body,
                re.IGNORECASE
            )

            if match:

                data["Processed Date"] = (
                    match.group(1)
                )

                break

    # ========================================================
    # MANDATORY FIELDS
    # ========================================================

    # The detail table can still be rendering when the page first looks
    # "loaded". Re-read a few times; press F5 once before giving up.
    patient_account = ""
    billed_amount = ""
    all_values = []

    for attempt in range(1, 5):

        patient_account, billed_amount, all_values = (
            extract_mandatory_detail_fields(
                driver,
                claim_number,
                member_id
            )
        )

        if patient_account and billed_amount:

            break

        if attempt == 3:

            refresh_page(
                driver,
                "Claim detail data incomplete"
            )

            wait_with_refresh(
                driver,
                lambda: len(
                    get_detail_cells(driver)
                ) >= 2,
                "Claim detail data",
                max_refreshes=1
            )

        elif attempt < 3:

            print(
                f"Claim detail still loading "
                f"(attempt {attempt}/3)..."
            )

            time.sleep(
                3
            )

    if attempt > 1:

        body = get_body_text(
            driver
        )

    if patient_account:

        data[
            "Patient Account Number"
        ] = patient_account

    if billed_amount:

        data[
            "Billed Amount"
        ] = billed_amount

    print()
    print(
        "MANDATORY DETAIL FIELDS:"
    )

    print(
        "Patient Account Number: "
        f"{data.get('Patient Account Number', '')}"
    )

    print(
        "Billed Amount: "
        f"{data.get('Billed Amount', '')}"
    )

    if not data[
        "Patient Account Number"
    ]:

        raise Exception(
            "Mandatory field missing: "
            "Patient Account Number"
        )

    if not data[
        "Billed Amount"
    ]:

        raise Exception(
            "Mandatory field missing: "
            "Billed Amount"
        )

    # ========================================================
    # PAYMENT / CHECK FIELDS
    # ========================================================

    detail_values = [
        value
        for value, _
        in all_values
    ]

    check_date = ""

    candidate_check_numbers = []

    candidate_amounts = []

    for value in detail_values:

        if is_date_value(
            value
        ):

            if not check_date:

                check_date = value

            continue

        if is_money_value(
            value
        ):

            candidate_amounts.append(
                value
            )

            continue

        if is_valid_check_number(
            value
        ):

            candidate_check_numbers.append(
                value
            )

    if check_date:

        data[
            "Check Date"
        ] = check_date

    # ========================================================
    # LABELLED CHECK NUMBER / CHECK AMOUNT FIRST
    #
    # A cell whose own row says "Check number" / "Payment amount" ...
    # is trusted before the "first ID-looking value" guess below
    # (which could pick up a patient account number).
    # ========================================================

    for value, context in all_values:

        context_lower = context.lower()

        if (
            not data.get("UHC Check Number")
            and re.search(
                r"(check|payment|eft)\s*(number|#|no)",
                context_lower
            )
            and is_labeled_check_number(
                value
            )
        ):

            data[
                "UHC Check Number"
            ] = value

            data[
                "_check_source"
            ] = "row-label"

        if (
            not data.get("Check Amount")
            and re.search(
                r"(check|payment|eft)\s*amount",
                context_lower
            )
            and is_money_value(
                value
            )
        ):

            data[
                "Check Amount"
            ] = value

            data[
                "_amount_source"
            ] = "row-label"

    # ========================================================
    # CHECK AMOUNT
    # ========================================================

    if (
        not data.get(
            "Check Amount"
        )
        and candidate_amounts
    ):

        if len(
            candidate_amounts
        ) > 1:

            data[
                "Check Amount"
            ] = candidate_amounts[-1]

        elif data.get(
            "Paid Amount"
        ):

            data[
                "Check Amount"
            ] = data[
                "Paid Amount"
            ]

    # ========================================================
    # TOTAL PAID
    # ========================================================

    if not data.get(
        "Total Paid"
    ):

        data[
            "Total Paid"
        ] = data.get(
            "Paid Amount",
            ""
        )

    # ========================================================
    # CHECK NUMBER
    # ========================================================

    if not data.get(
        "UHC Check Number"
    ):

        for candidate in candidate_check_numbers:

            candidate = excel_value(
                candidate
            )

            if not candidate:
                continue

            if (
                candidate.strip().lower()
                == "provider"
            ):

                continue

            if is_valid_check_number(
                candidate
            ):

                data[
                    "UHC Check Number"
                ] = candidate

                break

    # ========================================================
    # BODY CHECK NUMBER FALLBACK
    # ========================================================

    if not data.get(
        "UHC Check Number"
    ):

        data[
            "UHC Check Number"
        ] = find_check_number_from_body(
            body
        )

    # ========================================================
    # CHECK AMOUNT BODY FALLBACK
    # ========================================================

    if not data.get(
        "Check Amount"
    ):

        data[
            "Check Amount"
        ] = find_check_amount_from_body(
            body
        )

    if not data.get(
        "Total Paid"
    ):

        data[
            "Total Paid"
        ] = data.get(
            "Check Amount",
            ""
        )

    # ========================================================
    # REMARK CODE
    # ========================================================

    data[
        "Remark Code"
    ] = first_visible_text(
        driver,
        [
            '[data-testid="expanded-row-remark-codes-text"]',
            '[data-testid*="remark-codes"]',
            '[data-testid*="remark"]',
            '[data-testid*="Remark"]'
        ]
    )

    # ========================================================
    # CARC
    # ========================================================

    data[
        "CARC"
    ] = first_visible_text(
        driver,
        [
            '[data-testid="expanded-row-carc-codes-text"]',
            '[data-testid*="carc-codes"]',
            '[data-testid*="carc"]',
            '[data-testid*="CARC"]'
        ]
    )

    # ========================================================
    # INVALID CHECK NUMBER PROTECTION
    # ========================================================

    if is_date_value(
        data["UHC Check Number"]
    ):

        data[
            "UHC Check Number"
        ] = ""

    # (A value the page itself labels "Check number" is kept even when it
    #  is all digits, e.g. 1001632769.)
    if (
        is_money_value(
            data["UHC Check Number"]
        )
        and data.get("_check_source") != "row-label"
    ):

        data[
            "UHC Check Number"
        ] = ""

    if (
        data.get(
            "UHC Check Number",
            ""
        ).strip().lower()
        == "provider"
    ):

        data[
            "UHC Check Number"
        ] = ""

    # ========================================================
    # AR NOTE FIELDS (CPT, dates, patient responsibility ...)
    # ========================================================

    try:

        extract_ar_fields(
            driver,
            data,
            body,
            claim_info
        )

    except Exception as exc:

        print(
            f"[AR NOTES] Field extraction warning: {exc}"
        )

    # ========================================================
    # PRINT EXTRACTION
    # ========================================================

    print()
    print(
        "CLAIM DETAIL EXTRACTION:"
    )

    for key, value in data.items():

        print(
            f"{key}: {value}"
        )

    return data


# ============================================================
# FIRST VISIBLE TEXT
# ============================================================

def first_visible_text(
    driver,
    selectors
):

    for selector in selectors:

        try:

            elements = driver.find_elements(
                By.CSS_SELECTOR,
                selector
            )

            for element in elements:

                try:

                    if (
                        element.is_displayed()
                        and element.text.strip()
                    ):

                        return element.text.strip()

                except Exception:

                    continue

        except Exception:

            continue

    return ""


# ============================================================
# DATE VALUE
# ============================================================

def is_date_value(
    value
):

    value = excel_value(
        value
    )

    if not value:
        return False

    patterns = [

        r"^\d{1,2}/\d{1,2}/\d{4}$",

        r"^\d{2}-\d{2}-\d{4}$",

        r"^\d{4}-\d{2}-\d{2}$",

        r"^\d{1,2}/\d{1,2}/\d{2}$"
    ]

    return any(
        re.fullmatch(
            pattern,
            value.strip()
        )
        for pattern in patterns
    )


# ============================================================
# MONEY VALUE
# ============================================================

def is_money_value(
    value
):

    value = excel_value(
        value
    )

    if not value:
        return False

    return bool(
        re.fullmatch(
            r"-?\$?\s*[\d,]+(?:\.\d{2})?",
            value.strip()
        )
    )


# ============================================================
# CHECK NUMBER VALIDATION
# ============================================================

def is_valid_check_number(
    value
):

    value = excel_value(
        value
    )

    if not value:
        return False

    excluded_values = {
        "provider",
        "check",
        "check number",
        "check no",
        "check #",
        "payment",
        "payment number",
        "payment no",
        "payment #",
        "eft",
        "electronic",
        "electronic*",
        "date",
        "amount",
        "check date",
        "check amount",
        "payment amount",
        "not available",
        "n/a",
        "na"
    }

    if (
        value.strip().lower()
        in excluded_values
    ):

        return False

    if is_date_value(
        value
    ):

        return False

    if is_money_value(
        value
    ):

        return False

    normalized = re.sub(
        r"\s+",
        "",
        value
    )

    if len(
        normalized
    ) < 10:

        return False

    if not re.search(
        r"\d",
        normalized
    ):

        return False

    if not re.fullmatch(
        r"[A-Za-z0-9][A-Za-z0-9\-_\/]{9,}",
        normalized
    ):

        return False

    return True


# ============================================================
# FIND CHECK NUMBER FROM BODY
# ============================================================

def find_check_number_from_body(
    body
):

    if not body:
        return ""

    patterns = [

        r"CHECK\s*(?:NUMBER|#|NO\.?)"
        r"\s*[:\-]?\s*"
        r"([A-Z0-9][A-Z0-9\-_\/]{9,})",

        r"PAYMENT\s*(?:NUMBER|#|NO\.?)"
        r"\s*[:\-]?\s*"
        r"([A-Z0-9][A-Z0-9\-_\/]{9,})",

        r"EFT\s*(?:NUMBER|#|NO\.?)"
        r"\s*[:\-]?\s*"
        r"([A-Z0-9][A-Z0-9\-_\/]{9,})"
    ]

    for pattern in patterns:

        matches = re.findall(
            pattern,
            body,
            re.IGNORECASE
        )

        for match in matches:

            candidate = excel_value(
                match
            )

            if is_valid_check_number(
                candidate
            ):

                return candidate

    return ""


# ============================================================
# FIND CHECK AMOUNT FROM BODY
# ============================================================

def find_check_amount_from_body(
    body
):

    if not body:
        return ""

    patterns = [

        r"CHECK\s*AMOUNT"
        r"\s*[:\-]?\s*"
        r"(\$[\d,]+\.\d{2})",

        r"PAYMENT\s*AMOUNT"
        r"\s*[:\-]?\s*"
        r"(\$[\d,]+\.\d{2})",

        r"EFT\s*AMOUNT"
        r"\s*[:\-]?\s*"
        r"(\$[\d,]+\.\d{2})"
    ]

    for pattern in patterns:

        match = re.search(
            pattern,
            body,
            re.IGNORECASE
        )

        if match:

            return match.group(1)

    return ""


# ============================================================
# AR NOTES
# ============================================================
#
# Paid claim format (same wording as the sample you gave):
#
#   DOS: 06/16/2026. Checked UHC portal and confirmed claim paid.
#   Claim received on 07/14/2026 and payment issued on 07/20/2026 for
#   total paid amount of $122.24. CPT 90791 paid $122.24. Patient
#   responsibility: (Copay : $0.00, Coinsurance : $0.00, Deductible :
#   $0.00). Paid under check amount $975.17. Check #: 1001632769.
#   Cash date: no date. Claim #: 3855182176.
#
# Anything the portal page did not give us is written as "N/A" so a
# missing value is visible - it is never guessed.
# ============================================================

RECEIVED_LABELS = (
    r"claim\s+received(?:\s+date)?"
    r"|received\s+date"
    r"|date\s+received"
    r"|receipt\s+date"
    r"|received"
)

PAYMENT_DATE_LABELS = (
    r"payment\s+date"
    r"|check\s+date"
    r"|eft\s+date"
    r"|paid\s+date"
    r"|date\s+paid"
    r"|issue(?:d)?\s+date"
    r"|payment\s+issued"
)

CASH_DATE_LABELS = (
    r"(?:check\s+)?cash(?:ed)?\s+date"
    r"|date\s+cashed"
    r"|check\s+cashed"
)

RECEIVED_KEYS = (
    "receivedDate",
    "claimReceivedDate",
    "dateReceived",
    "receiptDate",
    "claimReceived"
)

DATE_TOKEN = r"(\d{1,2}/\d{1,2}/\d{2,4})"
MONEY_TOKEN = r"(-?\$?\s*[\d,]+\.\d{2})"

CPT_CELL = re.compile(
    r"^\s*((?:\d{5}|[A-Za-z]\d{4}))(?!\d)"
)

CPT_ONLY_CELL = re.compile(
    r"^\s*((?:\d{5}|[A-Za-z]\d{4}))\s*$"
)

PAGE_TABLES_JS = """
return Array.from(document.querySelectorAll('table')).map(function (t) {
    function clean(c) {
        return (c.innerText || '').replace(/\\s+/g, ' ').trim();
    }
    return {
        head: Array.from(t.querySelectorAll('thead th')).map(clean),
        rows: Array.from(t.querySelectorAll('tr')).map(function (tr) {
            return Array.from(tr.children).map(clean);
        })
    };
});
"""


def money_to_float(value):

    value = excel_value(
        value
    )

    if not value:
        return None

    negative = (
        value.startswith("-")
        or (
            value.startswith("(")
            and value.endswith(")")
        )
    )

    cleaned = re.sub(
        r"[^0-9.]",
        "",
        value
    )

    if not cleaned or cleaned == ".":
        return None

    try:

        number = float(
            cleaned
        )

    except ValueError:

        return None

    return -number if negative else number


def format_money(value):

    number = money_to_float(
        value
    )

    if number is None:
        return ""

    if number < 0:

        return f"-${abs(number):,.2f}"

    return f"${number:,.2f}"


def format_date_us(value):

    """Any common date format -> MM/DD/YYYY. Unknown text is kept."""

    value = excel_value(
        value
    )

    if not value:
        return ""

    if re.match(
        r"^\d{4}-\d{2}-\d{2}",
        value
    ):

        value = value[:10]

    for pattern in (
        "%Y-%m-%d",
        "%m/%d/%Y",
        "%m/%d/%y",
        "%m-%d-%Y",
        "%Y/%m/%d"
    ):

        try:

            return datetime.strptime(
                value,
                pattern
            ).strftime(
                "%m/%d/%Y"
            )

        except ValueError:

            continue

    return value


def first_present(info, keys):

    for key in keys:

        value = excel_value(
            (info or {}).get(key)
        )

        if value:

            return value

    return ""


def find_labeled_date(body, label_regex):

    if not body:
        return ""

    match = re.search(
        rf"(?:{label_regex})\s*[:\-]?\s*{DATE_TOKEN}",
        body,
        re.IGNORECASE
    )

    return (
        format_date_us(match.group(1))
        if match
        else ""
    )


def find_labeled_money(body, label_regex):

    if not body:
        return ""

    match = re.search(
        rf"(?:{label_regex})\s*[:\-]?\s*{MONEY_TOKEN}",
        body,
        re.IGNORECASE
    )

    return (
        format_money(match.group(1))
        if match
        else ""
    )


def get_page_tables(driver):

    try:

        return driver.execute_script(
            PAGE_TABLES_JS
        ) or []

    except Exception:

        return []


def header_index(headers, keys, exclude=()):

    for position, header in enumerate(
        headers
    ):

        if (
            any(key in header for key in keys)
            and not any(
                word in header
                for word in exclude
            )
        ):

            return position

    return None


def parse_service_lines(tables):

    """
    Finds the service-line table and returns
    [{cpt, paid, copay, coinsurance, deductible}, ...]

    Columns are located by their HEADER TEXT, so it does not depend on
    column order.
    """

    for table in tables or []:

        rows = table.get("rows") or []

        head = [
            excel_value(cell).lower()
            for cell in (table.get("head") or [])
        ]

        body_rows = rows

        if not head and rows:

            head = [
                excel_value(cell).lower()
                for cell in rows[0]
            ]

            body_rows = rows[1:]

        cpt_col = header_index(
            head,
            (
                "procedure",
                "cpt",
                "hcpcs",
                "service code",
                "proc code"
            ),
            exclude=(
                "remark",
                "carc",
                "reason",
                "adjust",
                "denial"
            )
        )

        if cpt_col is None:
            continue

        paid_col = header_index(
            head,
            ("paid",),
            exclude=(
                "patient",
                "date",
                "not paid",
                "unpaid"
            )
        )

        copay_col = header_index(
            head,
            ("copay",)
        )

        coins_col = header_index(
            head,
            (
                "coinsurance",
                "co-insurance",
                "coins"
            )
        )

        deductible_col = header_index(
            head,
            ("deductible",)
        )

        lines = []

        for cells in body_rows:

            cells = [
                excel_value(cell)
                for cell in cells
            ]

            if not cells:
                continue

            if [c.lower() for c in cells] == head:
                continue

            # A leading expand/collapse cell shifts every column.
            shift = max(
                0,
                len(cells) - len(head)
            )

            def cell_at(column):

                if column is None:
                    return ""

                position = column + shift

                if 0 <= position < len(cells):

                    return cells[position]

                return ""

            cpt_text = cell_at(
                cpt_col
            )

            match = (
                CPT_CELL.match(cpt_text)
                if len(cpt_text) <= 80
                else None
            )

            if not match:
                continue

            def money_cell(column):

                text = cell_at(
                    column
                )

                return (
                    format_money(text)
                    if is_money_value(text)
                    else ""
                )

            lines.append({

                "cpt":
                    match.group(1).upper(),

                "paid":
                    money_cell(paid_col),

                "copay":
                    money_cell(copay_col),

                "coinsurance":
                    money_cell(coins_col),

                "deductible":
                    money_cell(deductible_col)
            })

        if lines:

            return lines

    # ------------------------------------------------------------
    # FALLBACK: no recognisable header -> CPT codes only.
    # ------------------------------------------------------------

    for table in tables or []:

        lines = []

        for cells in table.get("rows") or []:

            for cell in cells:

                match = CPT_ONLY_CELL.match(
                    excel_value(cell)
                )

                if match:

                    lines.append({
                        "cpt": match.group(1).upper(),
                        "paid": "",
                        "copay": "",
                        "coinsurance": "",
                        "deductible": ""
                    })

                    break

        if lines:

            return lines

    return []


def sum_line_field(lines, key):

    values = [
        money_to_float(line.get(key))
        for line in lines
        if line.get(key)
    ]

    values = [
        value
        for value in values
        if value is not None
    ]

    return (
        format_money(sum(values))
        if values
        else ""
    )


CHECK_NUMBER_HEADERS = (
    "check number",
    "check no",
    "check #",
    "payment number",
    "payment no",
    "payment #",
    "eft number",
    "eft trace",
    "check/eft number",
    "check / eft number",
    "trace number"
)

CHECK_AMOUNT_HEADERS = (
    "check amount",
    "payment amount",
    "eft amount",
    "check/eft amount",
    "check / eft amount"
)

PAYMENT_DATE_HEADERS = (
    "payment date",
    "check date",
    "eft date",
    "paid date",
    "issue date"
)


def is_labeled_check_number(value):

    """
    For values the PAGE ITSELF labels as a check / payment / EFT number.

    is_valid_check_number() rejects all-digit values (it treats them as
    money) which is right for a blind guess, but a labelled all-digit
    number such as 1001632769 IS a check number.
    """

    value = excel_value(
        value
    ).strip()

    if not value or is_date_value(value):

        return False

    if is_valid_check_number(
        value
    ):

        return True

    if "$" in value or "." in value:

        return False

    return bool(
        re.fullmatch(
            r"\d{6,20}",
            value
        )
    )


def find_labeled_check_number(body):

    if not body:
        return ""

    for match in re.finditer(
        r"(?:check|payment|eft)\s*(?:number|#|no\.?)"
        r"\s*[:\-]?\s*([A-Za-z0-9][A-Za-z0-9\-_/]{5,})",
        body,
        re.IGNORECASE
    ):

        if is_labeled_check_number(
            match.group(1)
        ):

            return match.group(1)

    return ""


def parse_payment_table(tables):

    """
    Payment info from a table by its HEADER text:
    check number, check amount, payment date, cash date.
    """

    result = {
        "check_number": "",
        "check_amount": "",
        "payment_date": "",
        "cash_date": ""
    }

    for table in tables or []:

        rows = table.get("rows") or []

        head = [
            excel_value(cell).lower()
            for cell in (table.get("head") or [])
        ]

        body_rows = rows

        if not head and rows:

            head = [
                excel_value(cell).lower()
                for cell in rows[0]
            ]

            body_rows = rows[1:]

        if not head:
            continue

        number_col = header_index(
            head,
            CHECK_NUMBER_HEADERS
        )

        amount_col = header_index(
            head,
            CHECK_AMOUNT_HEADERS
        )

        date_col = header_index(
            head,
            PAYMENT_DATE_HEADERS
        )

        cash_col = header_index(
            head,
            ("cash",)
        )

        if (
            number_col is None
            and amount_col is None
            and date_col is None
            and cash_col is None
        ):

            continue

        for cells in body_rows:

            cells = [
                excel_value(cell)
                for cell in cells
            ]

            if not cells:
                continue

            if [c.lower() for c in cells] == head:
                continue

            shift = max(
                0,
                len(cells) - len(head)
            )

            def at(column):

                if column is None:
                    return ""

                position = column + shift

                if 0 <= position < len(cells):

                    return cells[position]

                return ""

            number = at(number_col)

            if (
                not result["check_number"]
                and is_labeled_check_number(number)
            ):

                result["check_number"] = number

            amount = at(amount_col)

            if (
                not result["check_amount"]
                and is_money_value(amount)
            ):

                result["check_amount"] = format_money(
                    amount
                )

            date_text = at(date_col)

            if (
                not result["payment_date"]
                and is_date_value(date_text)
            ):

                result["payment_date"] = format_date_us(
                    date_text
                )

            cash_text = at(cash_col)

            if (
                not result["cash_date"]
                and is_date_value(cash_text)
            ):

                result["cash_date"] = format_date_us(
                    cash_text
                )

    return result


def dump_detail_debug(data, body, tables, missing):

    """
    Saves the page text + tables when AR-note fields could not be found,
    so the field mapping can be corrected from a real page.
    NOTE: the dump contains patient information - handle like the input.
    """

    global debug_dump_count

    if (
        not debug_folder
        or debug_dump_count >= MAX_DEBUG_DUMPS
    ):

        return

    try:

        os.makedirs(
            debug_folder,
            exist_ok=True
        )

        debug_dump_count += 1

        claim = (
            re.sub(
                r"[^A-Za-z0-9_-]",
                "",
                excel_value(
                    data.get(
                        "UHC Claim Number",
                        ""
                    )
                )
            )
            or "claim"
        )

        path = os.path.join(
            debug_folder,
            f"detail_{debug_dump_count}_{claim}.txt"
        )

        with open(
            path,
            "w",
            encoding="utf-8"
        ) as handle:

            handle.write(
                "AR NOTE FIELDS NOT FOUND: "
                + ", ".join(missing)
                + "\n\n===== PAGE TEXT =====\n"
                + (body or "")
                + "\n\n===== TABLES (JSON) =====\n"
                + json.dumps(
                    tables,
                    indent=1
                )[:200000]
            )

        print(
            f"[AR NOTES] Page dump saved: {path}"
        )

    except Exception as exc:

        print(
            f"[AR NOTES] Could not save page dump: {exc}"
        )


def extract_ar_fields(driver, data, body, claim_info):

    """
    Collects everything the AR note needs and stores it in `data`.
    Never raises - a problem here must not fail the claim.
    """

    tables = get_page_tables(
        driver
    )

    lines = parse_service_lines(
        tables
    )

    total_paid = format_money(
        data.get("Total Paid")
        or data.get("Paid Amount")
    )

    # One CPT and no per-line paid column -> the claim total is the line.
    if (
        len(lines) == 1
        and not lines[0]["paid"]
        and total_paid
    ):

        lines[0]["paid"] = total_paid

    received = (
        find_labeled_date(
            body,
            RECEIVED_LABELS
        )
        or format_date_us(
            first_present(
                claim_info,
                RECEIVED_KEYS
            )
        )
    )

    payment_table = parse_payment_table(
        tables
    )

    labeled_issue_date = (
        find_labeled_date(
            body,
            PAYMENT_DATE_LABELS
        )
        or payment_table["payment_date"]
    )

    cash_date = (
        find_labeled_date(
            body,
            CASH_DATE_LABELS
        )
        or payment_table["cash_date"]
    )

    # ------------------------------------------------------------
    # Check # / check amount: a value the page LABELS beats the
    # "first ID-looking value" guess made earlier.
    # ------------------------------------------------------------

    labeled_number = (
        payment_table["check_number"]
        or find_labeled_check_number(body)
    )

    if (
        labeled_number
        and data.get("_check_source") != "row-label"
    ):

        data["UHC Check Number"] = labeled_number

    labeled_amount = (
        payment_table["check_amount"]
        or find_labeled_money(
            body,
            r"(?:check|payment|eft)\s*amount"
        )
    )

    if (
        labeled_amount
        and data.get("_amount_source") != "row-label"
    ):

        data["Check Amount"] = labeled_amount

    copay = (
        sum_line_field(lines, "copay")
        or find_labeled_money(
            body,
            r"co-?pay(?:ment)?"
        )
    )

    coinsurance = (
        sum_line_field(lines, "coinsurance")
        or find_labeled_money(
            body,
            r"co-?insurance"
        )
    )

    deductible = (
        sum_line_field(lines, "deductible")
        or find_labeled_money(
            body,
            r"deductible"
        )
    )

    seen = []

    for line in lines:

        if line["cpt"] not in seen:

            seen.append(
                line["cpt"]
            )

    if seen:

        data["CPT Code"] = ", ".join(
            seen
        )

    data["AR Received Date"] = received
    data["AR Payment Issued Date"] = labeled_issue_date
    data["AR Cash Date"] = cash_date
    data["AR Copay"] = copay
    data["AR Coinsurance"] = coinsurance
    data["AR Deductible"] = deductible
    data["_ar_lines"] = lines

    # ------------------------------------------------------------
    # Report what is missing (and save the page for diagnosis).
    # ------------------------------------------------------------

    is_denial = (
        classify_claim_result(claim_info)
        == "Denial"
    )

    missing = []

    if not lines:

        missing.append("CPT lines")

    elif not is_denial and any(
        not line["paid"]
        for line in lines
    ):

        missing.append("CPT paid amounts")

    if not received:

        missing.append("claim received date")

    if not is_denial:

        if not labeled_issue_date:

            missing.append("payment issued date")

        if not (copay or coinsurance or deductible):

            missing.append("patient responsibility")

        if not excel_value(data.get("UHC Check Number")):

            missing.append("check number")

        if not excel_value(data.get("Check Amount")):

            missing.append("check amount")

    if missing:

        print(
            "[AR NOTES] Not found on the claim page: "
            + ", ".join(missing)
        )

        dump_detail_debug(
            data,
            body,
            tables,
            missing
        )


def ar_value(value, default="N/A"):

    value = excel_value(
        value
    )

    return value if value else default


def ar_cpt_sentences(lines, denied=False):

    if not lines:

        return "CPT: N/A."

    parts = []

    for line in lines:

        if denied:

            parts.append(
                f"CPT {line['cpt']} denied."
            )

        elif line.get("paid"):

            parts.append(
                f"CPT {line['cpt']} paid {line['paid']}."
            )

        else:

            parts.append(
                f"CPT {line['cpt']} paid amount N/A."
            )

    return " ".join(
        parts
    )


def build_ar_note(data, input_row=None):

    """Builds the AR note. Returns "" when the claim could not be read."""

    try:

        return _build_ar_note(
            data,
            input_row
        )

    except Exception as exc:

        print(
            f"[AR NOTES] Could not build note: {exc}"
        )

        return ""


def _build_ar_note(data, input_row):

    input_row = input_row if input_row is not None else {}

    status = excel_value(
        data.get("Claim Status")
    )

    status_lower = status.lower()

    result_type = excel_value(
        data.get("Result Type")
    )

    # ---------------- DOS ----------------
    from_dos = (
        format_date_us(data.get("From DOS"))
        or format_date_us(input_row.get("FROM DOS", ""))
    )

    to_dos = (
        format_date_us(data.get("To DOS"))
        or format_date_us(input_row.get("TO DOS", ""))
    )

    dos = from_dos or "N/A"

    if from_dos and to_dos and to_dos != from_dos:

        dos = f"{from_dos} - {to_dos}"

    claim_no = ar_value(
        data.get("UHC Claim Number")
    )

    # ---------------- claims with no claim page ----------------
    if "no claim" in status_lower:

        return (
            f"DOS: {dos}. Checked {PORTAL_NAME} portal and "
            f"no claim found for the member ID, DOB and "
            f"DOS searched."
        )

    if "misdirected" in status_lower:

        return (
            f"DOS: {dos}. Checked {PORTAL_NAME} portal and "
            f"claim is misdirected."
        )

    if (
        not status_lower
        or status_lower in (
            "processing error",
            "practice not found"
        )
    ):

        return ""

    lines = data.get("_ar_lines") or []

    received = ar_value(
        data.get("AR Received Date")
    )

    processed = ar_value(
        format_date_us(data.get("Processed Date"))
    )

    total_paid_text = format_money(
        data.get("Total Paid")
        or data.get("Paid Amount")
    )

    total_paid_number = money_to_float(
        total_paid_text
    )

    is_denial = (
        result_type == "Denial"
        or "denial" in status_lower
        or "denied" in status_lower
    )

    is_payment = (
        not is_denial
        and (
            result_type == "Payment"
            or "finalized" in status_lower
            or "paid" in status_lower
        )
    )

    # ---------------- PAID ----------------
    if is_payment and (total_paid_number or 0) > 0:

        issued = ar_value(
            data.get("AR Payment Issued Date")
            or format_date_us(data.get("Check Date"))
            or format_date_us(data.get("Processed Date"))
        )

        check_amount = ar_value(
            format_money(
                data.get("Check Amount")
            )
        )

        return (
            f"DOS: {dos}. "
            f"Checked {PORTAL_NAME} portal and confirmed "
            f"claim paid. "
            f"Claim received on {received} and payment "
            f"issued on {issued} for total paid amount of "
            f"{total_paid_text}. "
            f"{ar_cpt_sentences(lines)} "
            f"Patient responsibility: "
            f"(Copay : {ar_value(data.get('AR Copay'))}, "
            f"Coinsurance : {ar_value(data.get('AR Coinsurance'))}, "
            f"Deductible : {ar_value(data.get('AR Deductible'))}). "
            f"Paid under check amount {check_amount}. "
            f"Check #: {ar_value(data.get('UHC Check Number'))}. "
            f"Cash date: "
            f"{ar_value(data.get('AR Cash Date'), 'no date')}. "
            f"Claim #: {claim_no}."
        )

    # ---------------- FINALIZED, NOTHING PAID ----------------
    if is_payment:

        return (
            f"DOS: {dos}. "
            f"Checked {PORTAL_NAME} portal and claim is "
            f"finalized with no payment. "
            f"Claim received on {received} and processed "
            f"on {processed}. Total paid amount of "
            f"{total_paid_text or '$0.00'}. "
            f"{ar_cpt_sentences(lines)} "
            f"Claim #: {claim_no}."
        )

    # ---------------- DENIED ----------------
    if is_denial:

        carc = ar_value(
            data.get("CARC")
        )

        remark = ar_value(
            data.get("Remark Code")
        )

        return (
            f"DOS: {dos}. "
            f"Checked {PORTAL_NAME} portal and confirmed "
            f"claim denied. "
            f"Claim received on {received} and processed "
            f"on {processed}. "
            f"{ar_cpt_sentences(lines, denied=True)} "
            f"Denial reason: CARC {carc}, Remark {remark}. "
            f"Claim #: {claim_no}."
        )

    # ---------------- ANY OTHER STATUS ----------------
    return (
        f"DOS: {dos}. "
        f"Checked {PORTAL_NAME} portal and claim status is "
        f"{status_lower}. "
        f"Claim received on {received}. "
        f"Processed on {processed}. "
        f"Claim #: {claim_no}."
    )


# ============================================================
# MISDIRECTED RESULT
# ============================================================

def extract_misdirected_result(
    driver,
    claim_info=None
):

    data = extract_result_data_from_href(
        claim_info or {}
    )

    data[
        "Claim Status"
    ] = "Misdirected"

    data[
        "StatusDefinitions"
    ] = "Misdirected"

    patient_account, billed_amount, _ = (
        extract_mandatory_detail_fields(
            driver,
            data.get(
                "UHC Claim Number",
                ""
            ),
            data.get(
                "UHC Member ID",
                ""
            )
        )
    )

    if patient_account:

        data[
            "Patient Account Number"
        ] = patient_account

    if billed_amount:

        data[
            "Billed Amount"
        ] = billed_amount

    return data


# ============================================================
# DETERMINE STATUS
# ============================================================

def determine_status(
    body
):

    body = excel_value(
        body
    ).lower()

    if "denied" in body:
        return "Denial"

    if "finalized" in body:
        return "Finalized"

    if "paid" in body:
        return "Paid"

    if "processed" in body:
        return "Processed"

    if "pending" in body:
        return "Pending"

    if "rejected" in body:
        return "Rejected"

    if "misdirected" in body:
        return "Misdirected"

    return ""


# ============================================================
# UPDATE EXCEL ROW
# ============================================================

def update_excel_row(
    df,
    index,
    data
):

    for column, value in data.items():

        if column in df.columns:

            if value is None:
                value = ""

            df.at[
                index,
                column
            ] = str(value)


# ============================================================
# SET ROW ERROR
# ============================================================

def set_row_error(
    df,
    index,
    status,
    error
):

    df.at[
        index,
        "Bot Status"
    ] = status

    df.at[
        index,
        "Bot Error"
    ] = error


# ============================================================
# BUILD EXTRACTION DETAIL ROW
# ============================================================

def build_extraction_detail_row(
    input_row_number,
    row,
    data
):

    output = {}

    output["Run Timestamp"] = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    # ========================================================
    # INPUT INFORMATION
    # ========================================================

    output[
        "Input Row"
    ] = input_row_number

    output[
        "Patient First Name"
    ] = excel_value(
        row.get(
            "Patient First Name",
            ""
        )
    )

    output[
        "Patient Last Name"
    ] = excel_value(
        row.get(
            "Patient Last Name",
            ""
        )
    )

    output[
        "MEMBER ID"
    ] = excel_value(
        row.get(
            "MEMBER ID",
            ""
        )
    )

    output[
        "Practice Name"
    ] = excel_value(
        row.get(
            "Practice Name",
            ""
        )
    )

    output[
        "Provider Name"
    ] = excel_value(
        row.get(
            "Provider Name",
            ""
        )
    )

    # ========================================================
    # COPY OUTPUT FIELDS
    # ========================================================

    for column in OUTPUT_COLUMNS:

        output[
            column
        ] = excel_value(
            data.get(
                column,
                ""
            )
        )

    # ========================================================
    # SEARCH INFORMATION
    # ========================================================

    output[
        "DOB"
    ] = excel_value(
        row.get(
            "DOB",
            ""
        )
    )

    output[
        "FROM DOS"
    ] = excel_value(
        row.get(
            "FROM DOS",
            ""
        )
    )

    output[
        "TO DOS"
    ] = excel_value(
        row.get(
            "TO DOS",
            ""
        )
    )

    return output


# ============================================================
# TRACK EXTRACTED FIELDS
# ============================================================

def track_extracted_fields(
    tracking_rows,
    input_row_number,
    row,
    data,
    extraction_stage,
    source,
    extraction_status,
    bot_error=""
):

    timestamp = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    claim_number = excel_value(
        data.get(
            "UHC Claim Number",
            ""
        )
    )

    bot_status = excel_value(
        data.get(
            "Bot Status",
            ""
        )
    )

    if not bot_status:

        if extraction_status.lower() == "completed":

            bot_status = "Completed"

        elif extraction_status.lower() == "failed":

            bot_status = "Failed"

        else:

            bot_status = "In Progress"

    # ========================================================
    # Track every field in the data dictionary.
    # ========================================================

    for field_name, value in data.items():

        if field_name in {
            "Bot Status",
            "Bot Error"
        }:

            continue

        if str(field_name).startswith("_"):

            continue

        tracking_rows.append({

            "Run Timestamp":
                timestamp,

            "Input Row":
                input_row_number,

            "Patient First Name":
                excel_value(
                    row.get(
                        "Patient First Name",
                        ""
                    )
                ),

            "Patient Last Name":
                excel_value(
                    row.get(
                        "Patient Last Name",
                        ""
                    )
                ),

            "MEMBER ID":
                excel_value(
                    row.get(
                        "MEMBER ID",
                        ""
                    )
                ),

            "Practice Name":
                excel_value(
                    row.get(
                        "Practice Name",
                        ""
                    )
                ),

            "Provider Name":
                excel_value(
                    row.get(
                        "Provider Name",
                        ""
                    )
                ),

            "Field Name":
                field_name,

            "Extracted Value":
                excel_value(
                    value
                ),

            "Extraction Stage":
                extraction_stage,

            "Extraction Status":
                extraction_status,

            "Source":
                source,

            "UHC Claim Number":
                claim_number,

            "Bot Status":
                bot_status,

            "Bot Error":
                bot_error
        })


# ============================================================
# TRACK RAW DETAIL ROWS
# ============================================================

def track_raw_detail_rows(
    raw_detail_rows,
    input_row_number,
    row,
    claim_number,
    detail_values
):

    timestamp = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    patient_name = (
        excel_value(
            row.get(
                "Patient First Name",
                ""
            )
        )
        + " "
        +
        excel_value(
            row.get(
                "Patient Last Name",
                ""
            )
        )
    ).strip()

    member_id = excel_value(
        row.get(
            "MEMBER ID",
            ""
        )
    )

    for detail_number, value in enumerate(
        detail_values,
        start=1
    ):

        value = excel_value(
            value
        )

        if not value:
            continue

        if is_money_value(
            value
        ):

            value_type = "Money"

        elif is_date_value(
            value
        ):

            value_type = "Date"

        elif is_valid_check_number(
            value
        ):

            value_type = "Check Number"

        else:

            value_type = "Text"

        raw_detail_rows.append({

            "Run Timestamp":
                timestamp,

            "Input Row":
                input_row_number,

            "Patient Name":
                patient_name,

            "MEMBER ID":
                member_id,

            "UHC Claim Number":
                excel_value(
                    claim_number
                ),

            "Detail Row Number":
                detail_number,

            "Raw Extracted Value":
                value,

            "Value Type":
                value_type,

            "Extraction Status":
                "Extracted"
        })


# ============================================================
# SEARCH INPUT TRACKING
# ============================================================

def track_search_input_fields(
    tracking_rows,
    input_row_number,
    row,
    search_data,
    bot_status="In Progress",
    bot_error=""
):

    timestamp = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    for field_name, value in search_data.items():

        value = excel_value(
            value
        )

        tracking_rows.append({

            "Run Timestamp":
                timestamp,

            "Input Row":
                input_row_number,

            "Patient First Name":
                excel_value(
                    row.get(
                        "Patient First Name",
                        ""
                    )
                ),

            "Patient Last Name":
                excel_value(
                    row.get(
                        "Patient Last Name",
                        ""
                    )
                ),

            "MEMBER ID":
                excel_value(
                    row.get(
                        "MEMBER ID",
                        ""
                    )
                ),

            "Practice Name":
                excel_value(
                    row.get(
                        "Practice Name",
                        ""
                    )
                ),

            "Provider Name":
                excel_value(
                    row.get(
                        "Provider Name",
                        ""
                    )
                ),

            "Field Name":
                field_name,

            "Extracted Value":
                value,

            "Extraction Stage":
                "Search Input",

            "Extraction Status":
                (
                    "ENTERED"
                    if value
                    else "NOT ENTERED"
                ),

            "Source":
                "UHC Claims Search",

            "UHC Claim Number":
                "",

            "Bot Status":
                bot_status,

            "Bot Error":
                bot_error
        })


# ============================================================
# SEARCH ERROR MESSAGE
# ============================================================

def is_search_error_message_visible(
    driver
):

    body = get_body_text(
        driver
    ).lower()

    phrases = [

        "error occurred",

        "error has occurred",

        "invalid information",

        "invalid member",

        "invalid date",

        "please enter valid",

        "unable to process",

        "something went wrong",

        "unexpected error",

        "we're sorry"
    ]

    return any(
        phrase in body
        for phrase in phrases
    )


# ============================================================
# FAILED DETAIL ROW
# ============================================================

def make_failed_detail_row(
    input_row_number,
    row,
    error_message,
    search_data,
    result_sequence="",
    claim_number=""
):

    data = {

        "Result Sequence":
            result_sequence,

        "Result Type":
            "Error",

        "UHC Claim Number":
            claim_number,

        "Claim Status":
            "Processing Error",

        "StatusDefinitions":
            "Processing Error",

        "Processed Date":
            "",

        "Check Date":
            "",

        "Patient Name":
            (
                excel_value(
                    row.get(
                        "Patient First Name",
                        ""
                    )
                )
                + " "
                +
                excel_value(
                    row.get(
                        "Patient Last Name",
                        ""
                    )
                )
            ).strip(),

        "From DOS":
            excel_value(
                row.get(
                    "FROM DOS",
                    ""
                )
            ),

        "To DOS":
            excel_value(
                row.get(
                    "TO DOS",
                    ""
                )
            ),

        "CPT Code":
            "",

        "Billed Amount":
            "",

        "Paid Amount":
            "",

        "UHC Member ID":
            excel_value(
                row.get(
                    "MEMBER ID",
                    ""
                )
            ),

        "Patient Account Number":
            "",

        "Remark Code":
            "",

        "CARC":
            "",

        "Total Paid":
            "",

        "UHC Check Number":
            "",

        "Check Amount":
            "",

        "Bot Status":
            "Failed",

        "Bot Error":
            error_message,

        "Search Member ID":
            search_data.get(
                "MEMBER ID",
                ""
            ),

        "Search DOB":
            search_data.get(
                "DOB",
                ""
            ),

        "Search From DOS":
            search_data.get(
                "FROM DOS",
                ""
            ),

        "Search To DOS":
            search_data.get(
                "TO DOS",
                ""
            )
    }

    return build_extraction_detail_row(
        input_row_number,
        row,
        data
    )


# ============================================================
# CLOSE ERROR POPUP
# ============================================================

def close_error_popup(
    driver
):

    selectors = [

        'button[aria-label="Close"]',

        'button[aria-label="close"]',

        'button[title="Close"]',

        'button[title="close"]',

        '[data-testid*="close"]',

        '[data-testid*="Close"]'
    ]

    for selector in selectors:

        try:

            elements = driver.find_elements(
                By.CSS_SELECTOR,
                selector
            )

            for element in elements:

                try:

                    if element.is_displayed():

                        driver.execute_script(
                            "arguments[0].click();",
                            element
                        )

                        time.sleep(
                            SHORT_WAIT
                        )

                        return True

                except Exception:

                    continue

        except Exception:

            continue

    return False


# ============================================================
# RETURN TO CLAIMS
# ============================================================

def return_to_claims(
    driver
):

    print(
        "Returning to Claims page..."
    )

    # ========================================================
    # CHROME ERROR PAGE? -> F5 FIRST
    # ========================================================

    try:

        if is_chrome_error_page(
            driver
        ):

            refresh_page(
                driver,
                "Chrome error page while returning to Claims"
            )

    except Exception:

        pass

    # ========================================================
    # PREFERRED CLAIMS LINK
    # ========================================================

    try:

        WebDriverWait(
            driver,
            LINK_WAIT
        ).until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    "//a[normalize-space()='Claims']"
                )
            )
        )

        links = driver.find_elements(
            By.XPATH,
            "//a[normalize-space()='Claims']"
        )

        for link in links:

            try:

                if not link.is_displayed():
                    continue

                driver.execute_script(
                    """
                    arguments[0].scrollIntoView({
                        block:'center'
                    });
                    """,
                    link
                )

                time.sleep(
                    SHORT_WAIT
                )

                try:

                    link.click()

                except Exception:

                    driver.execute_script(
                        "arguments[0].click();",
                        link
                    )

                if wait_for_claim_search_page(
                    driver
                ):

                    print(
                        "Claims navigation completed."
                    )

                    return True

            except Exception:

                continue

    except Exception:

        pass

    # ========================================================
    # BROWSER BACK FALLBACK
    # ========================================================

    try:

        driver.back()

        WebDriverWait(
            driver,
            LINK_WAIT
        ).until(
            EC.presence_of_element_located(
                (
                    By.CSS_SELECTOR,
                    'input[name="search.claim.memberId"]'
                )
            )
        )

        print(
            "Returned to Claims using browser back."
        )

        return True

    except Exception as exc:

        print(
            f"Browser back did not reach Claims: {exc}"
        )

    # ========================================================
    # LAST RESORT: F5 / RELOAD THE CLAIMS SEARCH URL
    # (The Claims link was already tried above, so plain F5.)
    # ========================================================

    try:

        refresh_page(
            driver,
            "Could not reach Claims"
        )

        if wait_for_claim_search_page(
            driver
        ):

            return True

        hard_reload(
            driver
        )

        if wait_for_claim_search_page(
            driver
        ):

            return True

    except Exception as exc:

        print(
            f"Last-resort refresh failed: {exc}"
        )

    return False


def open_claims_page(driver):

    print("Checking Claims option...")

    for attempt in range(2):

        try:

            claims = WebDriverWait(
                driver,
                10
            ).until(
                EC.element_to_be_clickable(
                    (
                        By.CSS_SELECTOR,
                        'a[href="/"][data-discover="true"]'
                    )
                )
            )

            print("Claims option found.")

            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});",
                claims
            )

            time.sleep(1)

            claims.click()

            print("Claims option clicked successfully.")

            return True

        except Exception as e:

            print(
                f"Claims attempt {attempt + 1} failed: {e}"
            )

            if attempt == 0:

                print("Claims not working. Performing F5 refresh...")

                driver.refresh()

                time.sleep(5)

    print("Claims option is still not working after F5.")

    return False


# ============================================================
# AUTOMATIC RETRY OF FAILED INPUT ROWS
# ============================================================
#
# A row that fails (stuck page, timeout, Chrome error ...) is put back
# in the queue and processed again right away - up to ROW_RETRY_LIMIT
# extra times - before the bot moves on.
# ============================================================

row_attempts = {}
retry_queue = []


def schedule_row_retry(index, error_text=""):

    if row_attempts.get(index, 0) >= ROW_RETRY_LIMIT:

        return False

    row_attempts[index] = row_attempts.get(index, 0) + 1

    retry_queue.append(
        index
    )

    # Forces the practice / provider to be checked again on the retry.
    reset_practice_state()

    print(
        f"[RETRY] Input row will be retried "
        f"({row_attempts[index]}/{ROW_RETRY_LIMIT}): "
        f"{str(error_text)[:200]}"
    )

    return True


def rows_with_retry(df):

    for index, row in df.iterrows():

        yield index, row

        while retry_queue:

            retry_index = retry_queue.pop(0)

            print()
            print(
                "=" * 80
            )
            print(
                f"RETRYING INPUT CLAIM {retry_index + 1}"
            )
            print(
                "=" * 80
            )

            yield retry_index, df.loc[retry_index]


# ============================================================
# RESET PRACTICE STATE
# ============================================================

def reset_practice_state():

    global current_practice
    global current_provider

    current_practice = ""
    current_provider = ""


# ============================================================
# MAIN
# ============================================================

def main():

    global current_practice
    global current_provider
    global debug_folder
    global source_input_excel_file
    global source_input_columns

    print(
        "=" * 80
    )

    print(
        "UHC CLAIM STATUS BOT"
    )

    print(
        "MULTIPLE RESULT + PAYMENT/DENIAL TRACKING ENABLED"
    )

    print(
        "MANDATORY PATIENT ACCOUNT + BILLED AMOUNT VALIDATION ENABLED"
    )

    print(
        "CLAIM DETAIL OUTPUT ONLY - FIELD TRACKING DISABLED"
    )

    print(
        "ALL RESULTS PER CLAIM CAPTURED (ONE ROW PER RESULT)"
    )

    print(
        "AUTO-REFRESH (F5) + STUCK-PAGE RECOVERY + AUTO-RETRY ENABLED"
    )

    print(
        "AR NOTES COLUMN ENABLED"
    )

    print(
        "=" * 80
    )

    # ========================================================
    # SELECT INPUT
    # ========================================================

    input_excel_file = select_excel()

    if not input_excel_file:

        print(
            "No Excel selected."
        )

        return

    input_folder = os.path.dirname(
        input_excel_file
    )

    input_name = os.path.splitext(
        os.path.basename(
            input_excel_file
        )
    )[0]

    output_excel_file = os.path.join(
        input_folder,
        f"{input_name}_UHC_Output.xlsx"
    )

    extraction_excel_file = os.path.join(
        input_folder,
        f"{input_name}_UHC_Extracted_Details.xlsx"
    )

    # Page dumps are written here only when AR-note fields are missing.
    debug_folder = os.path.join(
        input_folder,
        f"{input_name}_UHC_Debug"
    )

    retry_queue.clear()
    row_attempts.clear()

    print(
        f"Selected Input Excel: "
        f"{input_excel_file}"
    )

    print(
        f"Output Excel: "
        f"{output_excel_file}"
    )

    print(
        f"Extraction Tracking Excel: "
        f"{extraction_excel_file}"
    )

    # ========================================================
    # READ EXCEL
    # ========================================================

    try:

        df = pd.read_excel(
            input_excel_file,
            dtype=object
        )

    except Exception as exc:

        print(
            f"Unable to read Excel: {exc}"
        )

        show_popup(
            "Excel Error",
            str(exc)
        )

        return

    # ========================================================
    # CLEAN COLUMN NAMES
    # ========================================================

    df.columns = [
        str(column).strip()
        for column in df.columns
    ]

    source_input_excel_file = input_excel_file
    source_input_columns = [
        column
        for column in df.columns
        if column not in OUTPUT_COLUMNS
        and column != PROCESSING_STATUS_COLUMN
    ]

    # Final input column used to prevent duplicate processing.
    if PROCESSING_STATUS_COLUMN not in df.columns:
        df[PROCESSING_STATUS_COLUMN] = PROCESSING_NOT_PROCESSED

    df[PROCESSING_STATUS_COLUMN] = (
        df[PROCESSING_STATUS_COLUMN]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df.loc[
        df[PROCESSING_STATUS_COLUMN].eq(""),
        PROCESSING_STATUS_COLUMN
    ] = PROCESSING_NOT_PROCESSED

    status_values = df[PROCESSING_STATUS_COLUMN].copy()
    df = df.drop(columns=[PROCESSING_STATUS_COLUMN])
    df[PROCESSING_STATUS_COLUMN] = status_values

    # Initialize/update the status column in the selected input workbook.
    save_input_status(df)

    # If a previous OUTPUT file is used as input again, remove result
    # #2/#3 rows whose input row will be re-run (they get re-created).
    df = drop_stale_continuation_rows(
        df
    )

    extra_result_rows.clear()

    # ========================================================
    # CHECK REQUIRED COLUMNS
    # ========================================================

    missing = [
        column
        for column in REQUIRED_COLUMNS
        if column not in df.columns
    ]

    if missing:

        print(
            "Missing required columns:"
        )

        for column in missing:

            print(
                f" - {column}"
            )

        show_popup(
            "Missing Columns",
            "Missing required columns:\n\n"
            + "\n".join(missing)
        )

        return

    # ========================================================
    # CREATE OUTPUT COLUMNS
    # ========================================================

    for column in OUTPUT_COLUMNS:

        if column not in df.columns:

            df[column] = ""

        df[column] = df[
            column
        ].astype(
            "object"
        )

    # ========================================================
    # TRACKING LISTS
    # ========================================================

    tracking_rows = []

    raw_detail_rows = []

    extraction_details = []

    # ========================================================
    # INITIAL SAVE
    # ========================================================

    save_progress(
        df,
        output_excel_file
    )

    save_extraction_workbook(
        tracking_rows,
        raw_detail_rows,
        extraction_details,
        extraction_excel_file
    )

    driver = None

    try:

        # ====================================================
        # CREATE CHROME
        # ====================================================

        driver = create_driver()

        print(
            "Chrome opened successfully."
        )

        # ====================================================
        # OPEN UHC
        # ====================================================

        driver.get(
            UHC_URL
        )

        print(
            "UHC portal opened."
        )

        # ====================================================
        # MANUAL LOGIN
        # ====================================================

        wait_for_manual_login()

        print(
            "Manual login completed."
        )

        print()
        print(
            "CLAIM PROCESSING STARTED"
        )

        # ====================================================
        # MAIN INPUT LOOP
        # ====================================================

        for index, row in rows_with_retry(df):

            input_row_number = (
                index + 2
            )

            print()
            print(
                "=" * 80
            )

            print(
                f"Processing Input Claim: "
                f"{index + 1} / {len(df)}"
            )

            print(
                f"Input Excel Row: "
                f"{input_row_number}"
            )

            print(
                "=" * 80
            )

            try:

                mark_progress()

                # =================================================
                # SKIP ALREADY PROCESSED INPUT ROWS
                # =================================================

                processing_status = excel_value(
                    row.get(
                        PROCESSING_STATUS_COLUMN,
                        PROCESSING_NOT_PROCESSED
                    )
                ).strip().lower()

                if processing_status == PROCESSING_PROCESSED.lower():

                    print(
                        "Input row is already Processed. "
                        "Skipping duplicate extraction."
                    )

                    continue

                # Result #2 / #3 rows of an earlier run are outputs,
                # not new claims to search.
                if result_sequence_number(
                    row.get(
                        "Result Sequence",
                        ""
                    )
                ) > 1:

                    print(
                        "Continuation result row. Skipping."
                    )

                    continue

                # =================================================
                # READ INPUT
                # =================================================

                patient_fname = excel_value(
                    row[
                        "Patient First Name"
                    ]
                )

                patient_lname = excel_value(
                    row[
                        "Patient Last Name"
                    ]
                )

                member_id = excel_value(
                    row[
                        "MEMBER ID"
                    ]
                )

                provider_name = excel_value(
                    row[
                        "Provider Name"
                    ]
                )

                practice_name = excel_value(
                    row[
                        "Practice Name"
                    ]
                )

                dob = excel_value(
                    row[
                        "DOB"
                    ]
                )

                from_dos = excel_value(
                    row[
                        "FROM DOS"
                    ]
                )

                to_dos = excel_value(
                    row[
                        "TO DOS"
                    ]
                )

                search_data = {

                    "MEMBER ID":
                        member_id,

                    "DOB":
                        dob,

                    "FROM DOS":
                        from_dos,

                    "TO DOS":
                        to_dos
                }

                print(
                    f"Patient: "
                    f"{patient_lname}, "
                    f"{patient_fname}"
                )

                print(
                    f"Member ID: "
                    f"{member_id}"
                )

                print(
                    f"Practice: "
                    f"{practice_name}"
                )

                print(
                    f"Provider from Excel: "
                    f"{provider_name}"
                )

                # Used by the auto-refresh to re-enter the search.
                search_args = {

                    "member_id":
                        member_id,

                    "dob":
                        dob,

                    "from_dos":
                        from_dos,

                    "to_dos":
                        to_dos,

                    "practice_name":
                        practice_name,

                    "provider_name":
                        provider_name
                }

                # Never start a claim on a Chrome error page.
                ensure_page_healthy(
                    driver
                )

                # =================================================
                # PRACTICE / PROVIDER
                # =================================================

                practice_changed = (
                    change_practice_provider(
                        driver,
                        practice_name,
                        provider_name
                    )
                )

                if not practice_changed:

                    error_text = (
                        f"Practice not matched: "
                        f"{practice_name}"
                    )

                    df.at[
                        index,
                        "Claim Status"
                    ] = (
                        "Practice Not Found"
                    )

                    df.at[
                        index,
                        "StatusDefinitions"
                    ] = (
                        "Practice Not Found"
                    )

                    set_row_error(
                        df,
                        index,
                        "Failed",
                        error_text
                    )

                    df.at[
                        index,
                        PROCESSING_STATUS_COLUMN
                    ] = PROCESSING_FAILED

                    extraction_details.append(
                        make_failed_detail_row(
                            input_row_number,
                            row,
                            error_text,
                            search_data
                        )
                    )

                    save_progress(
                        df,
                        output_excel_file
                    )

                    save_extraction_workbook(
                        tracking_rows,
                        raw_detail_rows,
                        extraction_details,
                        extraction_excel_file
                    )

                    reset_practice_state()

                    print(
                        "Moving to NEXT CLAIM..."
                    )

                    continue

                # =================================================
                # ENTER SEARCH
                # =================================================

                enter_claim_search_details(
                    driver,
                    member_id,
                    dob,
                    from_dos,
                    to_dos
                )

                # =================================================
                # TRACK SEARCH INPUT
                # =================================================

                track_search_input_fields(
                    tracking_rows,
                    input_row_number,
                    row,
                    search_data,
                    "In Progress",
                    ""
                )

                save_extraction_workbook(
                    tracking_rows,
                    raw_detail_rows,
                    extraction_details,
                    extraction_excel_file
                )

                # =================================================
                # SEARCH ERROR
                # =================================================

                # Wrong input -> fail now. A transient portal error
                # ("something went wrong") is handled by the F5 logic
                # inside wait_for_all_claim_results.
                if body_has_input_error(
                    get_body_text(
                        driver
                    )
                ):

                    raise Exception(
                        "UHC search returned an error after "
                        "the entered information."
                    )

                # =================================================
                # WAIT FOR RESULTS
                # =================================================

                result_type, result_links = (
                    wait_for_all_claim_results(
                        driver,
                        search_args
                    )
                )

                print(
                    f"Result Type: "
                    f"{result_type}"
                )

                # =================================================
                # NO CLAIM
                # =================================================

                if result_type == "NO_CLAIM":

                    no_claim_data = {

                        "Result Sequence":
                            "1",

                        "Result Type":
                            "Other",

                        "Claim Status":
                            "No Claim Found",

                        "StatusDefinitions":
                            "No Claim Found",

                        "Bot Status":
                            "Completed",

                        "Bot Error":
                            ""
                    }

                    no_claim_data[
                        "AR Notes"
                    ] = build_ar_note(
                        no_claim_data,
                        row
                    )

                    update_excel_row(
                        df,
                        index,
                        no_claim_data
                    )

                    track_extracted_fields(
                        tracking_rows,
                        input_row_number,
                        row,
                        no_claim_data,
                        "Search Result",
                        "UHC Claims Search",
                        "Completed",
                        ""
                    )

                    extraction_details.append(
                        build_extraction_detail_row(
                            input_row_number,
                            row,
                            no_claim_data
                        )
                    )

                    set_row_error(
                        df,
                        index,
                        "Completed",
                        ""
                    )

                    save_progress(
                        df,
                        output_excel_file
                    )

                    save_extraction_workbook(
                        tracking_rows,
                        raw_detail_rows,
                        extraction_details,
                        extraction_excel_file
                    )

                    return_to_claims(
                        driver
                    )

                    continue

                # =================================================
                # MISDIRECTED
                # =================================================

                if result_type == "MISDIRECTED":

                    data = {

                        "Result Sequence":
                            "1",

                        "Result Type":
                            "Other",

                        "Claim Status":
                            "Misdirected",

                        "StatusDefinitions":
                            "Misdirected",

                        "Bot Status":
                            "Completed",

                        "Bot Error":
                            ""
                    }

                    data[
                        "AR Notes"
                    ] = build_ar_note(
                        data,
                        row
                    )

                    update_excel_row(
                        df,
                        index,
                        data
                    )

                    track_extracted_fields(
                        tracking_rows,
                        input_row_number,
                        row,
                        data,
                        "Search Result",
                        "UHC Claims Search",
                        "Completed",
                        ""
                    )

                    extraction_details.append(
                        build_extraction_detail_row(
                            input_row_number,
                            row,
                            data
                        )
                    )

                    set_row_error(
                        df,
                        index,
                        "Completed",
                        ""
                    )

                    save_progress(
                        df,
                        output_excel_file
                    )

                    save_extraction_workbook(
                        tracking_rows,
                        raw_detail_rows,
                        extraction_details,
                        extraction_excel_file
                    )

                    return_to_claims(
                        driver
                    )

                    continue

                # =================================================
                # TIMEOUT
                # =================================================

                if result_type == "TIMEOUT":

                    raise Exception(
                        "Claim search result timeout"
                    )

                # =================================================
                # PROCESS RESULTS
                # =================================================

                total_results = len(
                    result_links
                )

                if total_results == 0:

                    raise Exception(
                        "UHC returned no claim result links."
                    )

                # Fresh list of result #2, #3 ... rows for THIS input row.
                extra_result_rows[index] = []

                result_errors = []

                for result_index, claim_info in enumerate(
                    result_links,
                    start=1
                ):

                    claim_number = excel_value(
                        claim_info.get(
                            "_claim_number",
                            ""
                        )
                    )

                    result_kind = excel_value(
                        claim_info.get(
                            "_result_type",
                            ""
                        )
                    )

                    result_status = (
                        excel_value(
                            claim_info.get(
                                "Status"
                            )
                        )
                        or
                        excel_value(
                            claim_info.get(
                                "claimStatus"
                            )
                        )
                    )

                    print()
                    print(
                        "-" * 80
                    )

                    print(
                        f"RESULT "
                        f"{result_index} / "
                        f"{total_results}"
                    )

                    print(
                        f"Claim Number: "
                        f"{claim_number}"
                    )

                    print(
                        f"Result Type: "
                        f"{result_kind}"
                    )

                    print(
                        f"Status: "
                        f"{result_status}"
                    )

                    print(
                        "-" * 80
                    )

                    # =============================================
                    # EACH RESULT IS PROCESSED INDEPENDENTLY.
                    # A problem in result 2 must NOT drop result 3.
                    # =============================================

                    try:

                        # =========================================
                        # RESULT 2+
                        # BACK TO THE RESULTS LIST (fast), or
                        # RETURN TO CLAIMS AND SEARCH AGAIN (fallback)
                        # =========================================

                        mark_progress()

                        if result_index > 1:

                            # FAST PATH: browser Back to the results list.
                            # (No Claims menu + no typing the search again.)
                            refreshed = go_back_to_results(
                                driver,
                                claim_info
                            )

                            if refreshed is None:

                                print(
                                    "Fast Back not available - "
                                    "re-running the claim search."
                                )

                                if not return_to_claims(
                                    driver
                                ):

                                    raise Exception(
                                        "Unable to return to Claims "
                                        "before processing result "
                                        f"{result_index}."
                                    )

                                enter_claim_search_details(
                                    driver,
                                    member_id,
                                    dob,
                                    from_dos,
                                    to_dos
                                )

                                if body_has_input_error(
                                    get_body_text(
                                        driver
                                    )
                                ):

                                    raise Exception(
                                        "UHC returned an error while "
                                        "re-running the claim search "
                                        f"for result {result_index}."
                                    )

                                refreshed_type, refreshed_links = (
                                    wait_for_all_claim_results(
                                        driver,
                                        search_args
                                    )
                                )

                                if (
                                    refreshed_type
                                    !=
                                    "CLAIM_FOUND"
                                ):

                                    raise Exception(
                                        "Unable to reload claim "
                                        "results for result "
                                        f"{result_index}."
                                    )

                                # Locate THIS result by position
                                # (never "first match by claim number").
                                refreshed = pick_refreshed_result(
                                    refreshed_links,
                                    claim_info
                                )

                                if refreshed is None:

                                    raise Exception(
                                        f"Claim result "
                                        f"{claim_number} "
                                        f"(result {result_index}) "
                                        "was not found after "
                                        "returning to Claims."
                                    )


                            claim_info = refreshed

                        # =========================================
                        # RESULT SEED
                        # =========================================

                        result_seed = (
                            extract_result_data_from_href(
                                claim_info
                            )
                        )

                        result_seed[
                            "Result Sequence"
                        ] = str(
                            result_index
                        )

                        result_seed[
                            "Result Type"
                        ] = result_kind

                        track_extracted_fields(
                            tracking_rows,
                            input_row_number,
                            row,
                            result_seed,
                            "Search Result",
                            "UHC Claims Search",
                            "In Progress",
                            ""
                        )

                        # =========================================
                        # CLICK CLAIM
                        # =========================================

                        click_claim_result_by_href(
                            driver,
                            claim_info.get(
                                "_href",
                                ""
                            ),
                            claim_number,
                            claim_info
                        )

                        # =========================================
                        # DETAIL EXTRACTION
                        # =========================================

                        details = extract_claim_details(
                            driver,
                            claim_info
                        )

                        details[
                            "Result Sequence"
                        ] = str(
                            result_index
                        )

                        details[
                            "Result Type"
                        ] = classify_claim_result(
                            claim_info
                        )

                        details[
                            "Bot Status"
                        ] = "Completed"

                        details[
                            "Bot Error"
                        ] = ""

                        if not details.get(
                            "UHC Claim Number"
                        ):

                            details[
                                "UHC Claim Number"
                            ] = claim_number

                        # Always retain exact result number.
                        if claim_number:

                            details[
                                "UHC Claim Number"
                            ] = claim_number

                        # =========================================
                        # AR NOTES (last column)
                        # =========================================

                        details[
                            "AR Notes"
                        ] = build_ar_note(
                            details,
                            row
                        )

                        # =========================================
                        # MAIN OUTPUT - ONE ROW PER RESULT
                        #
                        #   result 1   -> the input row itself
                        #   result 2+  -> its own row right below
                        # =========================================

                        if result_index == 1:

                            update_excel_row(
                                df,
                                index,
                                details
                            )

                            # Whole input claim is only "Completed"
                            # after ALL its results are captured.
                            df.at[
                                index,
                                "Bot Status"
                            ] = "In Progress"

                        else:

                            extra_result_rows[
                                index
                            ].append(
                                build_result_output_row(
                                    df,
                                    index,
                                    details
                                )
                            )

                        # =========================================
                        # FIELD TRACKING
                        # =========================================

                        track_extracted_fields(
                            tracking_rows,
                            input_row_number,
                            row,
                            details,
                            "Claim Detail",
                            "UHC Claim Detail",
                            "Completed",
                            ""
                        )

                        # =========================================
                        # RAW DETAIL VALUES
                        # =========================================

                        detail_values_for_tracking = [
                            value
                            for value, _ in get_detail_cells(
                                driver
                            )
                            if value
                        ]

                        track_raw_detail_rows(
                            raw_detail_rows,
                            input_row_number,
                            row,
                            details[
                                "UHC Claim Number"
                            ],
                            detail_values_for_tracking
                        )

                        # =========================================
                        # ADD CLAIM DETAIL
                        # =========================================

                        extraction_details.append(
                            build_extraction_detail_row(
                                input_row_number,
                                row,
                                details
                            )
                        )

                        # =========================================
                        # MARK SEARCH INPUT COMPLETED
                        # =========================================

                        for tracking_item in tracking_rows:

                            if (
                                tracking_item[
                                    "Input Row"
                                ]
                                ==
                                input_row_number
                                and
                                tracking_item[
                                    "Extraction Stage"
                                ]
                                ==
                                "Search Input"
                                and
                                tracking_item[
                                    "Bot Status"
                                ]
                                ==
                                "In Progress"
                            ):

                                tracking_item[
                                    "Bot Status"
                                ] = "Completed"

                        mark_progress()

                        print(
                            f"Result {result_index} completed: "
                            f"{details.get('UHC Claim Number', '')}"
                        )

                    except Exception as result_exc:

                        # =========================================
                        # THIS RESULT FAILED - RECORD IT AND
                        # CONTINUE WITH THE NEXT RESULT.
                        # =========================================

                        result_error = str(
                            result_exc
                        )

                        print()
                        print(
                            f"ERROR ON RESULT {result_index} "
                            f"({claim_number}): "
                            f"{result_error}"
                        )

                        result_errors.append(
                            f"Result {result_index}"
                            f" ({claim_number}): "
                            f"{result_error}"
                        )

                        failed_detail = make_failed_detail_row(
                            input_row_number,
                            row,
                            result_error,
                            search_data,
                            str(
                                result_index
                            ),
                            claim_number
                        )

                        extraction_details.append(
                            failed_detail
                        )

                        if result_index == 1:

                            update_excel_row(
                                df,
                                index,
                                failed_detail
                            )

                        else:

                            extra_result_rows[
                                index
                            ].append(
                                build_result_output_row(
                                    df,
                                    index,
                                    failed_detail
                                )
                            )

                        track_extracted_fields(
                            tracking_rows,
                            input_row_number,
                            row,
                            failed_detail,
                            "Claim Detail",
                            "UHC Claim Detail",
                            "Failed",
                            result_error
                        )

                        try:

                            close_error_popup(
                                driver
                            )

                        except Exception:

                            pass

                    # =============================================
                    # SAVE AFTER EACH RESULT
                    # =============================================

                    save_progress(
                        df,
                        output_excel_file
                    )

                    save_extraction_workbook(
                        tracking_rows,
                        raw_detail_rows,
                        extraction_details,
                        extraction_excel_file
                    )

                # =================================================
                # ALL RESULTS PROCESSED
                # =================================================

                if result_errors:

                    set_row_error(
                        df,
                        index,
                        "Failed",
                        " | ".join(
                            result_errors
                        )
                    )

                    df.at[
                        index,
                        PROCESSING_STATUS_COLUMN
                    ] = PROCESSING_FAILED

                    schedule_row_retry(
                        index,
                        " | ".join(
                            result_errors
                        )
                    )

                else:

                    set_row_error(
                        df,
                        index,
                        "Completed",
                        ""
                    )

                    df.at[
                        index,
                        PROCESSING_STATUS_COLUMN
                    ] = PROCESSING_PROCESSED

                # =================================================
                # FIND FIRST RESULT FOR MAIN OUTPUT
                # =================================================

                first_result_rows = [

                    item

                    for item
                    in extraction_details

                    if (
                        item.get(
                            "Input Row"
                        )
                        ==
                        input_row_number

                        and

                        item.get(
                            "Result Sequence"
                        )
                        ==
                        "1"
                    )
                ]

                if first_result_rows:

                    first = first_result_rows[-1]

                    for field in [

                        "UHC Claim Number",

                        "Claim Status",

                        "StatusDefinitions",

                        "Processed Date",

                        "Check Date",

                        "Patient Name",

                        "From DOS",

                        "To DOS",

                        "CPT Code",

                        "Billed Amount",

                        "Paid Amount",

                        "UHC Member ID",

                        "Patient Account Number",

                        "Remark Code",

                        "CARC",

                        "Total Paid",

                        "UHC Check Number",

                        "Check Amount",

                        "AR Notes"
                    ]:

                        if field in df.columns:

                            df.at[
                                index,
                                field
                            ] = excel_value(
                                first.get(
                                    field,
                                    ""
                                )
                            )

                # =================================================
                # SAVE
                # =================================================

                save_progress(
                    df,
                    output_excel_file
                )

                save_extraction_workbook(
                    tracking_rows,
                    raw_detail_rows,
                    extraction_details,
                    extraction_excel_file
                )

                print()
                print(
                    f"Input claim "
                    f"{index + 1} completed "
                    f"with "
                    f"{total_results} "
                    f"UHC result(s)."
                )

                # =================================================
                # RETURN TO CLAIMS
                # =================================================

                if not return_to_claims(
                    driver
                ):

                    raise Exception(
                        "Unable to return to Claims "
                        "after completing input row "
                        f"{input_row_number}."
                    )

            # =====================================================
            # INPUT ROW ERROR
            # =====================================================

            except Exception as exc:

                error_message = str(
                    exc
                )

                print()
                print(
                    "!" * 80
                )

                print(
                    f"ERROR PROCESSING INPUT CLAIM "
                    f"{index + 1}"
                )

                print(
                    f"ERROR MESSAGE: "
                    f"{error_message}"
                )

                print(
                    "!" * 80
                )

                try:

                    # =============================================
                    # MAIN OUTPUT ERROR
                    # =============================================

                    df.at[
                        index,
                        "Bot Status"
                    ] = "Failed"

                    df.at[
                        index,
                        "Bot Error"
                    ] = error_message

                    df.at[
                        index,
                        PROCESSING_STATUS_COLUMN
                    ] = PROCESSING_FAILED

                    if not excel_value(
                        df.at[
                            index,
                            "Claim Status"
                        ]
                    ):

                        df.at[
                            index,
                            "Claim Status"
                        ] = (
                            "Processing Error"
                        )

                    if not excel_value(
                        df.at[
                            index,
                            "StatusDefinitions"
                        ]
                    ):

                        df.at[
                            index,
                            "StatusDefinitions"
                        ] = (
                            "Processing Error"
                        )

                    # =============================================
                    # TRACKING ERROR
                    # =============================================

                    for tracking_item in tracking_rows:

                        if (
                            tracking_item[
                                "Input Row"
                            ]
                            ==
                            input_row_number
                        ):

                            tracking_item[
                                "Bot Status"
                            ] = "Failed"

                            tracking_item[
                                "Bot Error"
                            ] = error_message

                    # =============================================
                    # SAVE SEARCH INPUT IF NOT ALREADY TRACKED
                    # =============================================

                    if not any(

                        item[
                            "Input Row"
                        ]
                        ==
                        input_row_number

                        and

                        item[
                            "Extraction Stage"
                        ]
                        ==
                        "Search Input"

                        for item in tracking_rows
                    ):

                        track_search_input_fields(
                            tracking_rows,
                            input_row_number,
                            row,
                            search_data,
                            "Failed",
                            error_message
                        )

                    # =============================================
                    # FAILED CLAIM DETAIL
                    # =============================================

                    extraction_details.append(
                        make_failed_detail_row(
                            input_row_number,
                            row,
                            error_message,
                            search_data
                        )
                    )

                    # =============================================
                    # SAVE
                    # =============================================

                    save_progress(
                        df,
                        output_excel_file
                    )

                    save_extraction_workbook(
                        tracking_rows,
                        raw_detail_rows,
                        extraction_details,
                        extraction_excel_file
                    )

                except Exception as save_exc:

                    print(
                        f"Unable to save error tracking: "
                        f"{save_exc}"
                    )

                # =============================================
                # CLOSE ERROR POPUP
                # =============================================

                try:

                    close_error_popup(
                        driver
                    )

                except Exception:

                    pass

                # =============================================
                # RETURN TO CLAIMS
                # =============================================

                try:

                    return_to_claims(
                        driver
                    )

                except Exception:

                    pass

                retry_scheduled = schedule_row_retry(
                    index,
                    error_message
                )

                print(
                    "Current input claim failed."
                )

                print(
                    "Search information and error "
                    "are retained in the single "
                    "Claim Tracking sheet."
                )

                print(
                    "Retrying this claim once more..."
                    if retry_scheduled
                    else "Moving to NEXT CLAIM..."
                )

                continue

        # ========================================================
        # ALL CLAIMS PROCESSED
        # ========================================================

        print()
        print(
            "=" * 80
        )

        print(
            "ALL CLAIMS PROCESSED"
        )

        print(
            "=" * 80
        )

        save_progress(
            df,
            output_excel_file
        )

        save_extraction_workbook(
            tracking_rows,
            raw_detail_rows,
            extraction_details,
            extraction_excel_file
        )

    # ==========================================================
    # FATAL ERROR
    # ==========================================================

    except Exception as exc:

        print()
        print(
            f"FATAL BOT ERROR: {exc}"
        )

        try:

            save_progress(
                df,
                output_excel_file
            )

            save_extraction_workbook(
                tracking_rows,
                raw_detail_rows,
                extraction_details,
                extraction_excel_file
            )

        except Exception:

            pass

    # ==========================================================
    # CLOSE DRIVER
    # ==========================================================

    finally:

        if driver is not None:

            try:

                driver.quit()

            except Exception:

                pass

    # ==========================================================
    # FINAL MESSAGE
    # ==========================================================

    print()
    print(
        f"Final Output Excel:\n"
        f"{output_excel_file}"
    )

    print(
        f"Extraction Tracking Excel:\n"
        f"{extraction_excel_file}"
    )

    show_popup(
        "UHC Claim Status Bot",
        "UHC Claim Status Bot completed.\n\n"
        f"Output Excel:\n"
        f"{output_excel_file}\n\n"
        f"Extraction Tracking Excel:\n"
        f"{extraction_excel_file}\n\n"
        "Only captured Claim Detail information is "
        "stored in the Claim Detail sheet."
    )


# ============================================================
# START
# ============================================================

if __name__ == "__main__":

    main()
