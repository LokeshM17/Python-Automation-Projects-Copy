#!/usr/bin/env python3

"""
ECM Encounter Insurance Mapping Bot
===================================

Workflow:

1. Select input Excel file.
2. Open ECM login page.
3. Login manually.
4. For each Encounter ID:

       Search Encounter ID
              ↓
       Click "E" - Search by Encounter ID
              ↓
       Click patient / encounter result
              ↓
       Click Edit
              ↓
       Read Encounter Status
              ↓
       Read Encounter Sub-Status
              ↓
       Check Primary Responsible Party
              ↓
       ┌────────────────────────────────────────────┐
       │                                            │
       │ ONE insurance                              │
       │     ↓                                      │
       │ Select insurance                            │
       │     ↓                                      │
       │ Enter one space in Billing Remarks         │
       │     ↓                                      │
       │ Save                                       │
       │                                            │
       │ MULTIPLE insurance                         │
       │     ↓                                      │
       │ Do NOT change ECM                           │
       │     ↓                                      │
       │ Record insurance in Excel                  │
       │                                            │
       │ NO insurance                               │
       │     ↓                                      │
       │ Do NOT change ECM                           │
       │     ↓                                      │
       │ Record in Excel                            │
       │                                            │
       └────────────────────────────────────────────┘

5. Move to next encounter.

IMPORTANT:
- No failure screenshots are created.
- Blank Responsible Party is treated as NORMAL.
- Selenium waits are increased.
- Edit/Search clicks have retry handling.
- Insurance dropdown is given additional time to load.
- One insurance = select + save.
- Multiple insurance = Excel only, no save.
- No insurance = Excel only, no save.
- Failed encounter = record FAILED and continue.
- Output Excel is saved after every encounter.
"""

# ============================================================
# IMPORTS
# ============================================================

import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC

from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    ElementClickInterceptedException,
    StaleElementReferenceException,
    ElementNotInteractableException,
    WebDriverException,
)


# ============================================================
# CONFIGURATION
# ============================================================

BASE_URL = "https://ecm.thesnfist.com/login"

HOME_URL = "https://ecm.thesnfist.com/"

# Main Selenium wait
WAIT_TIMEOUT = 60

# Extra wait for search result / search-by-encounter button
SEARCH_TIMEOUT = 60

# Time to wait after page navigation
PAGE_LOAD_PAUSE = 2.0

# Time between encounters
PAUSE_BETWEEN_ROWS = 2.0

# Insurance dropdown polling
DROPDOWN_POLL_INTERVAL = 0.5

# Minimum time to allow insurance options to load
DROPDOWN_MINIMUM_WAIT = 3.0

# Number of stable dropdown checks
DROPDOWN_STABLE_CHECKS = 4

# Number of retries for clicks
CLICK_RETRIES = 3

# Pause between click retries
CLICK_RETRY_PAUSE = 2.0

# Visible Chrome
HEADLESS = False

# Default folder
DEFAULT_FOLDER = (
    r"C:\Users\lmahalingam\Desktop\Personal\Python\Real Project"
    r"\Insurance mapping"
)


# ============================================================
# INPUT EXCEL COLUMN
# ============================================================

COLUMN_MAP = {
    "encounter_id": "Encounter ID",
}


# ============================================================
# ECM SELECTORS
# ============================================================

# Search box
SEL_SEARCH_INPUT = 'input[aria-label="Search"]'

# Search by Encounter ID - E
SEL_SEARCH_BY_ENCOUNTER_BADGE = (
    'span[title="Search by Encounter ID"]'
)

# Search result
SEL_SEARCH_RESULT = "p.mb-0"

# Edit button
SEL_EDIT_BUTTON = (
    'button[data-pendo="encounter-lookover-edit"]'
)

# Encounter Status
SEL_STATUS_DROPDOWN = "#encounterStatus"

# Encounter Sub Status
SEL_SUBSTATUS_DROPDOWN = "#encounterSubStatus"

# Primary Responsible Party
SEL_RESP_PARTY_DROPDOWN = "#primaryRespParty"

# Billing Remarks
SEL_BILLING_REMARKS = "#billingRemarks"

# Save button
SEL_SAVE_BUTTON = (
    'button[data-pendo="encounter-create-save"]'
)


# ============================================================
# FILE PICKER
# ============================================================

def choose_input_file() -> Path:
    """
    Opens Windows file picker to select input Excel file.
    """

    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()

        root.attributes(
            "-topmost",
            True
        )

        path = filedialog.askopenfilename(
            title="Select Encounter Excel File",
            initialdir=DEFAULT_FOLDER,
            filetypes=[
                (
                    "Excel files",
                    "*.xlsx *.xls"
                ),
                (
                    "All files",
                    "*.*"
                ),
            ],
        )

        root.destroy()

        if not path:
            print(
                "No file selected. Exiting."
            )

            sys.exit(1)

        return Path(path)

    except Exception as exc:

        print(
            "File picker unavailable."
        )

        print(
            f"Reason: {exc}"
        )

        path = input(
            "Enter the full path to your input Excel file: "
        ).strip()

        if not path:
            print(
                "No file path entered. Exiting."
            )

            sys.exit(1)

        return Path(path)


# ============================================================
# LOAD EXCEL
# ============================================================

def load_encounters(
    path: Path
) -> pd.DataFrame:

    if not path.exists():

        raise FileNotFoundError(
            f"Input Excel file not found:\n{path}"
        )

    print(
        "\nReading input Excel..."
    )

    df = pd.read_excel(
        path,
        dtype=str
    )

    # Clean column names
    df.columns = [
        str(column).strip()
        for column in df.columns
    ]

    required_columns = list(
        COLUMN_MAP.values()
    )

    missing_columns = [
        column
        for column in required_columns
        if column not in df.columns
    ]

    if missing_columns:

        raise ValueError(
            "\nInput spreadsheet is missing "
            f"column(s): {missing_columns}\n\n"
            f"Available columns:\n"
            f"{list(df.columns)}"
        )

    # Remove blank Encounter IDs
    df = df[
        df[
            COLUMN_MAP["encounter_id"]
        ]
        .fillna("")
        .astype(str)
        .str.strip()
        != ""
    ].copy()

    # Reset row index
    df.reset_index(
        drop=True,
        inplace=True
    )

    return df


# ============================================================
# BUILD CHROME DRIVER
# ============================================================

def build_driver():

    options = webdriver.ChromeOptions()

    if HEADLESS:

        options.add_argument(
            "--headless=new"
        )

    options.add_argument(
        "--start-maximized"
    )

    options.add_argument(
        "--disable-notifications"
    )

    options.add_argument(
        "--disable-popup-blocking"
    )

    options.add_argument(
        "--disable-infobars"
    )

    options.add_argument(
        "--disable-blink-features=AutomationControlled"
    )

    driver = webdriver.Chrome(
        options=options
    )

    # Browser page-load timeout
    driver.set_page_load_timeout(
        WAIT_TIMEOUT
    )

    return driver


# ============================================================
# WAIT HELPERS
# ============================================================

def wait_visible(
    driver,
    css,
    timeout=WAIT_TIMEOUT
):
    """
    Wait until element is visible.
    """

    return WebDriverWait(
        driver,
        timeout
    ).until(
        EC.visibility_of_element_located(
            (
                By.CSS_SELECTOR,
                css
            )
        )
    )


def wait_present(
    driver,
    css,
    timeout=WAIT_TIMEOUT
):
    """
    Wait until element exists in DOM.
    """

    return WebDriverWait(
        driver,
        timeout
    ).until(
        EC.presence_of_element_located(
            (
                By.CSS_SELECTOR,
                css
            )
        )
    )


def wait_clickable(
    driver,
    css,
    timeout=WAIT_TIMEOUT
):
    """
    Wait until element is clickable.
    """

    return WebDriverWait(
        driver,
        timeout
    ).until(
        EC.element_to_be_clickable(
            (
                By.CSS_SELECTOR,
                css
            )
        )
    )


# ============================================================
# SAFE CLICK
# ============================================================

def safe_click(
    driver,
    element
):
    """
    Scroll element into view and click it.

    If normal Selenium click is intercepted,
    JavaScript click is used as fallback.
    """

    try:

        driver.execute_script(
            """
            arguments[0].scrollIntoView({
                block: 'center',
                inline: 'center'
            });
            """,
            element
        )

        time.sleep(0.3)

    except Exception:
        pass

    try:

        element.click()

    except (
        ElementClickInterceptedException,
        ElementNotInteractableException,
    ):

        driver.execute_script(
            "arguments[0].click();",
            element
        )


# ============================================================
# RETRY CLICK
# ============================================================

def click_with_retry(
    driver,
    css,
    timeout=WAIT_TIMEOUT,
    description="element"
):
    """
    Wait and click an element with retries.
    """

    last_error = None

    for attempt in range(
        1,
        CLICK_RETRIES + 1
    ):

        try:

            print(
                f"    Waiting for {description} "
                f"(attempt {attempt}/{CLICK_RETRIES})..."
            )

            element = wait_clickable(
                driver,
                css,
                timeout
            )

            safe_click(
                driver,
                element
            )

            return True

        except (
            TimeoutException,
            StaleElementReferenceException,
            ElementClickInterceptedException,
            ElementNotInteractableException,
            WebDriverException,
        ) as exc:

            last_error = exc

            print(
                f"    {description} click attempt "
                f"{attempt} failed: {type(exc).__name__}"
            )

            if attempt < CLICK_RETRIES:

                print(
                    f"    Waiting {CLICK_RETRY_PAUSE} "
                    "seconds before retry..."
                )

                time.sleep(
                    CLICK_RETRY_PAUSE
                )

    raise last_error


# ============================================================
# RESET TO HOME
# ============================================================

def reset_to_home(driver):

    print(
        "    Opening ECM home page..."
    )

    driver.get(
        HOME_URL
    )

    # Give ECM time to render
    time.sleep(
        PAGE_LOAD_PAUSE
    )

    wait_visible(
        driver,
        SEL_SEARCH_INPUT,
        WAIT_TIMEOUT
    )

    print(
        "    ECM home page loaded."
    )

    time.sleep(
        1.0
    )


# ============================================================
# SEARCH ENCOUNTER
# ============================================================

def search_encounter(
    driver,
    encounter_id
):

    print(
        f"    Entering Encounter ID: "
        f"{encounter_id}"
    )

    search_box = wait_visible(
        driver,
        SEL_SEARCH_INPUT,
        WAIT_TIMEOUT
    )

    safe_click(
        driver,
        search_box
    )

    search_box.clear()

    search_box.send_keys(
        encounter_id
    )

    # Allow Angular search to start
    time.sleep(
        1.5
    )

    print(
        "    Waiting for Search by Encounter ID..."
    )

    # IMPORTANT:
    # Old code had only 10 seconds here.
    # Now using 60 seconds.
    click_with_retry(
        driver,
        SEL_SEARCH_BY_ENCOUNTER_BADGE,
        SEARCH_TIMEOUT,
        "Search by Encounter ID"
    )

    # Allow search results to render
    time.sleep(
        2.0
    )


# ============================================================
# OPEN SEARCH RESULT
# ============================================================

def open_encounter_result(
    driver,
    encounter_id
):

    print(
        "    Waiting for search result..."
    )

    def find_result(d):

        try:

            elements = d.find_elements(
                By.CSS_SELECTOR,
                SEL_SEARCH_RESULT
            )

            for element in elements:

                try:

                    if not element.is_displayed():
                        continue

                    text = (
                        element.text
                        or ""
                    ).strip()

                    if not text:
                        continue

                    # No records
                    if (
                        "no records"
                        in text.lower()
                    ):

                        return "NO_RECORDS"

                    # Return first visible result
                    return element

                except StaleElementReferenceException:

                    continue

            return False

        except Exception:

            return False

    try:

        result = WebDriverWait(
            driver,
            SEARCH_TIMEOUT
        ).until(
            find_result
        )

    except TimeoutException:

        raise RuntimeError(
            "Search result did not appear "
            f"within {SEARCH_TIMEOUT} seconds "
            f"for Encounter ID {encounter_id}"
        )

    if result == "NO_RECORDS":

        raise RuntimeError(
            "No records found for Encounter ID "
            f"{encounter_id}"
        )

    print(
        f"    Search result: "
        f"{result.text.strip()!r}"
    )

    safe_click(
        driver,
        result
    )

    # Allow encounter page to load
    time.sleep(
        2.0
    )


# ============================================================
# CLICK EDIT
# ============================================================

def click_edit(driver):

    print(
        "    Clicking Edit..."
    )

    click_with_retry(
        driver,
        SEL_EDIT_BUTTON,
        WAIT_TIMEOUT,
        "Edit button"
    )

    # Allow Edit page to begin loading
    time.sleep(
        2.0
    )


# ============================================================
# WAIT FOR EDIT FORM
# ============================================================

def wait_for_edit_form(driver):

    print(
        "    Waiting for Edit screen..."
    )

    # Status
    wait_visible(
        driver,
        SEL_STATUS_DROPDOWN,
        WAIT_TIMEOUT
    )

    # Sub-status
    wait_visible(
        driver,
        SEL_SUBSTATUS_DROPDOWN,
        WAIT_TIMEOUT
    )

    # Responsible Party
    wait_visible(
        driver,
        SEL_RESP_PARTY_DROPDOWN,
        WAIT_TIMEOUT
    )

    # Billing Remarks
    wait_visible(
        driver,
        SEL_BILLING_REMARKS,
        WAIT_TIMEOUT
    )

    print(
        "    Edit screen loaded."
    )

    # Extra time for Angular data
    time.sleep(
        1.5
    )


# ============================================================
# READ DROPDOWN TEXT
# ============================================================

def read_dropdown_text(
    driver,
    css
):

    element = wait_visible(
        driver,
        css,
        WAIT_TIMEOUT
    )

    select = Select(
        element
    )

    try:

        selected_option = (
            select.first_selected_option
        )

        return (
            selected_option.text
            or ""
        ).strip()

    except NoSuchElementException:

        # Blank dropdown is valid
        return ""

    except StaleElementReferenceException:

        # Re-read once
        element = wait_visible(
            driver,
            css,
            WAIT_TIMEOUT
        )

        select = Select(
            element
        )

        try:

            selected_option = (
                select.first_selected_option
            )

            return (
                selected_option.text
                or ""
            ).strip()

        except NoSuchElementException:

            return ""


# ============================================================
# READ CURRENT RESPONSIBLE PARTY SAFELY
# ============================================================

def read_current_responsible_party(
    driver
):
    """
    Reads the current Responsible Party.

    IMPORTANT:
    A blank Responsible Party is NORMAL.

    Selenium can throw:
        NoSuchElementException:
        No options are selected

    when the select has no selected option.

    That is NOT treated as an error.
    """

    dropdown_element = wait_visible(
        driver,
        SEL_RESP_PARTY_DROPDOWN,
        WAIT_TIMEOUT
    )

    select = Select(
        dropdown_element
    )

    try:

        current_option = (
            select.first_selected_option
        )

        current_value = (
            current_option.get_attribute(
                "value"
            )
            or ""
        ).strip()

        current_text = (
            current_option.text
            or ""
        ).strip()

        return {
            "value": current_value,
            "text": current_text,
        }

    except NoSuchElementException:

        print(
            "    Current Responsible Party: "
            "'<blank / no selection>'"
        )

        return {
            "value": "",
            "text": "",
        }

    except StaleElementReferenceException:

        # Re-read the dropdown once
        dropdown_element = wait_visible(
            driver,
            SEL_RESP_PARTY_DROPDOWN,
            WAIT_TIMEOUT
        )

        select = Select(
            dropdown_element
        )

        try:

            current_option = (
                select.first_selected_option
            )

            current_value = (
                current_option.get_attribute(
                    "value"
                )
                or ""
            ).strip()

            current_text = (
                current_option.text
                or ""
            ).strip()

            return {
                "value": current_value,
                "text": current_text,
            }

        except NoSuchElementException:

            print(
                "    Current Responsible Party: "
                "'<blank / no selection>'"
            )

            return {
                "value": "",
                "text": "",
            }


# ============================================================
# GET RESPONSIBLE PARTY OPTIONS
# ============================================================

def get_responsible_party_options(
    driver
):
    """
    Reads all real insurance options.

    The default option:

        Select responsible party

    normally has value=""

    It is ignored.

    Only options with a non-blank value
    are considered real insurance options.

    IMPORTANT:
    The dropdown may initially have only the
    blank/default option while Angular is still
    loading insurance data.

    Therefore we wait for the dropdown to
    stabilize before deciding that there
    are zero insurance options.
    """

    print(
        "    Waiting for insurance options to load..."
    )

    start_time = time.time()

    deadline = (
        start_time
        + WAIT_TIMEOUT
    )

    last_count = -1
    stable_count = 0

    last_options = []

    while time.time() < deadline:

        try:

            dropdown_element = driver.find_element(
                By.CSS_SELECTOR,
                SEL_RESP_PARTY_DROPDOWN
            )

            select = Select(
                dropdown_element
            )

            real_options = []

            for option in select.options:

                try:

                    value = (
                        option.get_attribute(
                            "value"
                        )
                        or ""
                    ).strip()

                    text = (
                        option.text
                        or ""
                    ).strip()

                    # Ignore blank/default option
                    if value:

                        real_options.append(
                            {
                                "value": value,
                                "text": text
                            }
                        )

                except StaleElementReferenceException:

                    continue

            current_count = len(
                real_options
            )

            last_options = real_options

            elapsed = (
                time.time()
                - start_time
            )

            # ------------------------------------------------
            # Options found
            # ------------------------------------------------

            if current_count > 0:

                if current_count == last_count:

                    stable_count += 1

                else:

                    stable_count = 0
                    last_count = current_count

                # Wait until count is stable
                if (
                    stable_count
                    >= DROPDOWN_STABLE_CHECKS
                ):

                    print(
                        f"    Insurance options loaded: "
                        f"{current_count}"
                    )

                    return real_options

            # ------------------------------------------------
            # No options found
            # ------------------------------------------------

            else:

                # Do NOT immediately return [].
                #
                # The ECM page may still be loading
                # insurance data.

                if (
                    elapsed
                    >= DROPDOWN_MINIMUM_WAIT
                ):

                    # Check one more time before
                    # deciding there is no insurance.

                    time.sleep(
                        1.0
                    )

                    try:

                        final_element = driver.find_element(
                            By.CSS_SELECTOR,
                            SEL_RESP_PARTY_DROPDOWN
                        )

                        final_select = Select(
                            final_element
                        )

                        final_options = []

                        for option in final_select.options:

                            try:

                                value = (
                                    option.get_attribute(
                                        "value"
                                    )
                                    or ""
                                ).strip()

                                text = (
                                    option.text
                                    or ""
                                ).strip()

                                if value:

                                    final_options.append(
                                        {
                                            "value": value,
                                            "text": text
                                        }
                                    )

                            except StaleElementReferenceException:

                                continue

                        if final_options:

                            print(
                                f"    Insurance options loaded: "
                                f"{len(final_options)}"
                            )

                            return final_options

                    except (
                        NoSuchElementException,
                        StaleElementReferenceException,
                    ):

                        pass

                    # If still empty, return no insurance
                    print(
                        "    No insurance options found."
                    )

                    return []

        except (
            NoSuchElementException,
            StaleElementReferenceException,
        ):

            pass

        time.sleep(
            DROPDOWN_POLL_INTERVAL
        )

    # --------------------------------------------------------
    # Final read after timeout
    # --------------------------------------------------------

    try:

        dropdown_element = wait_visible(
            driver,
            SEL_RESP_PARTY_DROPDOWN,
            WAIT_TIMEOUT
        )

        select = Select(
            dropdown_element
        )

        real_options = []

        for option in select.options:

            try:

                value = (
                    option.get_attribute(
                        "value"
                    )
                    or ""
                ).strip()

                text = (
                    option.text
                    or ""
                ).strip()

                if value:

                    real_options.append(
                        {
                            "value": value,
                            "text": text
                        }
                    )

            except StaleElementReferenceException:

                continue

        if real_options:

            return real_options

    except (
        NoSuchElementException,
        StaleElementReferenceException,
        TimeoutException,
    ):

        pass

    return last_options


# ============================================================
# RESPONSIBLE PARTY WORKFLOW
# ============================================================

def handle_responsible_party(
    driver
):
    """
    Main insurance decision.

    IMPORTANT:

    Blank Responsible Party:
        NORMAL.

    We inspect the dropdown options.

    ONE insurance:
        Select it.

    MULTIPLE insurance:
        Do not select anything.

    ZERO insurance:
        Do nothing.
    """

    print(
        "    Checking Primary Responsible Party..."
    )

    # --------------------------------------------------------
    # Read current selection safely
    # --------------------------------------------------------

    current = read_current_responsible_party(
        driver
    )

    current_value = current["value"]
    current_text = current["text"]

    if current_text:

        print(
            f"    Current Responsible Party: "
            f"{current_text!r}"
        )

    else:

        print(
            "    Current Responsible Party: "
            "'<blank / no selection>'"
        )

    # --------------------------------------------------------
    # Get insurance options
    # --------------------------------------------------------

    real_options = (
        get_responsible_party_options(
            driver
        )
    )

    insurance_names = [
        option["text"]
        for option in real_options
    ]

    print(
        f"    Insurance options found: "
        f"{insurance_names}"
    )

    # ========================================================
    # CASE 1 - ONE INSURANCE
    # ========================================================

    if len(real_options) == 1:

        insurance = real_options[0]

        print(
            "    Exactly ONE insurance found."
        )

        print(
            f"    Insurance: "
            f"{insurance['text']}"
        )

        # ----------------------------------------------------
        # Re-find dropdown because Angular may refresh it
        # ----------------------------------------------------

        dropdown_element = wait_visible(
            driver,
            SEL_RESP_PARTY_DROPDOWN,
            WAIT_TIMEOUT
        )

        select = Select(
            dropdown_element
        )

        # ----------------------------------------------------
        # Verify option still exists
        # ----------------------------------------------------

        option_exists = False

        for option in select.options:

            try:

                option_value = (
                    option.get_attribute(
                        "value"
                    )
                    or ""
                ).strip()

                if option_value == insurance["value"]:

                    option_exists = True
                    break

            except StaleElementReferenceException:

                continue

        if not option_exists:

            raise RuntimeError(
                "The identified insurance option "
                "is no longer available in the "
                "Responsible Party dropdown."
            )

        # ----------------------------------------------------
        # Select insurance
        # ----------------------------------------------------

        print(
            "    Selecting insurance..."
        )

        select.select_by_value(
            insurance["value"]
        )

        # Allow Angular change event
        time.sleep(
            1.0
        )

        # ----------------------------------------------------
        # Verify selection
        # ----------------------------------------------------

        verify_element = wait_visible(
            driver,
            SEL_RESP_PARTY_DROPDOWN,
            WAIT_TIMEOUT
        )

        verify_select = Select(
            verify_element
        )

        try:

            selected_option = (
                verify_select.first_selected_option
            )

        except NoSuchElementException:

            raise RuntimeError(
                "Insurance selection was not retained."
            )

        selected_value = (
            selected_option.get_attribute(
                "value"
            )
            or ""
        ).strip()

        selected_text = (
            selected_option.text
            or ""
        ).strip()

        print(
            f"    Selected insurance: "
            f"{selected_text}"
        )

        if selected_value != insurance["value"]:

            raise RuntimeError(
                "Insurance selection could not "
                "be verified."
            )

        return {
            "status": "ONE",
            "current": current_text,
            "available": insurance_names,
            "selected": selected_text,
            "action": "Single insurance selected"
        }

    # ========================================================
    # CASE 2 - MULTIPLE INSURANCE
    # ========================================================

    elif len(real_options) > 1:

        print(
            "    MULTIPLE insurance options found."
        )

        print(
            "    ECM will NOT be changed."
        )

        return {
            "status": "MULTIPLE",
            "current": current_text,
            "available": insurance_names,
            "selected": "",
            "action": (
                "Multiple insurance - "
                "details recorded only"
            )
        }

    # ========================================================
    # CASE 3 - NO INSURANCE
    # ========================================================

    else:

        print(
            "    NO insurance options found."
        )

        print(
            "    ECM will NOT be changed."
        )

        return {
            "status": "NONE",
            "current": current_text,
            "available": [],
            "selected": "",
            "action": "No insurance available"
        }


# ============================================================
# BILLING REMARKS
# ============================================================

def enter_dummy_billing_remark(
    driver
):

    print(
        "    Entering one dummy space "
        "in Billing Remarks..."
    )

    remarks = wait_visible(
        driver,
        SEL_BILLING_REMARKS,
        WAIT_TIMEOUT
    )

    remarks.clear()

    # Exactly one space
    remarks.send_keys(
        " "
    )

    # Allow ECM to register input
    time.sleep(
        0.5
    )

    return True


# ============================================================
# SAVE
# ============================================================

def save_encounter(
    driver
):

    print(
        "    Waiting for Save button..."
    )

    save_button = wait_clickable(
        driver,
        SEL_SAVE_BUTTON,
        WAIT_TIMEOUT
    )

    print(
        "    Clicking Save..."
    )

    safe_click(
        driver,
        save_button
    )

    # Allow save request to complete
    time.sleep(
        2.5
    )

    print(
        "    Save clicked."
    )


# ============================================================
# PROCESS ONE ENCOUNTER
# ============================================================

def process_row(
    driver,
    row
):

    encounter_id = (
        str(
            row[
                COLUMN_MAP["encounter_id"]
            ]
        )
        .strip()
    )

    result = {

        "Encounter ID":
            encounter_id,

        "Encounter Status":
            "",

        "Encounter Sub-Status":
            "",

        "Responsible Party":
            "",

        "Available Insurance":
            "",

        "Action":
            "",

        "Result":
            "",

        "Error":
            "",

        "Timestamp":
            datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            ),
    }

    try:

        # ====================================================
        # 1. OPEN HOME
        # ====================================================

        reset_to_home(
            driver
        )

        # ====================================================
        # 2. SEARCH ENCOUNTER
        # ====================================================

        search_encounter(
            driver,
            encounter_id
        )

        # ====================================================
        # 3. CLICK PATIENT / ENCOUNTER RESULT
        # ====================================================

        open_encounter_result(
            driver,
            encounter_id
        )

        # ====================================================
        # 4. CLICK EDIT
        # ====================================================

        click_edit(
            driver
        )

        # ====================================================
        # 5. WAIT FOR EDIT SCREEN
        # ====================================================

        wait_for_edit_form(
            driver
        )

        # ====================================================
        # 6. READ ENCOUNTER STATUS
        # ====================================================

        status = read_dropdown_text(
            driver,
            SEL_STATUS_DROPDOWN
        )

        result[
            "Encounter Status"
        ] = status

        print(
            f"    Encounter Status: "
            f"{status!r}"
        )

        # ====================================================
        # 7. READ ENCOUNTER SUB STATUS
        # ====================================================

        sub_status = read_dropdown_text(
            driver,
            SEL_SUBSTATUS_DROPDOWN
        )

        result[
            "Encounter Sub-Status"
        ] = sub_status

        print(
            f"    Encounter Sub-Status: "
            f"{sub_status!r}"
        )

        # ====================================================
        # 8. CHECK INSURANCE
        # ====================================================

        party = handle_responsible_party(
            driver
        )

        result[
            "Available Insurance"
        ] = " | ".join(
            party["available"]
        )

        result[
            "Action"
        ] = party["action"]

        # ====================================================
        # 9. ONE INSURANCE
        # ====================================================

        if party["status"] == "ONE":

            result[
                "Responsible Party"
            ] = party["selected"]

            print(
                "    One insurance available."
            )

            print(
                "    Insurance selected."
            )

            # ------------------------------------------------
            # Enter dummy space
            # ------------------------------------------------

            enter_dummy_billing_remark(
                driver
            )

            # ------------------------------------------------
            # Save
            # ------------------------------------------------

            save_encounter(
                driver
            )

            result[
                "Result"
            ] = (
                "SUCCESS - Single insurance "
                "selected and saved"
            )

        # ====================================================
        # 10. MULTIPLE INSURANCE
        # ====================================================

        elif party["status"] == "MULTIPLE":

            # IMPORTANT:
            #
            # Do NOT select insurance.
            # Do NOT enter billing remarks.
            # Do NOT click Save.

            result[
                "Responsible Party"
            ] = ""

            result[
                "Result"
            ] = (
                "SUCCESS - Multiple insurance; "
                "details recorded only"
            )

            print(
                "    Multiple insurance found."
            )

            print(
                "    No ECM update performed."
            )

        # ====================================================
        # 11. NO INSURANCE
        # ====================================================

        elif party["status"] == "NONE":

            result[
                "Responsible Party"
            ] = ""

            result[
                "Result"
            ] = (
                "SUCCESS - No insurance available"
            )

            print(
                "    No insurance found."
            )

            print(
                "    No ECM update performed."
            )

        # ====================================================
        # 12. SAFETY CHECK
        # ====================================================

        else:

            raise RuntimeError(
                "Unexpected responsible-party "
                "processing result."
            )

    except Exception as exc:

        # ----------------------------------------------------
        # IMPORTANT:
        # NO SCREENSHOT IS CREATED.
        # ----------------------------------------------------

        result[
            "Result"
        ] = "FAILED"

        result[
            "Error"
        ] = (
            f"{type(exc).__name__}: {exc}"
        )

        print(
            f"    ERROR: {result['Error']}"
        )

        print(
            "    No screenshot created."
        )

    return result


# ============================================================
# SAVE RESULTS
# ============================================================

def save_results(
    results,
    output_path
):

    if not results:
        return

    output_df = pd.DataFrame(
        results
    )

    output_df.to_excel(
        output_path,
        index=False
    )


# ============================================================
# PRINT SUMMARY
# ============================================================

def print_final_summary(
    results
):

    total = len(results)

    success_count = sum(
        1
        for result in results
        if str(
            result.get(
                "Result",
                ""
            )
        ).startswith("SUCCESS")
    )

    failed_count = sum(
        1
        for result in results
        if result.get(
            "Result",
            ""
        ) == "FAILED"
    )

    single_count = sum(
        1
        for result in results
        if (
            result.get("Result", "")
            == (
                "SUCCESS - Single insurance "
                "selected and saved"
            )
        )
    )

    multiple_count = sum(
        1
        for result in results
        if (
            result.get("Result", "")
            == (
                "SUCCESS - Multiple insurance; "
                "details recorded only"
            )
        )
    )

    no_insurance_count = sum(
        1
        for result in results
        if (
            result.get("Result", "")
            == (
                "SUCCESS - No insurance available"
            )
        )
    )

    print(
        "\n"
        + "=" * 75
    )

    print(
        "FINAL SUMMARY"
    )

    print(
        "=" * 75
    )

    print(
        f"Total encounters       : {total}"
    )

    print(
        f"Successful             : {success_count}"
    )

    print(
        f"Failed                 : {failed_count}"
    )

    print(
        f"Single insurance      : {single_count}"
    )

    print(
        f"Multiple insurance    : {multiple_count}"
    )

    print(
        f"No insurance          : {no_insurance_count}"
    )

    print(
        "=" * 75
    )


# ============================================================
# MAIN
# ============================================================

def main():

    # ========================================================
    # SELECT INPUT FILE
    # ========================================================

    input_path = choose_input_file()

    print(
        "\nInput Excel:"
    )

    print(
        input_path
    )

    # ========================================================
    # LOAD INPUT
    # ========================================================

    df = load_encounters(
        input_path
    )

    print(
        f"\nFound {len(df)} encounter(s) "
        "to process."
    )

    # ========================================================
    # OUTPUT DIRECTORY
    # ========================================================

    output_dir = Path(
        DEFAULT_FOLDER
    )

    output_dir.mkdir(
        parents=True,
        exist_ok=True
    )

    # ========================================================
    # OUTPUT FILE
    # ========================================================

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    output_path = (
        output_dir
        / f"{input_path.stem}"
        f"_Encounter_Mapping_"
        f"{timestamp}.xlsx"
    )

    # ========================================================
    # IMPORTANT
    # ========================================================
    #
    # No failure_screenshots folder is created.
    #
    # ========================================================

    print(
        "\nFailure screenshots: DISABLED"
    )

    # ========================================================
    # START CHROME
    # ========================================================

    print(
        "\nStarting Chrome..."
    )

    driver = build_driver()

    results = []

    try:

        # ----------------------------------------------------
        # OPEN LOGIN PAGE
        # ----------------------------------------------------

        print(
            "Opening ECM login page..."
        )

        driver.get(
            BASE_URL
        )

        time.sleep(
            PAGE_LOAD_PAUSE
        )

        # ----------------------------------------------------
        # MANUAL LOGIN
        # ----------------------------------------------------

        input(
            "\n"
            "====================================================\n"
            "MANUAL LOGIN REQUIRED\n"
            "====================================================\n"
            "\n"
            "1. Log in to ECM in the Chrome window.\n"
            "2. Handle any popup if required.\n"
            "3. Make sure you are on the normal ECM screen.\n"
            "4. Return to this CMD window.\n"
            "5. Press ENTER to start the bot.\n"
            "\n"
            "Press ENTER when ready..."
        )

        # ====================================================
        # PROCESS EACH ROW
        # ====================================================

        total_rows = len(df)

        for index, row in df.iterrows():

            encounter_id = (
                str(
                    row[
                        COLUMN_MAP[
                            "encounter_id"
                        ]
                    ]
                )
                .strip()
            )

            print(
                "\n"
                + "=" * 75
            )

            print(
                f"[{index + 1}/{total_rows}]"
            )

            print(
                f"Processing Encounter ID: "
                f"{encounter_id}"
            )

            print(
                "=" * 75
            )

            # ------------------------------------------------
            # PROCESS
            # ------------------------------------------------

            row_result = process_row(
                driver,
                row
            )

            results.append(
                row_result
            )

            # ------------------------------------------------
            # SAVE PROGRESS AFTER EVERY ENCOUNTER
            # ------------------------------------------------

            try:

                save_results(
                    results,
                    output_path
                )

                print(
                    "\n    Progress saved:"
                )

                print(
                    f"    {output_path}"
                )

            except Exception as save_error:

                print(
                    "\n    WARNING:"
                )

                print(
                    "    Could not save progress Excel."
                )

                print(
                    f"    Reason: {save_error}"
                )

            # ------------------------------------------------
            # RESULT
            # ------------------------------------------------

            print(
                f"\n    Final result: "
                f"{row_result['Result']}"
            )

            if row_result["Error"]:

                print(
                    f"    Error: "
                    f"{row_result['Error']}"
                )

            # ------------------------------------------------
            # PAUSE BEFORE NEXT ENCOUNTER
            # ------------------------------------------------

            if index < total_rows - 1:

                print(
                    f"\n    Waiting "
                    f"{PAUSE_BETWEEN_ROWS} "
                    "seconds before next encounter..."
                )

                time.sleep(
                    PAUSE_BETWEEN_ROWS
                )

        # ====================================================
        # FINISHED
        # ====================================================

        print_final_summary(
            results
        )

        print(
            "\nOutput Excel:"
        )

        print(
            output_path
        )

        print(
            "\nAll encounters have been processed."
        )

        print(
            "No failure screenshots were created."
        )

    finally:

        print(
            "\nClosing Chrome..."
        )

        try:

            driver.quit()

        except Exception:

            pass


# ============================================================
# PROGRAM START
# ============================================================

if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print(
            "\n\nBot stopped by user."
        )

        sys.exit(0)

    except Exception:

        print(
            "\n"
            "===================================================="
        )

        print(
            "BOT STOPPED DUE TO AN UNEXPECTED ERROR"
        )

        print(
            "===================================================="
        )

        traceback.print_exc()

        sys.exit(1)
