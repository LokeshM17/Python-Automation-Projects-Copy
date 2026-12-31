import os
import sys
import time
import traceback
from datetime import datetime

import pandas as pd

import tkinter as tk
from tkinter import filedialog, messagebox

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    WebDriverException
)


# ============================================================
# CONFIGURATION
# ============================================================

NJMMIS_LOGIN_URL = (
    "https://www.njmmis.com/login.aspx?ReturnUrl=%2fmevs.aspx"
)

WAIT_TIME = 60
RESULT_WAIT_TIME = 60
SHORT_WAIT = 1


# ============================================================
# FINAL EXCEL COLUMNS
# ============================================================

FINAL_COLUMNS = [

    # --------------------------------------------------------
    # INPUT PATIENT INFORMATION
    # --------------------------------------------------------

    "Patient_Id",
    "Claim_Id",
    "First_Name",
    "Last_Name",
    "SSN",
    "Middle_Initial",
    "DOB",
    "Medicaid_Id",
    "Begin_Date",
    "End_Date",

    # --------------------------------------------------------
    # STATUS
    # --------------------------------------------------------

    "Status",

    # --------------------------------------------------------
    # NJMMIS RESULT
    # --------------------------------------------------------

    "Result_First_Name",
    "Result_Last_Name",
    "Result_Recipient_Id",
    "Result_DOB",
    "Result_Begin_Date",
    "Result_End_Date",
    "Result_Medicaid_Id",

    # --------------------------------------------------------
    # ERROR
    # --------------------------------------------------------

    "Error",

    # --------------------------------------------------------
    # OPTIONAL INPUT
    # --------------------------------------------------------

    "CCN",
    "SBI",

    # --------------------------------------------------------
    # MANAGED CARE
    # --------------------------------------------------------

    "MCO_Name",
    "MCO_Phone",
    "MCO_Begin_Date",
    "MCO_End_Date",
    "MCO_Patient_Id",

    # --------------------------------------------------------
    # MEDICARE PART A
    # --------------------------------------------------------

    "Medicare_Part_A_MBI",
    "Medicare_Part_A_Begin_Date",
    "Medicare_Part_A_End_Date",

    # --------------------------------------------------------
    # MEDICARE PART B
    # --------------------------------------------------------

    "Medicare_Part_B_MBI",
    "Medicare_Part_B_Begin_Date",
    "Medicare_Part_B_End_Date",
]


# ============================================================
# REQUIRED INPUT COLUMNS
# ============================================================

REQUIRED_INPUT_COLUMNS = [

    "First_Name",
    "Last_Name",
    "DOB",
    "Medicaid_Id",
    "Begin_Date",
    "End_Date",

]


# ============================================================
# OPTIONAL INPUT COLUMNS
# ============================================================

OPTIONAL_INPUT_COLUMNS = [

    "Patient_Id",
    "Claim_Id",
    "SSN",
    "Middle_Initial",
    "CCN",
    "SBI",

]


# ============================================================
# NJMMIS VALIDATION OPTIONS
#
# OPTION 1 -> Name + DOB
# OPTION 2 -> SSN + DOB
# OPTION 3 -> Recipient ID
# OPTION 4 -> Name + SSN
# OPTION 5 -> CCN + DOB
# ============================================================

VALIDATION_OPTIONS = [

    {
        "number": 1,
        "name": "Name + DOB",
        "radio_id": "rblParams_2",
    },

    {
        "number": 2,
        "name": "SSN + DOB",
        "radio_id": "rblParams_1",
    },

    {
        "number": 3,
        "name": "Recipient ID",
        "radio_id": "rblParams_0",
    },

    {
        "number": 4,
        "name": "Name + SSN",
        "radio_id": "rblParams_3",
    },

    {
        "number": 5,
        "name": "CCN + DOB",
        "radio_id": "rblParams_4",
    },

]


# ============================================================
# RESULT PAGE IDS
# ============================================================

RESULT_FIELDS = {

    "Result_Last_Name":
        "MevsResultsHeader1_lblLName",

    "Result_First_Name":
        "MevsResultsHeader1_lblFName",

    "Result_Recipient_Id":
        "MevsResultsHeader1_lblRecipId",

    "Result_DOB":
        "MevsResultsHeader1_lblDOB",

    "Result_Begin_Date":
        "MevsMedicaidEligData1_lblBeginDate",

    "Result_End_Date":
        "MevsMedicaidEligData1_lblEndDate",

    "Result_Medicaid_Id":
        "MevsMedicaidEligData1_lblRecipId",

}


# ============================================================
# MCO HTML IDS
# ============================================================

MCO_IDS = {

    "MCO_Name":
        "MevsMedicaidManagedCareEnrollData1_1_lblMcoName",

    "MCO_Phone":
        "MevsMedicaidManagedCareEnrollData1_1_lblMcoNum",

    "MCO_Begin_Date":
        "MevsMedicaidManagedCareEnrollData1_1_lblBeginDate",

    "MCO_End_Date":
        "MevsMedicaidManagedCareEnrollData1_1_lblEndDate",

    "MCO_Patient_Id":
        "MevsMedicaidManagedCareEnrollData1_1_lblPatientId",

}


# ============================================================
# MEDICARE PART A HTML IDS
# ============================================================

MEDICARE_PART_A_IDS = {

    "Medicare_Part_A_MBI":
        "MevsMedicarePartAData1_lblHicNum",

    "Medicare_Part_A_Begin_Date":
        "MevsMedicarePartAData1_lblBeginDate",

    "Medicare_Part_A_End_Date":
        "MevsMedicarePartAData1_lblEndDate",

}


# ============================================================
# MEDICARE PART B HTML IDS
# ============================================================

MEDICARE_PART_B_IDS = {

    "Medicare_Part_B_MBI":
        "MevsMedicarePartBData1_lblHicNum",

    "Medicare_Part_B_Begin_Date":
        "MevsMedicarePartBData1_lblBeginDate",

    "Medicare_Part_B_End_Date":
        "MevsMedicarePartBData1_lblEndDate",

}


# ============================================================
# CREATE TKINTER
# ============================================================

root = tk.Tk()
root.withdraw()


# ============================================================
# SELECT EXCEL FILE
# ============================================================

excel_file = filedialog.askopenfilename(

    title="Select NJMMIS Excel File",

    filetypes=[
        ("Excel Files", "*.xlsx *.xls"),
        ("All Files", "*.*"),
    ],

)

root.destroy()


if not excel_file:

    messagebox.showwarning(
        "NJMMIS Bot",
        "No Excel file selected."
    )

    sys.exit()


print("=" * 75)
print("NJMMIS ELIGIBILITY BOT")
print("=" * 75)
print(f"Excel File: {excel_file}")
print()


# ============================================================
# READ EXCEL
# ============================================================

try:

    df = pd.read_excel(
        excel_file,
        dtype=str
    )

    df = df.fillna("")

except Exception as e:

    messagebox.showerror(
        "Excel Error",
        f"Unable to open Excel file.\n\n{e}"
    )

    sys.exit()


# ============================================================
# CLEAN EXCEL COLUMN NAMES
# ============================================================

df.columns = [

    str(column)
    .strip()

    for column in df.columns

]


# ============================================================
# SUPPORT OLD HEADER NAMES
#
# This allows the bot to automatically convert old headers
# if an older Excel file is selected.
# ============================================================

HEADER_ALIASES = {

    "Patient Id":
        "Patient_Id",

    "Patient ID":
        "Patient_Id",

    "Claim id":
        "Claim_Id",

    "Claim ID":
        "Claim_Id",

    "First Name":
        "First_Name",

    "Last Name":
        "Last_Name",

    "Middle Initial":
        "Middle_Initial",

    "Medicaid ID":
        "Medicaid_Id",

    "Begin Date":
        "Begin_Date",

    "End Date":
        "End_Date",

    "Result First Name":
        "Result_First_Name",

    "Result Last Name":
        "Result_Last_Name",

    "Result Recipient ID":
        "Result_Recipient_Id",

    "Result DOB":
        "Result_DOB",

    "Result Begin Date":
        "Result_Begin_Date",

    "Result End Date":
        "Result_End_Date",

    "Result Medicaid ID":
        "Result_Medicaid_Id",

    "Processed Date":
        "Processed_Date",

}


for old_name, new_name in HEADER_ALIASES.items():

    if old_name in df.columns:

        if new_name not in df.columns:

            df.rename(
                columns={
                    old_name: new_name
                },
                inplace=True
            )


# ============================================================
# CHECK REQUIRED COLUMNS
# ============================================================

missing_columns = [

    column

    for column in REQUIRED_INPUT_COLUMNS

    if column not in df.columns

]


if missing_columns:

    messagebox.showerror(

        "Missing Excel Columns",

        "The following Excel columns are missing:\n\n"
        + "\n".join(missing_columns)

        + "\n\nPlease use the exact underscore headers."

    )

    sys.exit()


# ============================================================
# CREATE OPTIONAL INPUT COLUMNS IF MISSING
# ============================================================

for column in OPTIONAL_INPUT_COLUMNS:

    if column not in df.columns:

        df[column] = ""


# ============================================================
# CREATE FINAL OUTPUT COLUMNS
# ============================================================

for column in FINAL_COLUMNS:

    if column not in df.columns:

        df[column] = ""


# ============================================================
# REMOVE OLD / UNWANTED COLUMNS
#
# Reorder dataframe so only our required columns remain.
# ============================================================

df = df.reindex(
    columns=FINAL_COLUMNS
)


# ============================================================
# SAVE EXCEL
# ============================================================

def save_excel():

    try:

        df.to_excel(
            excel_file,
            index=False
        )

        print(
            "Excel saved successfully."
        )

    except PermissionError:

        raise PermissionError(

            "The Excel file is currently open.\n"
            "Please close the Excel file and try again."

        )


# ============================================================
# START CHROME
# ============================================================

chrome_options = Options()

# Start maximized
chrome_options.add_argument("--start-maximized")

# Disable Chrome notifications
chrome_options.add_argument("--disable-notifications")

# Disable popup blocking
chrome_options.add_argument("--disable-popup-blocking")

# Reduce Selenium automation detection
chrome_options.add_argument(
    "--disable-blink-features=AutomationControlled"
)

# Disable automation extension indicator
chrome_options.add_experimental_option(
    "excludeSwitches",
    ["enable-automation"]
)

# Prevent Selenium automation extension
chrome_options.add_experimental_option(
    "useAutomationExtension",
    False
)

# Disable infobars where supported
chrome_options.add_argument("--disable-infobars")

# Remove some automation-related Chrome switches
chrome_options.add_experimental_option(
    "excludeSwitches",
    [
        "enable-automation",
        "enable-logging"
    ]
)

# ============================================================
# START CHROME
# ============================================================

try:

    driver = webdriver.Chrome(
        options=chrome_options
    )

    print("Chrome started successfully.")

except Exception as e:

    messagebox.showerror(
        "Chrome Error",
        f"Unable to start Chrome.\n\n{e}"
    )

    raise SystemExit


# ============================================================
# CREATE SELENIUM WAIT
# ============================================================

wait = WebDriverWait(
    driver,
    WAIT_TIME
)

print(
    f"Selenium WebDriverWait initialized: {WAIT_TIME} seconds"
)


# ============================================================
# REDUCE AUTOMATION DETECTION
# ============================================================

try:

    driver.execute_cdp_cmd(
        "Page.addScriptToEvaluateOnNewDocument",
        {
            "source": """
                Object.defineProperty(
                    navigator,
                    'webdriver',
                    {
                        get: () => undefined
                    }
                );
            """
        }
    )

except Exception as e:

    print(
        f"Automation detection configuration warning: {e}"
    )


# ============================================================
# OPEN NJMMIS
# ============================================================

print()
print("Opening NJMMIS...")

try:

    driver.get(
        NJMMIS_LOGIN_URL
    )

except Exception as e:

    messagebox.showerror(
        "NJMMIS Error",
        f"Unable to open NJMMIS.\n\n{e}"
    )

    driver.quit()
    sys.exit()

# ============================================================
# REDUCE AUTOMATION DETECTION
# ============================================================

try:

    driver.execute_cdp_cmd(
        "Page.addScriptToEvaluateOnNewDocument",
        {
            "source": """
                Object.defineProperty(
                    navigator,
                    'webdriver',
                    {
                        get: () => undefined
                    }
                );
            """
        }
    )

except Exception as e:

    print(
        f"Automation detection configuration warning: {e}"
    )


# ============================================================
# OPEN NJMMIS
# ============================================================

print()
print("Opening NJMMIS...")

try:

    driver.get(
        NJMMIS_LOGIN_URL
    )

except Exception as e:

    messagebox.showerror(
        "NJMMIS Error",
        f"Unable to open NJMMIS.\n\n{e}"
    )

    driver.quit()
    sys.exit()


time.sleep(5)


# ============================================================
# MANUAL LOGIN
# ============================================================

messagebox.showinfo(

    "NJMMIS Login",

    "NJMMIS login page is open.\n\n"

    "Please enter your username and password manually "
    "and complete the login.\n\n"

    "After reaching the MEVS search page, click OK."

)


# ============================================================
# WAIT FOR MEVS SEARCH PAGE
# ============================================================

print(
    "Waiting for MEVS search page..."
)

try:

    wait.until(

        EC.presence_of_element_located(

            (
                By.ID,
                "rblParams_2"
            )

        )

    )

    print(
        "MEVS search page detected."
    )

except TimeoutException:

    messagebox.showerror(

        "MEVS Page Not Found",

        "The MEVS search page was not detected.\n\n"

        "Please make sure you are logged in and "
        "the MEVS search page is open."

    )

    driver.quit()
    sys.exit()


# ============================================================
# HELPER - CLEAN VALUE
# ============================================================

def clean_value(value):

    if value is None:

        return ""

    if pd.isna(value):

        return ""

    return str(value).strip()


# ============================================================
# HELPER - GET ELEMENT TEXT
# ============================================================

def get_element_text(
    element_id,
    default=""
):

    try:

        element = driver.find_element(
            By.ID,
            element_id
        )

        value = element.text.strip()

        if value:

            return value

        return default

    except Exception:

        return default


# ============================================================
# HELPER - GET OPTIONAL ELEMENT
#
# If the element does not exist, return blank.
# This is important because MCO / Medicare may not exist.
# ============================================================

def get_optional_element_text(
    element_id
):

    try:

        element = driver.find_element(
            By.ID,
            element_id
        )

        return element.text.strip()

    except Exception:

        return ""


# ============================================================
# HELPER - CLEAR AND TYPE
# ============================================================

def clear_and_type(
    element_id,
    value
):

    value = clean_value(
        value
    )

    element = wait.until(

        EC.presence_of_element_located(

            (
                By.ID,
                element_id
            )

        )

    )

    driver.execute_script(
        "arguments[0].scrollIntoView({block:'center'});",
        element
    )

    element.clear()

    if value:

        element.send_keys(
            value
        )


# ============================================================
# CLEAR ALL SEARCH FIELDS
# ============================================================

def clear_search_fields():

    field_ids = [

        "txtBeginDate",
        "txtEndDate",

        "txtMedicaidNumber",

        "txtFName",
        "txtLName",
        "txtMInit",

        "txtSSN",
        "txtDOB",

        "txtCCN",
        "txtSBI",

    ]


    for field_id in field_ids:

        try:

            element = driver.find_element(
                By.ID,
                field_id
            )

            element.clear()

        except Exception:

            pass


# ============================================================
# ENTER SERVICE DATES
# ============================================================

def enter_service_dates(
    patient
):

    begin_date = clean_value(
        patient.get(
            "Begin_Date",
            ""
        )
    )

    end_date = clean_value(
        patient.get(
            "End_Date",
            ""
        )
    )


    clear_and_type(
        "txtBeginDate",
        begin_date
    )

    clear_and_type(
        "txtEndDate",
        end_date
    )


# ============================================================
# SELECT RADIO BUTTON
# ============================================================

def select_radio_button(
    radio_id
):

    print(
        f"Selecting radio button: {radio_id}"
    )

    radio = wait.until(

        EC.presence_of_element_located(

            (
                By.ID,
                radio_id
            )

        )

    )

    driver.execute_script(
        "arguments[0].click();",
        radio
    )

    time.sleep(
        SHORT_WAIT
    )


# ============================================================
# CHECK WHETHER OPTION HAS REQUIRED DATA
# ============================================================

def option_has_required_data(
    option_number,
    patient
):

    first_name = clean_value(
        patient.get(
            "First_Name",
            ""
        )
    )

    last_name = clean_value(
        patient.get(
            "Last_Name",
            ""
        )
    )

    ssn = clean_value(
        patient.get(
            "SSN",
            ""
        )
    )

    dob = clean_value(
        patient.get(
            "DOB",
            ""
        )
    )

    medicaid_id = clean_value(
        patient.get(
            "Medicaid_Id",
            ""
        )
    )

    ccn = clean_value(
        patient.get(
            "CCN",
            ""
        )
    )


    # --------------------------------------------------------
    # OPTION 1 - NAME + DOB
    # --------------------------------------------------------

    if option_number == 1:

        return bool(
            first_name
            and last_name
            and dob
        )


    # --------------------------------------------------------
    # OPTION 2 - SSN + DOB
    # --------------------------------------------------------

    if option_number == 2:

        return bool(
            ssn
            and dob
        )


    # --------------------------------------------------------
    # OPTION 3 - RECIPIENT ID
    # --------------------------------------------------------

    if option_number == 3:

        return bool(
            medicaid_id
        )


    # --------------------------------------------------------
    # OPTION 4 - NAME + SSN
    # --------------------------------------------------------

    if option_number == 4:

        return bool(
            first_name
            and last_name
            and ssn
        )


    # --------------------------------------------------------
    # OPTION 5 - CCN + DOB
    # --------------------------------------------------------

    if option_number == 5:

        return bool(
            ccn
            and dob
        )


    return False


# ============================================================
# ENTER PATIENT DATA
# ============================================================

def enter_patient_data(
    option_number,
    patient
):

    clear_search_fields()

    enter_service_dates(
        patient
    )


    # --------------------------------------------------------
    # OPTION 1 - NAME + DOB
    # --------------------------------------------------------

    if option_number == 1:

        print(
            "Entering Name + DOB..."
        )

        clear_and_type(
            "txtFName",
            patient.get(
                "First_Name",
                ""
            )
        )

        clear_and_type(
            "txtLName",
            patient.get(
                "Last_Name",
                ""
            )
        )

        clear_and_type(
            "txtMInit",
            patient.get(
                "Middle_Initial",
                ""
            )
        )

        clear_and_type(
            "txtDOB",
            patient.get(
                "DOB",
                ""
            )
        )


    # --------------------------------------------------------
    # OPTION 2 - SSN + DOB
    # --------------------------------------------------------

    elif option_number == 2:

        print(
            "Entering SSN + DOB..."
        )

        clear_and_type(
            "txtSSN",
            patient.get(
                "SSN",
                ""
            )
        )

        clear_and_type(
            "txtDOB",
            patient.get(
                "DOB",
                ""
            )
        )


    # --------------------------------------------------------
    # OPTION 3 - RECIPIENT ID
    # --------------------------------------------------------

    elif option_number == 3:

        print(
            "Entering Recipient ID..."
        )

        clear_and_type(
            "txtMedicaidNumber",
            patient.get(
                "Medicaid_Id",
                ""
            )
        )


    # --------------------------------------------------------
    # OPTION 4 - NAME + SSN
    # --------------------------------------------------------

    elif option_number == 4:

        print(
            "Entering Name + SSN..."
        )

        clear_and_type(
            "txtFName",
            patient.get(
                "First_Name",
                ""
            )
        )

        clear_and_type(
            "txtLName",
            patient.get(
                "Last_Name",
                ""
            )
        )

        clear_and_type(
            "txtMInit",
            patient.get(
                "Middle_Initial",
                ""
            )
        )

        clear_and_type(
            "txtSSN",
            patient.get(
                "SSN",
                ""
            )
        )


    # --------------------------------------------------------
    # OPTION 5 - CCN + DOB
    # --------------------------------------------------------

    elif option_number == 5:

        print(
            "Entering CCN + DOB..."
        )

        clear_and_type(
            "txtCCN",
            patient.get(
                "CCN",
                ""
            )
        )

        clear_and_type(
            "txtDOB",
            patient.get(
                "DOB",
                ""
            )
        )


    else:

        raise ValueError(
            f"Invalid validation option: {option_number}"
        )


# ============================================================
# CLICK SUBMIT
# ============================================================

def click_submit():

    print(
        "Looking for Submit button..."
    )

    submit_button = wait.until(

        EC.presence_of_element_located(

            (
                By.ID,
                "btnSubmit"
            )

        )

    )

    driver.execute_script(
        "arguments[0].scrollIntoView({block:'center'});",
        submit_button
    )

    driver.execute_script(
        "arguments[0].click();",
        submit_button
    )

    print(
        "Submit clicked."
    )


# ============================================================
# CHECK RESULT PAGE
# ============================================================

def is_result_page_loaded():

    try:

        element = driver.find_element(

            By.ID,

            "MevsResultsHeader1_lblLName"

        )

        if element.is_displayed():

            return True

    except Exception:

        pass

    return False


# ============================================================
# GET NJMMIS MESSAGE
# ============================================================

def get_njmmis_message():

    possible_ids = [

        "lblErrorMessage",

        "MevsMedicaidEligData1_lblMessage",

    ]


    for element_id in possible_ids:

        try:

            element = driver.find_element(
                By.ID,
                element_id
            )

            text = element.text.strip()

            if text:

                return text

        except Exception:

            pass


    # --------------------------------------------------------
    # Search visible page text for common NJMMIS messages
    # --------------------------------------------------------

    try:

        body_text = driver.find_element(
            By.TAG_NAME,
            "body"
        ).text


        lines = [

            line.strip()

            for line in body_text.splitlines()

            if line.strip()

        ]


        keywords = [

            "Patient Not Found",

            "You must enter",

            "valid SSN",

            "valid Date of Birth",

            "valid Recipient",

            "valid CCN",

            "No active coverage",

            "No records found",

            "not found",

        ]


        for line in lines:

            lower_line = line.lower()

            for keyword in keywords:

                if keyword.lower() in lower_line:

                    return line


    except Exception:

        pass


    return ""


# ============================================================
# CHECK IF MESSAGE MEANS ATTEMPT FAILED
# ============================================================

def is_attempt_failed_message(
    message
):

    if not message:

        return False


    message_lower = (
        message.lower()
    )


    failure_keywords = [

        "patient not found",

        "not found",

        "no active coverage",

        "you must enter",

        "must enter",

        "invalid",

        "valid ssn",

        "valid date",

        "valid recipient",

        "valid ccn",

        "no records",

        "no record",

        "does not exist",

    ]


    for keyword in failure_keywords:

        if keyword in message_lower:

            return True


    return False


# ============================================================
# WAIT FOR RESULT OR ERROR
# ============================================================

def wait_for_response():

    print(
        "Waiting for NJMMIS response..."
    )


    start_time = time.time()


    while (

        time.time() - start_time

        < RESULT_WAIT_TIME

    ):

        # ----------------------------------------------------
        # SUCCESSFUL RESULT
        # ----------------------------------------------------

        if is_result_page_loaded():

            return {
                "success": True,
                "message": "",
            }


        # ----------------------------------------------------
        # NJMMIS MESSAGE
        # ----------------------------------------------------

        message = get_njmmis_message()


        if message:

            print(
                f"NJMMIS Message: {message}"
            )


            if is_attempt_failed_message(
                message
            ):

                return {
                    "success": False,
                    "message": message,
                }


        time.sleep(
            1
        )


    return {
        "success": False,
        "message": "No response from NJMMIS within timeout.",
    }


# ============================================================
# CAPTURE MAIN RESULT
# ============================================================

def capture_main_result():

    result = {}


    print(
        "Reading NJMMIS patient result..."
    )


    for column, element_id in RESULT_FIELDS.items():

        result[column] = get_optional_element_text(
            element_id
        )


    return result


# ============================================================
# CAPTURE MCO DETAILS
# ============================================================

def capture_mco_details():

    result = {}


    print(
        "Reading Managed Care information..."
    )


    for column, element_id in MCO_IDS.items():

        value = get_optional_element_text(
            element_id
        )

        result[column] = value


        if value:

            print(
                f"{column}: {value}"
            )


    return result


# ============================================================
# CAPTURE MEDICARE PART A
# ============================================================

def capture_medicare_part_a():

    result = {}


    print(
        "Reading Medicare Part A information..."
    )


    for column, element_id in MEDICARE_PART_A_IDS.items():

        value = get_optional_element_text(
            element_id
        )

        result[column] = value


        if value:

            print(
                f"{column}: {value}"
            )


    return result


# ============================================================
# CAPTURE MEDICARE PART B
# ============================================================

def capture_medicare_part_b():

    result = {}


    print(
        "Reading Medicare Part B information..."
    )


    for column, element_id in MEDICARE_PART_B_IDS.items():

        value = get_optional_element_text(
            element_id
        )

        result[column] = value


        if value:

            print(
                f"{column}: {value}"
            )


    return result


# ============================================================
# CAPTURE COMPLETE RESULT
# ============================================================

def capture_complete_result():

    result = {}


    # --------------------------------------------------------
    # Main patient result
    # --------------------------------------------------------

    result.update(
        capture_main_result()
    )


    # --------------------------------------------------------
    # MCO
    # --------------------------------------------------------

    result.update(
        capture_mco_details()
    )


    # --------------------------------------------------------
    # Medicare Part A
    # --------------------------------------------------------

    result.update(
        capture_medicare_part_a()
    )


    # --------------------------------------------------------
    # Medicare Part B
    # --------------------------------------------------------

    result.update(
        capture_medicare_part_b()
    )


    # --------------------------------------------------------
    # Status
    # --------------------------------------------------------

    result["Status"] = "Completed"

    result["Error"] = ""


    return result


# ============================================================
# RESET SEARCH PAGE
# ============================================================

def reset_search_page():

    print(
        "Resetting MEVS search page..."
    )


    try:

        # ----------------------------------------------------
        # Look for reset button
        # ----------------------------------------------------

        reset_button = None


        try:

            reset_button = driver.find_element(
                By.ID,
                "btnReset"
            )

        except Exception:

            reset_button = None


        if reset_button:

            driver.execute_script(
                "arguments[0].click();",
                reset_button
            )

            time.sleep(
                2
            )


        # ----------------------------------------------------
        # Wait for MEVS radio button
        # ----------------------------------------------------

        wait.until(

            EC.presence_of_element_located(

                (
                    By.ID,
                    "rblParams_2"
                )

            )

        )


        clear_search_fields()


        return True


    except Exception as e:

        print(
            f"Reset failed: {e}"
        )


    # ========================================================
    # FALLBACK
    # ========================================================

    try:

        print(
            "Trying to reload MEVS page..."
        )


        driver.get(
            NJMMIS_LOGIN_URL
        )


        time.sleep(
            3
        )


        # ----------------------------------------------------
        # Check whether login page appeared
        # ----------------------------------------------------

        try:

            wait.until(

                EC.presence_of_element_located(

                    (
                        By.ID,
                        "rblParams_2"
                    )

                )

            )

        except TimeoutException:

            messagebox.showwarning(

                "NJMMIS Login Required",

                "NJMMIS session may have expired.\n\n"

                "Please login again and return to the "
                "MEVS search page."

            )


            wait.until(

                EC.presence_of_element_located(

                    (
                        By.ID,
                        "rblParams_2"
                    )

                )

            )


        return True


    except Exception as e:

        print(
            f"Unable to restore MEVS page: {e}"
        )

        return False


# ============================================================
# AUTOMATIC VALIDATION
#
# The bot checks each option.
#
# If Excel does NOT have the required information:
#     SKIP option.
#
# If NJMMIS rejects the information:
#     MOVE TO NEXT OPTION.
#
# ============================================================

def automatic_validation(
    patient
):

    print()
    print("=" * 75)
    print("STARTING AUTOMATIC ELIGIBILITY VALIDATION")
    print("=" * 75)


    attempted_options = 0


    for option in VALIDATION_OPTIONS:

        option_number = option["number"]
        option_name = option["name"]
        radio_id = option["radio_id"]


        print()
        print("-" * 75)

        print(
            f"Checking Option {option_number}: "
            f"{option_name}"
        )


        # ====================================================
        # CHECK DATA AVAILABLE
        # ====================================================

        if not option_has_required_data(
            option_number,
            patient
        ):

            print(
                f"Option {option_number} SKIPPED."
            )

            print(
                "Required Excel data is missing."
            )

            continue


        attempted_options += 1


        try:

            # ------------------------------------------------
            # Make sure search page is available
            # ------------------------------------------------

            if not wait_for_search_page():

                return {

                    "success": False,

                    "patient_not_found": False,

                    "result": {

                        "Status": "Error",

                        "Error":
                            "MEVS search page unavailable."

                    }

                }


            # ------------------------------------------------
            # Select correct radio button
            # ------------------------------------------------

            select_radio_button(
                radio_id
            )


            print(
                f"Option {option_number} selected."
            )


            # ------------------------------------------------
            # Enter patient information
            # ------------------------------------------------

            enter_patient_data(
                option_number,
                patient
            )


            # ------------------------------------------------
            # Submit
            # ------------------------------------------------

            click_submit()


            # ------------------------------------------------
            # Wait for response
            # ------------------------------------------------

            response = wait_for_response()


            # =================================================
            # SUCCESS
            # =================================================

            if response["success"]:

                print()
                print("=" * 75)
                print("SUCCESS")
                print(
                    f"Validation Option: "
                    f"{option_number} - {option_name}"
                )
                print("=" * 75)


                result = capture_complete_result()


                return {

                    "success": True,

                    "patient_not_found": False,

                    "result": result

                }


            # =================================================
            # OPTION FAILED
            # =================================================

            message = response.get(
                "message",
                ""
            )


            print(
                f"Option {option_number} failed."
            )


            if message:

                print(
                    f"NJMMIS Message: {message}"
                )


            # ------------------------------------------------
            # Try next option
            # ------------------------------------------------

            if option_number < len(
                VALIDATION_OPTIONS
            ):

                print(
                    f"Moving to Option "
                    f"{option_number + 1}..."
                )


                if not reset_search_page():

                    return {

                        "success": False,

                        "patient_not_found": False,

                        "result": {

                            "Status": "Error",

                            "Error":
                                "Unable to reset "
                                "NJMMIS search page."

                        }

                    }


                continue


        except Exception as e:

            print()
            print(
                f"Option {option_number} ERROR:"
            )

            print(
                f"{type(e).__name__}: {str(e)}"
            )

            traceback.print_exc()


            # ------------------------------------------------
            # Try next option
            # ------------------------------------------------

            if option_number < len(
                VALIDATION_OPTIONS
            ):

                reset_search_page()

                continue


            return {

                "success": False,

                "patient_not_found": False,

                "result": {

                    "Status": "Error",

                    "Error":
                        f"{type(e).__name__}: {str(e)}"

                }

            }


    # ========================================================
    # NO OPTIONS AVAILABLE
    # ========================================================

    if attempted_options == 0:

        print()
        print(
            "No validation option has sufficient data."
        )


        return {

            "success": False,

            "patient_not_found": False,

            "result": {

                "Status": "Error",

                "Error":
                    "No validation option has "
                    "required patient information."

            }

        }


    # ========================================================
    # ALL AVAILABLE OPTIONS FAILED
    # ========================================================

    print()
    print("=" * 75)
    print(
        "ALL AVAILABLE VALIDATION OPTIONS FAILED"
    )
    print("=" * 75)


    return {

        "success": False,

        "patient_not_found": True,

        "result": {

            "Status":
                "Patient Not Found - No Active Coverage",

            "Error":
                "All available validation options "
                "failed."

        }

    }


# ============================================================
# WAIT FOR SEARCH PAGE
# ============================================================

def wait_for_search_page():

    try:

        wait.until(

            EC.presence_of_element_located(

                (
                    By.ID,
                    "rblParams_2"
                )

            )

        )

        return True


    except TimeoutException:

        print(
            "MEVS search page not available."
        )

        return False


# ============================================================
# UPDATE EXCEL RESULT
# ============================================================

def update_excel_result(
    row_number,
    result
):

    for column, value in result.items():

        if column in df.columns:

            df.at[
                row_number,
                column
            ] = clean_value(
                value
            )


# ============================================================
# PROCESS ONE PATIENT
# ============================================================

def process_patient(
    row_number,
    patient
):

    print()
    print("=" * 75)

    print(
        f"Processing Excel Row: "
        f"{row_number + 2}"
    )


    first_name = clean_value(
        patient.get(
            "First_Name",
            ""
        )
    )

    last_name = clean_value(
        patient.get(
            "Last_Name",
            ""
        )
    )


    print(
        f"Patient: {first_name} {last_name}"
    )


    try:

        validation_result = automatic_validation(
            patient
        )


        result = validation_result.get(
            "result",
            {}
        )


        # ----------------------------------------------------
        # Update Excel
        # ----------------------------------------------------

        update_excel_result(
            row_number,
            result
        )


        # ----------------------------------------------------
        # SUCCESS
        # ----------------------------------------------------

        if validation_result.get(
            "success",
            False
        ):

            print()
            print(
                "Patient processed successfully."
            )

            return True


        # ----------------------------------------------------
        # PATIENT NOT FOUND
        # ----------------------------------------------------

        if validation_result.get(
            "patient_not_found",
            False
        ):

            print()
            print(
                "Patient Not Found - "
                "No Active Coverage."
            )

            return True


        # ----------------------------------------------------
        # TECHNICAL ERROR
        # ----------------------------------------------------

        return False


    except Exception as e:

        error_message = (
            f"{type(e).__name__}: {str(e)}"
        )


        print()
        print(
            "PATIENT PROCESSING ERROR:"
        )

        print(
            error_message
        )

        traceback.print_exc()


        df.at[
            row_number,
            "Status"
        ] = "Error"


        df.at[
            row_number,
            "Error"
        ] = error_message


        return False


# ============================================================
# MAIN PROCESSING
# ============================================================

print()
print("=" * 75)
print("STARTING PATIENT PROCESSING")
print("=" * 75)


total_patients = len(df)

processed_count = 0
skipped_count = 0
error_count = 0


print(
    f"Total Patients: {total_patients}"
)


# ============================================================
# CHECK EMPTY EXCEL
# ============================================================

if total_patients == 0:

    messagebox.showwarning(

        "NJMMIS Bot",

        "No patient records were found."

    )

    driver.quit()

    sys.exit()


# ============================================================
# PROCESS EACH PATIENT
# ============================================================

for row_number in range(
    total_patients
):

    print()
    print("=" * 75)

    print(
        f"CHECKING EXCEL ROW: "
        f"{row_number + 2}"
    )

    print("=" * 75)


    # ========================================================
    # CHECK CURRENT STATUS
    # ========================================================

    status = clean_value(

        df.at[
            row_number,
            "Status"
        ]

    )


    print(
        f"Current Status: '{status}'"
    )


    # ========================================================
    # SKIP COMPLETED / ERROR / OTHER STATUS
    # ========================================================

    if status:

        print(
            f"Row {row_number + 2} "
            f"already has status: {status}"
        )

        print(
            "SKIPPING..."
        )

        skipped_count += 1

        continue


    # ========================================================
    # GET PATIENT
    # ========================================================

    patient = df.iloc[
        row_number
    ].to_dict()


    first_name = clean_value(
        patient.get(
            "First_Name",
            ""
        )
    )

    last_name = clean_value(
        patient.get(
            "Last_Name",
            ""
        )
    )

    dob = clean_value(
        patient.get(
            "DOB",
            ""
        )
    )

    medicaid_id = clean_value(
        patient.get(
            "Medicaid_Id",
            ""
        )
    )

    ssn = clean_value(
        patient.get(
            "SSN",
            ""
        )
    )

    ccn = clean_value(
        patient.get(
            "CCN",
            ""
        )
    )


    print(
        f"Patient: {first_name} {last_name}"
    )

    print(
        f"DOB: {dob}"
    )

    print(
        f"Medicaid ID: {medicaid_id}"
    )

    print(
        f"SSN: {'Available' if ssn else 'Blank'}"
    )

    print(
        f"CCN: {'Available' if ccn else 'Blank'}"
    )


    # ========================================================
    # VALIDATE BASIC PATIENT INFORMATION
    # ========================================================

    if not first_name and not last_name:

        error_message = (
            "First_Name and Last_Name are blank."
        )


        df.at[
            row_number,
            "Status"
        ] = "Error"


        df.at[
            row_number,
            "Error"
        ] = error_message


        try:

            save_excel()

        except Exception as save_error:

            print(
                f"Save Error: {save_error}"
            )


        error_count += 1

        continue


    # ========================================================
    # PROCESS PATIENT
    # ========================================================

    success = process_patient(
        row_number,
        patient
    )


    # ========================================================
    # COUNT RESULT
    # ========================================================

    if success:

        processed_count += 1

    else:

        error_count += 1

        if not clean_value(
            df.at[
                row_number,
                "Status"
            ]
        ):

            df.at[
                row_number,
                "Status"
            ] = "Error"


    # ========================================================
    # SAVE AFTER EVERY PATIENT
    # ========================================================

    try:

        save_excel()

        print(
            "Excel saved successfully."
        )

    except Exception as save_error:

        print(
            f"Excel save error: {save_error}"
        )


    # ========================================================
    # SMALL DELAY
    # ========================================================

    time.sleep(
        2
    )


# ============================================================
# FINAL SAVE
# ============================================================

try:

    save_excel()

except Exception as e:

    print(
        f"Final Excel save failed: {e}"
    )


# ============================================================
# FINAL SUMMARY
# ============================================================

print()
print("=" * 75)
print("NJMMIS BOT COMPLETED")
print("=" * 75)

print(
    f"Total Patients : {total_patients}"
)

print(
    f"Processed      : {processed_count}"
)

print(
    f"Skipped        : {skipped_count}"
)

print(
    f"Errors         : {error_count}"
)

print(
    f"Excel File     : {excel_file}"
)

print("=" * 75)


# ============================================================
# COMPLETION MESSAGE
# ============================================================

messagebox.showinfo(

    "NJMMIS Bot Completed",

    "NJMMIS processing completed.\n\n"

    f"Total Patients: {total_patients}\n"
    f"Processed: {processed_count}\n"
    f"Skipped: {skipped_count}\n"
    f"Errors: {error_count}\n\n"

    "Excel has been updated."

)


# ============================================================
# KEEP / CLOSE CHROME
# ============================================================

keep_open = messagebox.askyesno(

    "NJMMIS Bot",

    "Processing is complete.\n\n"
    "Do you want to keep Chrome open?"

)


if not keep_open:

    try:

        driver.quit()

        print(
            "Chrome closed."
        )

    except Exception:

        pass

else:

    print()
    print("=" * 75)
    print("Chrome will remain open.")
    print("=" * 75)

    print(
        "Press Ctrl+C in the console to stop the bot."
    )

    try:

        while True:

            time.sleep(
                60
            )

    except KeyboardInterrupt:

        print(
            "Bot stopped by user."
        )
