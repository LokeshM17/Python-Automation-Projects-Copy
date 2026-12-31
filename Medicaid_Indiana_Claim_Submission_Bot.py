# ============================================================
# MEDICAID INDIANA CLAIM SUBMISSION BOT
# ============================================================
#
# Workflow:
# 1. Open portal.
# 2. User logs in manually.
# 3. User selects provider if required.
# 4. Bot waits for user to click OK.
# 5. Bot reads Excel row-by-row.
# 6. Submits each professional claim.
# 7. Captures final status + Claim ID.
# 8. Writes results to a separate Excel file.
# 9. One failed claim does NOT stop the remaining claims.
#
# Excel:
#   Diagnosis Codes:
#       F3290;R1312;E119
#
#   Service Lines:
#       FROM|TO|POS|CPT|UNITS|CHARGE|DX1
#       Example:
#       01/01/2026|01/01/2026|11|99213|1|125.00|1;
#       01/01/2026|01/01/2026|11|G0008|1|50.00|2
#
# IMPORTANT:
# The portal is ASP.NET WebForms. The IDs below are based on the
# HTML supplied for this bot. If the portal changes, update the
# selectors in the SELECTORS dictionary.
# ============================================================

import os
import re
import time
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException


# ============================================================
# SETTINGS
# ============================================================

PORTAL_URL = "https://portal.indianamedicaid.com/"

WAIT_SECONDS = 25
PAGE_LOAD_WAIT = 2

# The provider alias shown in the supplied HTML.
# Change if your account uses a different provider alias.
PROVIDER_ALIAS = "deeroaks64"


# ============================================================
# SELECTORS FROM THE SUPPLIED PORTAL HTML
# ============================================================

SELECTORS = {
    # Provider search
    "provider_search":
        "dnn_ctr715_SwitchProvider_TabContainer_SearchProviderTabPanel_SwitchProviderDisplayNameCmnTextBox_Control",

    "provider_search_button":
        "dnn_ctr715_SwitchProvider_TabContainer_SearchProviderTabPanel_SwitchProviderSearchCmnButton",

    "provider_radio":
        "ProviderRadioButton",

    "provider_ok":
        "dnn_QuickLinkMenu_RedirectCmnPopupConfirmation_u9fWipmf_OKButton",

    # Menu
    "claims_menu":
        "dnn_DropDownMenu_PrimaryMenuRepeater_PrimaryItemCmnHyperlink_2",

    "submit_prof_claim_menu":
        "dnn_DropDownMenu_PrimaryMenuRepeater_SecondaryMenuRepeater_2_SecondaryItemCmnHyperlink_3",

    # Rendering provider
    "rendering_npi":
        "dnn_ctr722_SubmitProfessionalClaim1_RenderingProviderIDCmnTextBox_Control",

    "rendering_search":
        "dnn_ctr722_SubmitProfessionalClaim1_RenderingProviderSearchCmnImageButton",

    "provider_id_type":
        "dnn_ctr757_SearchProviderID_Tabs_SearchTabPanel1_ProviderIdTypeCmnDropDownList_Control",

    "provider_id_search":
        "dnn_ctr757_SearchProviderID_Tabs_SearchTabPanel1_SearchByIdCmnButton",

    "provider_result":
        "dnn_ctr757_SearchProviderID_ProviderSummaryDataGrid_SearchProviderIdCmnLinkButton_0",

    # Member/patient
    "member_id":
        "dnn_ctr722_SubmitProfessionalClaim1_MemberIDCmnTextBox_Control",

    "member_last_name":
        "dnn_ctr722_SubmitProfessionalClaim1_MemberLastNameCmnTextBox_Control",

    "member_first_name":
        "dnn_ctr722_SubmitProfessionalClaim1_MemberFirstNameCmnTextBox_Control",

    "patient_account":
        "dnn_ctr722_SubmitProfessionalClaim1_PatientNumberCmnTextBox_Control",

    # Yes radio buttons
    "signature_yes":
        "dnn_ctr722_SubmitProfessionalClaim1_ProviderSignatureOnFileCmnRadioButtonList_Control_1",

    "assignment_yes":
        "dnn_ctr722_SubmitProfessionalClaim1_ProviderAcceptAssignmentCmnRadioButtonList_Control_1",

    "benefits_yes":
        "dnn_ctr722_SubmitProfessionalClaim1_AssignmentOfBenefitsCmnRadioButtonList_Control_1",

    "release_yes":
        "dnn_ctr722_SubmitProfessionalClaim1_ReleaseOfInformationCmnRadioButtonList_Control_1",

    # Diagnosis
    "diagnosis_first":
        "dnn_ctr723_SubmitProfessionalClaim2_DiagnosisCodesDataList_ctl01_DGCodeDetailCmnTextBox_Control",

    "diagnosis_add":
        "dnn_ctr723_SubmitProfessionalClaim2_DiagnosisCodesDataList_ctl01_DGAddCmnLinkButton",

    # Service line 1
    "from_date":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailFromDateCmnDate_Control_0",

    "to_date":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailToDateCmnDate_Control_0",

    "pos":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailPlaceOfServiceCmnDropDownList_Control_0",

    "cpt":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailProcedureCodeCmnTextBox_Control_0",

    "dx_pointer_1":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailDiagPointer1CmnDropDownList_Control_0",

    "dx_pointer_2":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailDiagPointer2CmnDropDownList_Control_0",

    "dx_pointer_3":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailDiagPointer3CmnDropDownList_Control_0",

    "charge":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailChargeAmountCmnTextBox_Control_0",

    "units":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDDetailUnitsCmnTextBox_Control_0",

    "service_add":
        "dnn_ctr724_SubmitProfessionalClaim3_ServiceDetailsGrid_ServiceDetailsDataList_ctl01_SDAddCmnLinkButton_0",

    # Submit/confirm
    "submit":
        "dnn_ctr724_SubmitProfessionalClaim3_SubmitCmnButton",

    "confirm":
        "dnn_ctr768_ClaimDetailsProfessional_ConfirmCmnButton",

    # Receipt
    "receipt_message":
        "dnn_ctr1101_SubmitClaimReceipt_ReceiptMessageCmnLabel",

    "claim_id":
        "dnn_ctr1101_SubmitClaimReceipt_YourTrackingNumberCmnLabel",
}


# ============================================================
# GLOBALS
# ============================================================

driver = None
wait = None


# ============================================================
# BASIC HELPERS
# ============================================================

def log(message):
    print(f"[BOT] {message}", flush=True)


def pause():
    time.sleep(PAGE_LOAD_WAIT)


def by_id(element_id):
    return (By.ID, element_id)


def wait_visible(element_id, timeout=WAIT_SECONDS):
    return WebDriverWait(driver, timeout).until(
        EC.visibility_of_element_located(by_id(element_id))
    )


def wait_clickable(element_id, timeout=WAIT_SECONDS):
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable(by_id(element_id))
    )


def click_id(element_id):
    element = wait_clickable(element_id)
    driver.execute_script("arguments[0].click();", element)
    pause()


def clear_and_type(element_id, value):
    element = wait_visible(element_id)
    element.click()
    element.send_keys(Keys.CONTROL, "a")
    element.send_keys("" if pd.isna(value) else str(value))


def select_by_visible_text(element_id, text_value):
    Select(wait_visible(element_id)).select_by_visible_text(str(text_value))


def select_by_value(element_id, value):
    Select(wait_visible(element_id)).select_by_value(str(value))


def element_exists(element_id):
    try:
        return driver.find_elements(By.ID, element_id) != []
    except Exception:
        return False


def safe_text(element_id):
    try:
        return driver.find_element(By.ID, element_id).text.strip()
    except Exception:
        return ""


# ============================================================
# EXCEL HELPERS
# ============================================================

def normalize_value(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def load_input_excel(path):
    df = pd.read_excel(path, dtype=str).fillna("")

    required = [
        "Service Location",
        "Rendering Provider NPI",
        "Member ID",
        "Patient Last Name",
        "Patient First Name",
        "Patient Account Number",
        "Diagnosis Codes",
        "Service Lines",
    ]

    missing = [c for c in required if c not in df.columns]

    if missing:
        raise ValueError(
            "Missing required Excel columns: " + ", ".join(missing)
        )

    return df


def parse_diagnosis_codes(value):
    value = normalize_value(value)

    if not value:
        return []

    # Supports ; or , separated diagnosis codes.
    codes = re.split(r"[;,|]+", value)
    return [x.strip() for x in codes if x.strip()]


def parse_service_lines(value):
    value = normalize_value(value)

    if not value:
        return []

    lines = []

    for raw_line in value.split(";"):
        raw_line = raw_line.strip()

        if not raw_line:
            continue

        parts = [x.strip() for x in raw_line.split("|")]

        if len(parts) < 7:
            raise ValueError(
                "Invalid Service Lines format. "
                "Expected FROM|TO|POS|CPT|UNITS|CHARGE|DX1"
            )

        lines.append({
            "from_date": parts[0],
            "to_date": parts[1],
            "pos": parts[2],
            "cpt": parts[3],
            "units": parts[4],
            "charge": parts[5],
            "dx1": parts[6],
            "dx2": parts[7] if len(parts) > 7 else "",
            "dx3": parts[8] if len(parts) > 8 else "",
        })

    return lines


# ============================================================
# MANUAL LOGIN
# ============================================================

def start_browser():
    global driver, wait

    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")

    # Disable "Chrome is being controlled by automated test software"
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    driver = webdriver.Chrome(options=options)
    wait = WebDriverWait(driver, WAIT_SECONDS)

    driver.get(PORTAL_URL)

    log("Portal opened.")
    log("Please complete login manually.")
    log("Do not start entering claims yet.")


def manual_login_confirmation():
    root = tk.Tk()
    root.withdraw()

    messagebox.showinfo(
        "Medicaid Indiana Claim Submission Bot",
        "Please login to the Medicaid Indiana portal manually.\n\n"
        "After login is complete and the provider/account is ready,\n"
        "click OK to start the automation."
    )

    root.destroy()


# ============================================================
# PROVIDER SELECTION
# ============================================================

def select_provider_if_available(service_location):
    """
    The supplied HTML shows:
    Provider search -> Search -> radio provider -> OK.

    This function attempts the provider selection only if the
    provider-selection elements are currently available.
    """

    if not element_exists(SELECTORS["provider_search"]):
        log("Provider selection screen not detected. Continuing.")
        return

    log(f"Selecting service location/provider: {service_location}")

    clear_and_type(
        SELECTORS["provider_search"],
        service_location
    )

    click_id(SELECTORS["provider_search_button"])

    try:
        radio_buttons = driver.find_elements(
            By.NAME,
            SELECTORS["provider_radio"]
        )

        if not radio_buttons:
            raise Exception("No provider result was found.")

        # Prefer the provider alias from the known portal HTML.
        selected = False

        for radio in radio_buttons:
            if radio.get_attribute("value") == PROVIDER_ALIAS:
                driver.execute_script(
                    "arguments[0].click();", radio
                )
                selected = True
                break

        if not selected:
            driver.execute_script(
                "arguments[0].click();", radio_buttons[0]
            )

        pause()

        if element_exists(SELECTORS["provider_ok"]):
            click_id(SELECTORS["provider_ok"])

        log("Provider selection completed.")

    except Exception as exc:
        log(f"Provider selection warning: {exc}")
        raise


# ============================================================
# NAVIGATION
# ============================================================

def navigate_to_professional_claim():
    log("Opening Claims menu.")

    if element_exists(SELECTORS["claims_menu"]):
        click_id(SELECTORS["claims_menu"])

    log("Opening Submit Claim Prof.")

    click_id(SELECTORS["submit_prof_claim_menu"])

    wait_visible(SELECTORS["rendering_npi"])
    log("Professional claim page loaded.")


# ============================================================
# RENDERING PROVIDER
# ============================================================

def select_rendering_provider(npi):
    log(f"Searching rendering provider NPI: {npi}")

    clear_and_type(
        SELECTORS["rendering_npi"],
        npi
    )

    click_id(SELECTORS["rendering_search"])

    wait_visible(SELECTORS["provider_id_type"])

    # The supplied HTML shows NPI as the second option.
    select_by_visible_text(
        SELECTORS["provider_id_type"],
        "NPI"
    )

    # Put the NPI into the search field if the modal exposes it.
    # The exact search textbox was not supplied in the HTML, so
    # this is handled generically.
    inputs = driver.find_elements(
        By.CSS_SELECTOR,
        "input[type='text']"
    )

    # Search the visible modal for a likely provider ID field.
    candidate = None

    for inp in inputs:
        try:
            if inp.is_displayed() and inp.is_enabled():
                current = inp.get_attribute("value") or ""
                aria = inp.get_attribute("aria-label") or ""
                title = inp.get_attribute("title") or ""
                name = inp.get_attribute("name") or ""

                combined = (
                    current + " " + aria + " " +
                    title + " " + name
                ).lower()

                if (
                    "provider" in combined
                    or "npi" in combined
                    or "id" in combined
                ):
                    candidate = inp
                    break
        except Exception:
            continue

    if candidate is not None:
        candidate.click()
        candidate.send_keys(Keys.CONTROL, "a")
        candidate.send_keys(str(npi))

    click_id(SELECTORS["provider_id_search"])

    click_id(SELECTORS["provider_result"])

    log(f"Rendering provider selected: {npi}")


# ============================================================
# CLAIM HEADER
# ============================================================

def enter_claim_header(row):
    clear_and_type(
        SELECTORS["member_id"],
        row["Member ID"]
    )

    clear_and_type(
        SELECTORS["member_last_name"],
        row["Patient Last Name"]
    )

    clear_and_type(
        SELECTORS["member_first_name"],
        row["Patient First Name"]
    )

    clear_and_type(
        SELECTORS["patient_account"],
        row["Patient Account Number"]
    )

    # User requested YES for all four.
    click_id(SELECTORS["signature_yes"])
    click_id(SELECTORS["assignment_yes"])
    click_id(SELECTORS["benefits_yes"])
    click_id(SELECTORS["release_yes"])

    log("Claim header completed.")


# ============================================================
# DIAGNOSIS
# ============================================================

def add_diagnosis_codes(codes):
    if not codes:
        raise ValueError("No diagnosis codes provided.")

    log(f"Adding {len(codes)} diagnosis code(s).")

    # First diagnosis code
    clear_and_type(
        SELECTORS["diagnosis_first"],
        codes[0]
    )

    # Additional diagnosis codes.
    for code in codes[1:]:
        click_id(SELECTORS["diagnosis_add"])

        # ASP.NET WebForms may create the next control with
        # a numeric suffix. Find visible diagnosis inputs.
        diagnosis_inputs = driver.find_elements(
            By.CSS_SELECTOR,
            "input[id*='DiagnosisCodesDataList'][id*='DGCodeDetail']"
        )

        visible = [
            x for x in diagnosis_inputs
            if x.is_displayed()
        ]

        if not visible:
            raise Exception(
                f"Unable to locate input for diagnosis code {code}"
            )

        visible[-1].click()
        visible[-1].send_keys(code)

    log("Diagnosis codes completed.")


# ============================================================
# SERVICE LINE HELPERS
# ============================================================

def fill_first_service_line(line):
    clear_and_type(
        SELECTORS["from_date"],
        line["from_date"]
    )

    clear_and_type(
        SELECTORS["to_date"],
        line["to_date"]
    )

    # POS is text such as "11".
    # The portal option is displayed as "11-Office".
    pos_select = Select(
        wait_visible(SELECTORS["pos"])
    )

    selected = False

    for option in pos_select.options:
        txt = option.text.strip()

        if txt.startswith(str(line["pos"]) + "-"):
            option.click()
            selected = True
            break

    if not selected:
        # Allow direct visible-text if Excel contains full option text.
        try:
            pos_select.select_by_visible_text(line["pos"])
            selected = True
        except Exception:
            pass

    if not selected:
        raise ValueError(
            f"POS '{line['pos']}' was not found in the portal."
        )

    clear_and_type(
        SELECTORS["cpt"],
        line["cpt"]
    )

    select_by_visible_text(
        SELECTORS["dx_pointer_1"],
        line["dx1"]
    )

    if line["dx2"]:
        select_by_visible_text(
            SELECTORS["dx_pointer_2"],
            line["dx2"]
        )

    if line["dx3"]:
        select_by_visible_text(
            SELECTORS["dx_pointer_3"],
            line["dx3"]
        )

    clear_and_type(
        SELECTORS["charge"],
        line["charge"]
    )

    clear_and_type(
        SELECTORS["units"],
        line["units"]
    )

    log(
        f"Service line entered: "
        f"CPT={line['cpt']} POS={line['pos']} "
        f"Units={line['units']} Charge={line['charge']}"
    )


def add_service_lines(lines):
    if not lines:
        raise ValueError("No service lines provided.")

    fill_first_service_line(lines[0])

    # Add first line.
    click_id(SELECTORS["service_add"])

    # Additional service lines.
    for line_number, line in enumerate(lines[1:], start=2):

        # After Add, WebForms generates another row.
        # Locate the visible service-detail controls dynamically.
        rows = driver.find_elements(
            By.CSS_SELECTOR,
            "input[id*='ServiceDetailsDataList'][id*='SDDetailFromDate']"
        )

        visible_rows = [
            x for x in rows
            if x.is_displayed()
        ]

        if not visible_rows:
            raise Exception(
                f"Could not find service row {line_number}."
            )

        row_index = len(visible_rows) - 1

        def last_visible_input(pattern):
            elements = driver.find_elements(
                By.CSS_SELECTOR,
                pattern
            )
            visible = [e for e in elements if e.is_displayed()]
            if not visible:
                raise Exception(
                    f"Could not find dynamic field: {pattern}"
                )
            return visible[-1]

        # Date fields
        for pattern, value in [
            ("input[id*='SDDetailFromDate']", line["from_date"]),
            ("input[id*='SDDetailToDate']", line["to_date"]),
            ("input[id*='SDDetailProcedureCode']", line["cpt"]),
            ("input[id*='SDDetailChargeAmount']", line["charge"]),
            ("input[id*='SDDetailUnits']", line["units"]),
        ]:
            elem = last_visible_input(pattern)
            elem.click()
            elem.send_keys(Keys.CONTROL, "a")
            elem.send_keys(str(value))

        # POS
        pos_selects = driver.find_elements(
            By.CSS_SELECTOR,
            "select[id*='SDDetailPlaceOfService']"
        )
        pos_visible = [e for e in pos_selects if e.is_displayed()]

        if not pos_visible:
            raise Exception(f"POS control missing for line {line_number}.")

        pos_control = Select(pos_visible[-1])

        found = False
        for option in pos_control.options:
            if option.text.strip().startswith(str(line["pos"]) + "-"):
                option.click()
                found = True
                break

        if not found:
            raise ValueError(
                f"POS '{line['pos']}' not found for service line {line_number}."
            )

        # DX pointers
        for dx_num, dx_value in [
            (1, line["dx1"]),
            (2, line["dx2"]),
            (3, line["dx3"]),
        ]:
            if not dx_value:
                continue

            controls = driver.find_elements(
                By.CSS_SELECTOR,
                f"select[id*='SDDetailDiagPointer{dx_num}']"
            )
            visible = [e for e in controls if e.is_displayed()]

            if visible:
                Select(visible[-1]).select_by_visible_text(dx_value)

        # Add this service line.
        service_adds = driver.find_elements(
            By.CSS_SELECTOR,
            "a[id*='SDAddCmnLinkButton']"
        )
        visible_adds = [e for e in service_adds if e.is_displayed()]

        if not visible_adds:
            raise Exception(
                f"Add button missing for service line {line_number}."
            )

        driver.execute_script(
            "arguments[0].click();",
            visible_adds[-1]
        )

        pause()

        log(f"Service line {line_number} added.")


# ============================================================
# SUBMIT + CONFIRM
# ============================================================

def submit_claim():
    log("Submitting claim.")

    click_id(SELECTORS["submit"])

    # Confirmation page/button.
    wait_visible(SELECTORS["confirm"], timeout=WAIT_SECONDS)

    log("Confirmation page loaded.")

    click_id(SELECTORS["confirm"])

    # Receipt page.
    wait_visible(
        SELECTORS["receipt_message"],
        timeout=WAIT_SECONDS
    )

    message = safe_text(SELECTORS["receipt_message"])
    tracking = safe_text(SELECTORS["claim_id"])

    # Extract numeric Claim ID.
    claim_id = ""
    match = re.search(
        r"Claim ID\s+is\s+([A-Za-z0-9\-]+)",
        tracking,
        re.IGNORECASE
    )

    if match:
        claim_id = match.group(1)

    log(f"Portal result: {message}")
    log(f"Claim ID: {claim_id}")

    return message, claim_id


# ============================================================
# ONE CLAIM
# ============================================================

def process_claim(row):
    """
    Returns:
        status, claim_id, error_message
    """

    try:
        log("=" * 70)
        log(
            f"Processing Patient Account: "
            f"{row['Patient Account Number']}"
        )

        # Each claim should start from the professional claim page.
        if not element_exists(SELECTORS["rendering_npi"]):
            navigate_to_professional_claim()

        select_rendering_provider(
            row["Rendering Provider NPI"]
        )

        enter_claim_header(row)

        diagnoses = parse_diagnosis_codes(
            row["Diagnosis Codes"]
        )

        add_diagnosis_codes(diagnoses)

        service_lines = parse_service_lines(
            row["Service Lines"]
        )

        add_service_lines(service_lines)

        message, claim_id = submit_claim()

        status = "SUCCESS"

        if "successfully submitted" not in message.lower():
            status = "SUBMITTED - VERIFY"

        return status, claim_id, ""

    except Exception as exc:

        error_message = (
            f"{type(exc).__name__}: {str(exc)}"
        )

        log(f"ERROR: {error_message}")
        traceback.print_exc()

        # Do NOT stop the entire bot.
        return "ERROR", "", error_message


# ============================================================
# RESULT EXCEL
# ============================================================

def save_results(results, output_path):
    result_df = pd.DataFrame(results)

    result_df.to_excel(
        output_path,
        index=False,
        sheet_name="Submission Results"
    )

    log(f"Output saved: {output_path}")


# ============================================================
# MAIN
# ============================================================

def main():
    global driver

    root = tk.Tk()
    root.withdraw()

    input_path = filedialog.askopenfilename(
        title="Select Medicaid Indiana Claim Excel",
        filetypes=[
            ("Excel Files", "*.xlsx *.xls"),
            ("All Files", "*.*")
        ]
    )

    root.destroy()

    if not input_path:
        print("No Excel selected. Bot stopped.")
        return

    try:
        df = load_input_excel(input_path)
    except Exception as exc:
        messagebox.showerror(
            "Excel Error",
            str(exc)
        )
        return

    output_path = os.path.splitext(input_path)[0] + "_BOT_OUTPUT.xlsx"

    # Keep original Excel status fields updated in memory.
    for col in ["Status", "Claim ID", "Error Message"]:
        if col not in df.columns:
            df[col] = ""

    start_browser()

    # Manual login popup.
    manual_login_confirmation()

    results = []

    try:
        # Provider selection is attempted once before processing.
        service_locations = [
            x for x in df["Service Location"].astype(str)
            if x.strip()
        ]

        if service_locations:
            try:
                select_provider_if_available(
                    service_locations[0]
                )
            except Exception as exc:
                log(
                    "Provider selection failed. "
                    "Please verify the portal state."
                )
                log(str(exc))

        navigate_to_professional_claim()

        total = len(df)

        for index, row in df.iterrows():

            row_number = index + 2

            log(
                f"Starting claim {index + 1} of {total} "
                f"(Excel row {row_number})"
            )

            status, claim_id, error = process_claim(row)

            # Update input dataframe.
            df.at[index, "Status"] = status
            df.at[index, "Claim ID"] = claim_id
            df.at[index, "Error Message"] = error

            # Separate output record.
            result_row = row.to_dict()

            result_row["Excel Row"] = row_number
            result_row["Status"] = status
            result_row["Claim ID"] = claim_id
            result_row["Error Message"] = error
            result_row["Processed Time"] = time.strftime(
                "%Y-%m-%d %H:%M:%S"
            )

            results.append(result_row)

            # Save after every claim.
            # This protects results if the browser/bot stops later.
            save_results(results, output_path)

            # Return to claim page for next row.
            if index < total - 1:
                try:
                    navigate_to_professional_claim()
                except Exception as exc:
                    log(
                        "Could not navigate back to claim page. "
                        f"Attempting refresh. Reason: {exc}"
                    )
                    driver.refresh()
                    pause()
                    navigate_to_professional_claim()

        # Also save a copy of the input with Status/Claim ID/Error.
        input_status_path = (
            os.path.splitext(input_path)[0]
            + "_BOT_STATUS.xlsx"
        )

        df.to_excel(
            input_status_path,
            index=False,
            sheet_name="Claims"
        )

        messagebox.showinfo(
            "Bot Completed",
            "Medicaid Indiana claim submission completed.\n\n"
            f"Output:\n{output_path}\n\n"
            f"Status copy:\n{input_status_path}"
        )

    finally:
        log("Bot process finished.")
        # Do not automatically close the browser.
        # User can review the final portal page.
        log("Browser left open for review.")


if __name__ == "__main__":
    main()
