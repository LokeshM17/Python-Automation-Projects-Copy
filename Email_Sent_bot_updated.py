import os
import time
import traceback
from datetime import datetime

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException

from webdriver_manager.chrome import ChromeDriverManager


#################################################
# CONFIGURATION
#################################################

OUTLOOK_URL = "https://mail.deeroaks.com/owa/"
WAIT_SECONDS = 60
UPLOAD_WAIT_SECONDS = 10

Excel_File = ""
Excel_Save_File = ""


def select_excel_file():
    """Select the .xlsx file containing the email list."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Select Email List Excel File",
        filetypes=[("Excel Workbook", "*.xlsx")],
    )

    root.destroy()
    return file_path


def show_message(title, message):
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showinfo(title, message)
    root.destroy()


def show_error(title, message):
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showerror(title, message)
    root.destroy()


def start_popup():
    show_message(
        "Email Automation",
        "1. Sign in to Deer Oaks Outlook in the opened Chrome window.\n\n"
        "2. Make sure the mailbox is loaded.\n\n"
        "3. Click OK here. The bot will open a new email for each facility.\n\n"
        "Keep the selected Excel workbook closed while the bot runs."
    )


def final_popup(sent, failed, no_pdf, skipped):
    show_message(
        "Completed",
        "Email Automation Completed\n\n"
        f"Sent / send-clicked : {sent}\n"
        f"Failed / verify     : {failed}\n"
        f"No PDF              : {no_pdf}\n"
        f"Already sent/skipped: {skipped}\n\n"
        f"Latest Excel output:\n{Excel_Save_File or Excel_File}"
    )


def get_pdf_files(folder):
    """Return PDF paths from the selected folder, in filename order."""
    if not folder or not os.path.isdir(folder):
        return []

    return [
        os.path.join(folder, name)
        for name in sorted(os.listdir(folder), key=str.lower)
        if name.lower().endswith(".pdf")
        and os.path.isfile(os.path.join(folder, name))
    ]


def update_excel(dataframe):
    """
    Save the latest status. If the selected workbook is locked in Excel,
    switch to a recovery workbook and continue saving there.
    Returns True if a save succeeded, otherwise False.
    """
    global Excel_Save_File

    target = Excel_Save_File or Excel_File

    try:
        dataframe.to_excel(target, index=False, engine="openpyxl")
        print(f"Excel updated successfully: {target}")
        return True

    except PermissionError:
        print(f"WARNING: Cannot write to '{target}'. It may be open in Excel.")

        original = Excel_File or target
        folder = os.path.dirname(original)
        base = os.path.splitext(os.path.basename(original))[0]
        recovery = os.path.join(folder, f"{base}_RECOVERY.xlsx")

        # Try a predictable recovery filename first.
        try:
            dataframe.to_excel(recovery, index=False, engine="openpyxl")
            Excel_Save_File = recovery
            print("WARNING: Original workbook is locked.")
            print(f"Continuing with recovery workbook: {recovery}")
            return True
        except PermissionError:
            pass
        except Exception as recovery_error:
            print(f"Recovery save failed: {recovery_error}")

        # If the recovery workbook is also locked, use a timestamped filename.
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        recovery_timestamped = os.path.join(
            folder, f"{base}_RECOVERY_{timestamp}.xlsx"
        )

        try:
            dataframe.to_excel(
                recovery_timestamped, index=False, engine="openpyxl"
            )
            Excel_Save_File = recovery_timestamped
            print("WARNING: Original and standard recovery files are unavailable.")
            print(f"Continuing with timestamped recovery workbook: {recovery_timestamped}")
            return True
        except Exception as final_error:
            print(f"ERROR: Could not save Excel or recovery file: {final_error}")
            return False

    except Exception as error:
        print(f"ERROR updating Excel '{target}': {error}")
        return False


def ensure_columns(dataframe):
    """Create optional output columns if they are absent."""
    required = [
        "Facility",
        "To",
        "CC",
        "Subject",
        "Email Body",
        "PDF Folder Path",
    ]
    missing = [column for column in required if column not in dataframe.columns]
    if missing:
        raise ValueError(
            "The selected Excel file is missing required column(s): "
            + ", ".join(missing)
        )

    for column in ["Status", "Error", "PDFs Sent", "Sent Time"]:
        if column not in dataframe.columns:
            dataframe[column] = ""

    dataframe.fillna("", inplace=True)


def visible_elements(driver, xpath):
    """Return visible elements matching an XPath."""
    return [
        element for element in driver.find_elements(By.XPATH, xpath)
        if element.is_displayed()
    ]


def click_new_email(driver, wait):
    """Open a fresh compose window for the current facility."""
    candidates = [
        "//button[.//span[normalize-space()='New']]",
        "//button[@aria-label='New']",
        "//span[normalize-space()='New']",
    ]

    last_error = None
    quick_wait = WebDriverWait(driver, 5)
    for xpath in candidates:
        try:
            element = quick_wait.until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            element.click()
            wait.until(
                EC.presence_of_element_located(
                    (By.XPATH, "//input[@aria-label='To']")
                )
            )
            print("New email compose window opened.")
            return
        except Exception as error:
            last_error = error

    raise RuntimeError(f"Could not open a new email compose window: {last_error}")


def enter_email_body(driver, wait, body_content):
    body = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "div[contenteditable='true'][role='textbox']")
        )
    )
    body.click()
    time.sleep(1)

    # Put the cursor at the start so the message is entered before the signature.
    body.send_keys(Keys.CONTROL, Keys.HOME)
    body.send_keys(body_content)
    print("Message body entered.")


def attach_pdfs(driver, wait, pdf_files):
    print("STEP 4 - Attach PDFs")

    # The attachment icon is inside its clickable button in Outlook.
    button_xpaths = [
        "//button[.//span[contains(@class, 'ms-Icon--attachment')]]",
        "//span[contains(@class, 'ms-Icon--attachment')]/ancestor::button[1]",
        "//span[contains(@class, 'ms-Icon--attachment')]",
    ]

    last_error = None
    quick_wait = WebDriverWait(driver, 5)
    for xpath in button_xpaths:
        try:
            attach_button = quick_wait.until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            attach_button.click()
            break
        except Exception as error:
            last_error = error
    else:
        raise RuntimeError(f"Could not click the attachment control: {last_error}")

    time.sleep(2)

    file_input = wait.until(
        EC.presence_of_element_located(
            (By.XPATH, "//input[@type='file']")
        )
    )
    file_input.send_keys("\n".join(pdf_files))

    # Allow Outlook time to upload all selected files.
    time.sleep(UPLOAD_WAIT_SECONDS)
    print(f"Attachment upload step completed for {len(pdf_files)} PDF(s).")


def click_send(driver, wait):
    send_xpaths = [
        "//button[.//span[normalize-space()='Send']]",
        "//span[normalize-space()='Send']/ancestor::button[1]",
        "//span[normalize-space()='Send']",
    ]

    last_error = None
    quick_wait = WebDriverWait(driver, 5)
    for xpath in send_xpaths:
        try:
            send_button = quick_wait.until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            send_button.click()
            print("Clicked Send.")
            return
        except Exception as error:
            last_error = error

    raise RuntimeError(f"Could not click Send: {last_error}")


def discard_failed_draft_if_possible(driver):
    """
    Best-effort cleanup after a pre-send failure. Outlook labels vary by version,
    so this deliberately does not fail the whole automation if no discard button
    can be identified.
    """
    try:
        discard_xpaths = [
            "//button[contains(@aria-label, 'Discard')]",
            "//button[contains(@title, 'Discard')]",
            "//button[contains(@aria-label, 'discard')]",
            "//button[contains(@title, 'discard')]",
        ]

        for xpath in discard_xpaths:
            candidates = visible_elements(driver, xpath)
            if candidates:
                candidates[-1].click()
                time.sleep(1)
                print("Discarded the failed draft.")
                return
    except Exception as error:
        print(f"Draft cleanup warning: {error}")

    print(
        "Could not confirm that the failed draft was discarded. "
        "The next email will be opened in a fresh compose window."
    )


#################################################
# SELECT AND LOAD EXCEL
#################################################

Excel_File = select_excel_file()

if not Excel_File:
    show_error("Error", "No Excel file selected. Automation stopped.")
    raise SystemExit(0)

# This bot writes .xlsx files. Restricting selection to .xlsx avoids .xls write errors.
Excel_Save_File = Excel_File

try:
    df = pd.read_excel(Excel_File, dtype=str, engine="openpyxl")
    df.fillna("", inplace=True)
    ensure_columns(df)
except Exception as error:
    show_error("Excel Error", f"Could not load the selected Excel file:\n\n{error}")
    raise SystemExit(1)

print(f"Excel loaded successfully: {Excel_File}")


#################################################
# OPEN BROWSER
#################################################

driver = None
sent_count = 0
failed_count = 0
no_pdf_count = 0
skipped_count = 0

try:
    options = Options()
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options,
    )
    driver.maximize_window()
    wait = WebDriverWait(driver, WAIT_SECONDS)
    driver.get(OUTLOOK_URL)

    start_popup()

    #################################################
    # PROCESS EMAILS
    #################################################

    for index, row in df.iterrows():
        facility = str(row.get("Facility", f"Excel row {index + 2}")).strip()
        send_clicked = False

        try:
            status = str(row.get("Status", "")).strip().lower()

            # Avoid resending rows already marked as sent or needing verification.
            if status == "sent" or status.startswith("sent - verify"):
                print(f"SKIP (already processed): {facility} | Status: {status}")
                skipped_count += 1
                continue

            to_email = str(row.get("To", "")).strip()
            cc_email = str(row.get("CC", "")).strip()
            subject = str(row.get("Subject", "")).strip()
            body_text = str(row.get("Email Body", ""))
            pdf_folder = str(row.get("PDF Folder Path", "")).strip()

            if not to_email:
                raise ValueError("Recipient email (To) is blank.")

            pdf_files = get_pdf_files(pdf_folder)

            if not pdf_files:
                df.at[index, "Status"] = "No PDF"
                df.at[index, "Error"] = f"No PDF found in folder: {pdf_folder}"
                no_pdf_count += 1
                update_excel(df)
                print(f"NO PDF: {facility}. Moving to the next facility.")
                continue

            print("\n" + "=" * 80)
            print(f"Processing: {facility}")
            print(f"Recipient: {to_email}")
            print(f"PDF count: {len(pdf_files)}")
            print("=" * 80)

            # Open a fresh compose window for every facility.
            click_new_email(driver, wait)

            #################################################
            # TO
            #################################################
            print("STEP 1 - TO")
            to_box = wait.until(
                EC.element_to_be_clickable(
                    (By.XPATH, "//input[@aria-label='To']")
                )
            )
            to_box.send_keys(to_email)
            to_box.send_keys(Keys.ENTER)
            time.sleep(1)

            #################################################
            # CC
            #################################################
            print("STEP 2 - CC")
            if cc_email:
                cc_box = wait.until(
                    EC.element_to_be_clickable(
                        (By.XPATH, "//input[@aria-label='Cc']")
                    )
                )
                cc_box.click()
                cc_box.send_keys(cc_email)
                cc_box.send_keys(Keys.ENTER)
                time.sleep(1)
                cc_box.send_keys(Keys.TAB)

            #################################################
            # SUBJECT
            #################################################
            print("STEP 3 - Subject")
            subject_box = wait.until(
                EC.element_to_be_clickable(
                    (By.XPATH, "//input[@placeholder='Add a subject']")
                )
            )
            subject_box.click()
            subject_box.send_keys(subject)

            #################################################
            # BODY
            #################################################
            enter_email_body(driver, wait, body_text)

            #################################################
            # ATTACH PDF
            #################################################
            attach_pdfs(driver, wait, pdf_files)

            #################################################
            # SEND EMAIL
            #################################################
            click_send(driver, wait)
            send_clicked = True

            # Record the send action immediately. If a later step fails, do not
            # incorrectly overwrite this as a definite "Failed".
            df.at[index, "Status"] = "Sent"
            df.at[index, "PDFs Sent"] = str(len(pdf_files))
            df.at[index, "Sent Time"] = datetime.now().strftime(
                "%d-%b-%Y %I:%M %p"
            )
            df.at[index, "Error"] = ""

            if not update_excel(df):
                df.at[index, "Status"] = "Sent - Verify in Outlook"
                df.at[index, "Error"] = (
                    "Send was clicked, but Excel could not be saved. "
                    "Verify delivery in Outlook Sent Items."
                )
                update_excel(df)

            sent_count += 1
            print(f"Finished send step for: {facility}")

            # Allow Outlook to finish closing the compose window before next row.
            time.sleep(3)

        except Exception as error:
            failed_count += 1
            error_text = f"{type(error).__name__}: {error}"

            print("\n" + "=" * 80)
            print(f"ERROR: {facility}")
            print(error_text)
            traceback.print_exc()
            print("=" * 80)

            if send_clicked:
                # A click occurred, so delivery is uncertain rather than a definite failure.
                df.at[index, "Status"] = "Sent - Verify in Outlook"
                df.at[index, "Error"] = (
                    "Send was clicked, but a later step failed. "
                    "Check Outlook Sent Items before retrying. " + error_text
                )
            else:
                df.at[index, "Status"] = "Failed"
                df.at[index, "Error"] = error_text
                discard_failed_draft_if_possible(driver)

            # Never let an Excel-save error inside the exception handler terminate
            # the loop. The next facility will still be attempted.
            saved = update_excel(df)
            if not saved:
                print(
                    "WARNING: Could not persist this status to any Excel file. "
                    "The current status is only in memory."
                )

            print(f"Continuing to the next Excel row after: {facility}")
            continue

    # Final save attempt for all statuses held in memory.
    if not update_excel(df):
        print("FINAL WARNING: The latest statuses could not be saved.")

finally:
    if driver is not None:
        try:
            driver.quit()
        except WebDriverException:
            pass

    print("\nAutomation run finished.")
    print(f"Sent / send-clicked : {sent_count}")
    print(f"Failed / verify     : {failed_count}")
    print(f"No PDF              : {no_pdf_count}")
    print(f"Already sent/skipped: {skipped_count}")
    print(f"Latest Excel output : {Excel_Save_File or Excel_File}")

    final_popup(sent_count, failed_count, no_pdf_count, skipped_count)
