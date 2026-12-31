"""
download_patient_pdfs.py

Automates pulling each patient's file from https://ecm.thesnfist.com/ and
marks the result ("PDF downloaded" / "PDF not found") back into your Excel
sheet, one row at a time, saving after every row so nothing is lost if it
gets interrupted partway through.

YOU LOG IN MANUALLY. The script opens Chrome, waits for you to log in by
hand, then takes over from "Explore Patients" onward.

------------------------------------------------------------------
BEFORE YOU RUN IT
------------------------------------------------------------------
pip install selenium openpyxl

The site's exact HTML structure was described to me, not inspected live,
so the CSS/XPath selectors below are my best match to what you pasted.
If a step fails (e.g. "Explore Patients not found"), tell me the exact
error and I will adjust the selector -- these are the first three things
that typically need a tweak on a real run:
    - EXPLORE_PATIENTS_TEXT click target
    - the results-table row selector (SEARCH_RESULT_ROW_XPATH)
    - the download icon's clickable parent
------------------------------------------------------------------
"""

import sys
import time
import shutil
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    ElementClickInterceptedException,
)

# ----------------------------------------------------------------
# CONFIG -- adjust here if needed
# ----------------------------------------------------------------
SITE_URL = "https://ecm.thesnfist.com/"
SEARCH_TIMEOUT = 12          # seconds to wait for a patient search result
CLICK_TIMEOUT = 15           # seconds to wait for buttons/links to appear
DOWNLOAD_WAIT_TIMEOUT = 30   # seconds to wait for the PDF to finish downloading
STATUS_DOWNLOADED = "PDF downloaded"
STATUS_NOT_FOUND = "PDF not found"


def pick_file(title, filetypes):
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askopenfilename(title=title, filetypes=filetypes)
    root.destroy()
    return path


def pick_folder(title):
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askdirectory(title=title)
    root.destroy()
    return path


def popup_ok(title, message):
    """Show a popup with an OK button and block until the user clicks it."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showinfo(title, message, parent=root)
    root.destroy()


def safe_click(driver, element):
    """Scroll an element into view and click it, falling back to a JS click
    if a normal click gets intercepted (common with sticky headers/overlays)."""
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
    time.sleep(0.2)
    try:
        element.click()
    except ElementClickInterceptedException:
        driver.execute_script("arguments[0].click();", element)


def wait_for_new_download(download_dir, before_files, timeout):
    """Poll the download folder until a new, fully-downloaded file appears
    (Chrome writes '<name>.crdownload' while a download is in progress)."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        current_files = set(Path(download_dir).iterdir())
        new_files = [
            f for f in (current_files - before_files)
            if f.is_file() and not f.name.endswith(".crdownload")
        ]
        if new_files:
            # Make sure the file is done growing (still could be mid-write briefly)
            f = new_files[0]
            size1 = f.stat().st_size
            time.sleep(0.5)
            size2 = f.stat().st_size
            if size1 == size2 and size1 > 0:
                return f
        time.sleep(0.5)
    return None


def click_explore_patients(driver):
    wait = WebDriverWait(driver, CLICK_TIMEOUT)
    span = wait.until(
        EC.presence_of_element_located(
            (By.XPATH, "//span[normalize-space()='Explore Patients']")
        )
    )
    # The clickable element is usually an ancestor <a> or <li> wrapping the span.
    target = span
    for xp in ["./ancestor::a[1]", "./ancestor::li[1]", "./ancestor::button[1]"]:
        try:
            target = span.find_element(By.XPATH, xp)
            break
        except NoSuchElementException:
            continue
    safe_click(driver, target)


def search_patient(driver, patient_id):
    wait = WebDriverWait(driver, CLICK_TIMEOUT)
    # Wait for it to be truly clickable (visible + enabled), not just present
    # in the DOM -- right after navigating back, the page can still be
    # rendering and the input isn't interactable yet even though it exists.
    search_box = wait.until(
        EC.element_to_be_clickable((By.CSS_SELECTOR, "input[name='patientId']"))
    )
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", search_box)

    try:
        search_box.click()
        search_box.clear()
        search_box.send_keys(str(patient_id))
    except Exception:
        # Fallback: set the value via JS and fire the events Angular listens
        # for, in case normal Selenium typing couldn't reach the element.
        driver.execute_script(
            """
            const el = arguments[0];
            const val = arguments[1];
            const nativeInputValueSetter = Object.getOwnPropertyDescriptor(
                window.HTMLInputElement.prototype, 'value'
            ).set;
            nativeInputValueSetter.call(el, val);
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
            """,
            search_box,
            str(patient_id),
        )
    time.sleep(1.5)  # let the Angular table filter/react


def find_and_click_patient_row(driver, patient_id):
    """Returns True if the patient row was found and clicked, False if not found."""
    try:
        row = WebDriverWait(driver, SEARCH_TIMEOUT).until(
            EC.presence_of_element_located((
                By.XPATH,
                f"//td[contains(@class,'pointer') and normalize-space(text())='{patient_id}']"
            ))
        )
    except TimeoutException:
        return False
    safe_click(driver, row)
    return True


def click_demographics(driver):
    wait = WebDriverWait(driver, CLICK_TIMEOUT)
    span = wait.until(
        EC.presence_of_element_located(
            (By.XPATH, "//span[contains(@class,'primary-menu') and normalize-space()='Demographics']")
        )
    )
    target = span
    for xp in ["./ancestor::a[1]", "./ancestor::li[1]", "./ancestor::button[1]"]:
        try:
            target = span.find_element(By.XPATH, xp)
            break
        except NoSuchElementException:
            continue
    safe_click(driver, target)


def click_view_files(driver):
    wait = WebDriverWait(driver, CLICK_TIMEOUT)
    btn = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "button[data-pendo='patient-sidebar-view-files']")
        )
    )
    safe_click(driver, btn)


def click_download_icon(driver):
    wait = WebDriverWait(driver, CLICK_TIMEOUT)
    icon = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "i.uil.uil-download-alt.uil-nova")
        )
    )
    target = icon
    for xp in ["./ancestor::button[1]", "./ancestor::a[1]"]:
        try:
            target = icon.find_element(By.XPATH, xp)
            break
        except NoSuchElementException:
            continue
    safe_click(driver, target)


def safe_save(wb, excel_path, retries=3, delay=2):
    """Save the workbook, retrying if the file is temporarily locked (e.g.
    still open in Excel, or briefly locked by OneDrive sync). If it still
    can't save, falls back to a timestamped backup file so progress is
    never lost."""
    for attempt in range(1, retries + 1):
        try:
            wb.save(excel_path)
            return excel_path
        except PermissionError:
            if attempt < retries:
                print(
                    f"  Could not save '{Path(excel_path).name}' "
                    f"(is it open in Excel?). Retrying in {delay}s... "
                    f"({attempt}/{retries})"
                )
                time.sleep(delay)
            else:
                backup_path = str(
                    Path(excel_path).with_name(
                        f"{Path(excel_path).stem}_BACKUP_{int(time.time())}.xlsx"
                    )
                )
                print(
                    f"  Still couldn't save (file may be open in Excel). "
                    f"Saved progress to '{backup_path}' instead.\n"
                    f"  >>> CLOSE THE EXCEL FILE, then re-run so it saves to the original file. <<<"
                )
                wb.save(backup_path)
                return backup_path
    return excel_path


def dump_debug_info(driver, label, max_dumps=5, _counts={}):
    """Save a screenshot + page HTML + current URL so we can diagnose a
    selector mismatch without needing live access to the site. Capped per
    label-prefix so a long run doesn't fill the disk with screenshots."""
    prefix = label.split("_")[0]
    _counts[prefix] = _counts.get(prefix, 0) + 1
    if _counts[prefix] > max_dumps:
        return
    debug_dir = Path("selenium_debug")
    debug_dir.mkdir(exist_ok=True)
    ts = int(time.time())
    base = debug_dir / f"{label}_{ts}"
    try:
        driver.save_screenshot(str(base) + ".png")
        with open(str(base) + ".html", "w", encoding="utf-8") as f:
            f.write(driver.page_source)
        print(f"  [debug] Saved screenshot + HTML to {base}.png / {base}.html")
        print(f"  [debug] Current URL: {driver.current_url}")
    except Exception as debug_err:
        print(f"  [debug] Could not save debug info: {debug_err}")


def main():
    print("Select your input Excel file...")
    excel_path = pick_file(
        "Select the patient list Excel file",
        [("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
    )
    if not excel_path:
        print("No file selected. Exiting.")
        return

    print("Select (or create) a folder to save downloaded PDFs into...")
    download_dir = pick_folder("Select download folder for patient PDFs")
    if not download_dir:
        print("No folder selected. Exiting.")
        return
    download_dir = str(Path(download_dir).resolve())

    # --- Load the workbook, find the patientId / Status columns ---
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    headers = {}
    for col_idx, cell in enumerate(ws[1], start=1):
        if cell.value:
            headers[str(cell.value).strip()] = col_idx

    if "patientId" not in headers:
        print("Could not find a 'patientId' column in row 1. Check the header spelling.")
        return

    patient_col = headers["patientId"]
    if "Status" in headers:
        status_col = headers["Status"]
    else:
        status_col = ws.max_column + 1
        ws.cell(row=1, column=status_col, value="Status")

    # --- Configure Chrome to auto-save downloads (skips the Save As dialog) ---
    options = webdriver.ChromeOptions()
    prefs = {
        "download.default_directory": download_dir,
        "download.prompt_for_download": False,
        "plugins.always_open_pdf_externally": True,  # download PDFs instead of opening in-browser viewer
    }
    options.add_experimental_option("prefs", prefs)
    # Hide the "Chrome is being controlled by automated test software" infobar
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    options.add_argument("--disable-blink-features=AutomationControlled")
    driver = webdriver.Chrome(options=options)
    driver.maximize_window()
    driver.get(SITE_URL)

    popup_ok(
        "Log in to continue",
        "Please log in manually in the browser window.\n\n"
        "Once you're logged in and can see the dashboard, click OK to start automation.",
    )

    total = ws.max_row - 1
    for row in range(2, ws.max_row + 1):
        patient_id = ws.cell(row=row, column=patient_col).value
        if patient_id is None or str(patient_id).strip() == "":
            continue
        patient_id = str(patient_id).strip()
        print(f"\n[{row - 1}/{total}] Processing patient ID: {patient_id}")

        try:
            try:
                click_demographics(driver)
                click_explore_patients(driver)
                search_patient(driver, patient_id)
                found = find_and_click_patient_row(driver, patient_id)
            except Exception as first_err:
                # One retry for transient timing hiccups (page still
                # rendering, element briefly not interactable, etc.)
                print(f"  Retrying after transient error: {first_err}")
                time.sleep(2)
                driver.get(SITE_URL)
                time.sleep(1.5)
                click_demographics(driver)
                click_explore_patients(driver)
                search_patient(driver, patient_id)
                found = find_and_click_patient_row(driver, patient_id)

            if not found:
                print(f"  Not found in search results.")
                dump_debug_info(driver, f"notfound_{patient_id}")
                ws.cell(row=row, column=status_col, value=STATUS_NOT_FOUND)
                excel_path = safe_save(wb, excel_path)
                continue

            click_view_files(driver)

            before_files = set(Path(download_dir).iterdir())
            click_download_icon(driver)
            new_file = wait_for_new_download(download_dir, before_files, DOWNLOAD_WAIT_TIMEOUT)

            if new_file:
                # Rename so files don't collide/overwrite each other
                target_name = Path(download_dir) / f"{patient_id}{new_file.suffix}"
                if target_name.exists():
                    target_name.unlink()
                shutil.move(str(new_file), str(target_name))
                print(f"  Downloaded -> {target_name.name}")
                ws.cell(row=row, column=status_col, value=STATUS_DOWNLOADED)
            else:
                print("  Download did not complete / no file appeared.")
                ws.cell(row=row, column=status_col, value=STATUS_NOT_FOUND)

        except Exception as e:
            print(f"  ERROR on patient {patient_id}: {e}")
            dump_debug_info(driver, f"patient_{patient_id}")
            ws.cell(row=row, column=status_col, value=STATUS_NOT_FOUND)

        excel_path = safe_save(wb, excel_path)  # save progress after every single row

        # Go back to the site root / Explore Patients list for the next search
        driver.get(SITE_URL)
        time.sleep(1.5)

    print(f"\nDone. Results saved back into: {excel_path}")
    driver.quit()
    popup_ok("Automation completed", "Automation completed")


if __name__ == "__main__":
    main()
