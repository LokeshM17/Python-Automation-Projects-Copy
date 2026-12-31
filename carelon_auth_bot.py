"""
Carelon ProviderConnect - Authorization request bot (Python + Selenium)

For every patient row in patients.xlsx the bot submits one authorization
request per vendor (radio button index 0..5) and writes the captured
authorization details to auth_results.xlsx (a separate workbook).

Usage:
    pip install -r requirements.txt
    python carelon_auth_bot.py                # real run
    python carelon_auth_bot.py --dry-run      # fills everything, stops BEFORE "Accept"
    python carelon_auth_bot.py --limit 1      # only first patient (good for first test)

You log in manually (SSO / MFA safe). The bot waits for you to press Enter.
"""
import argparse
import logging
import re
import time
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    NoAlertPresentException,
    StaleElementReferenceException,
    TimeoutException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait

# ----------------------------------------------------------------------------
# CONFIG - everything that was "default" in your navigation notes lives here
# ----------------------------------------------------------------------------
PORTAL_URL = "https://www.valueoptions.com/pc/eProvider/providerLogin.do"
INPUT_FILE = "patients.xlsx"
OUTPUT_FILE = "auth_results.xlsx"
SCREENSHOT_DIR = Path("screenshots")
VENDOR_COUNT = 6          # radio buttons per patient
TIMEOUT = 25              # seconds for normal waits

CONTACT_NAME = "teri"
PHONE = ("660", "677", "5570")
FIRST_CONTACT_DATE = "12282018"   # first contact / appt / accept / face-to-face
TREATMENT_PLAN_DATE = "12282021"
DIAGNOSIS_CATEGORY = "DPDO"       # Depressive Disorders

# Risk / symptom radios that are all answered "N"
RISK_RADIOS_N = [
    "reviewDetail3.clientRiskSelf", "reviewDetail3.clientRiskOthers",
    "reviewDetail2.moodDisturbancesCode", "reviewDetail2.weightLossEatingDisorderCode",
    "reviewDetail2.anxietyConditionCode", "reviewDetail2.medPhyConditionCode",
    "reviewDetail2.psyHalluDeluCode", "reviewDetail2.subsAbuseDependanceCode",
    "reviewDetail2.thinkCogMemConProblemsCode", "reviewDetail2.jobSchoolPerformanceProblemsCode",
    "reviewDetail2.impReckAggrBehaviorCode", "reviewDetail2.socialFuncRelMariFamProblemsCode",
    "reviewDetail2.dailyActivitiesProblemsCode", "reviewDetail2.legalFinancialProblemsCode",
    "reviewDetail2.impairLosstrauma",
]

# Order of the <div class="display"> values on the confirmation page.
# Only the first (auth number) is certain - rename the rest to match the screen labels.
RESULT_FIELDS = [
    "Auth Number", "Reference ID", "Review Type", "Request Date",
    "Authorized Date Range", "Requested Start Date", "Provider Code", "Provider ID",
]
AUTH_REGEX = re.compile(r"^\d{5,6}-\d+-\d+$")   # e.g. 103126-2-43

OUT_COLUMNS = ["Timestamp", "Member ID", "Vendor #", "Vendor Code", "Status"] + RESULT_FIELDS + ["Message"]

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("auth-bot")


# ----------------------------------------------------------------------------
# Excel helpers
# ----------------------------------------------------------------------------
def pick_excel_file():
    """Open a normal Windows file-selection dialog and return the chosen path."""
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askopenfilename(
        title="Select the patients Excel file",
        filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
    )
    root.destroy()
    return path

def to_mmddyyyy(value):
    """Return a date as MMDDYYYY with no slashes (portal format)."""
    if isinstance(value, (datetime, date)):
        return value.strftime("%m%d%Y")
    s = re.sub(r"\D", "", str(value or ""))
    if len(s) == 7:          # leading zero lost, e.g. 7241967
        s = s.zfill(8)
    if len(s) != 8:
        raise ValueError(f"Cannot read date: {value!r}")
    return s


def read_patients(path):
    ws = load_workbook(path, data_only=True).active
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip().lower().replace(" ", "_") if h else "" for h in rows[0]]
    patients = []
    for r in rows[1:]:
        rec = dict(zip(header, r))
        if not rec.get("member_id"):
            continue
        patients.append({
            "member_id": str(rec["member_id"]).strip(),
            "dob": to_mmddyyyy(rec.get("dob")),
            "icd_code": str(rec.get("icd_code") or "").strip(),
            "start_date": to_mmddyyyy(rec["start_date"]) if rec.get("start_date")
                          else date.today().strftime("%m%d%Y"),
            "contact_name": str(rec.get("contact_name") or CONTACT_NAME),
        })
    return patients


def open_results(path):
    p = Path(path)
    if p.exists():
        wb = load_workbook(p)
        return wb, wb.active
    wb = Workbook()
    ws = wb.active
    ws.title = "Auth Results"
    ws.append(OUT_COLUMNS)
    wb.save(p)
    return wb, ws


def already_done(ws):
    done = set()
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[4] in ("SUCCESS", "ALREADY AUTHORIZED"):
            done.add((str(r[1]), int(r[2])))
    return done


def save_row(wb, ws, path, row):
    ws.append([row.get(c, "") for c in OUT_COLUMNS])
    for attempt in range(5):
        try:
            wb.save(path)
            return
        except PermissionError:
            log.warning("Close %s in Excel - retrying save...", path)
            time.sleep(3)
    raise PermissionError(f"Could not save {path}")


# ----------------------------------------------------------------------------
# Selenium helpers
# ----------------------------------------------------------------------------
class Bot:
    def __init__(self, driver, dry_run=False):
        self.d = driver
        self.dry_run = dry_run
        # StaleElementReferenceException = page was reloading while we looked: just look again
        self.wait = WebDriverWait(driver, TIMEOUT, ignored_exceptions=(StaleElementReferenceException,))

    # --- low level ---------------------------------------------------------
    def page_ready(self):
        self.wait.until(lambda d: d.execute_script("return document.readyState") == "complete")

    def click(self, locator):
        el = self.wait.until(EC.element_to_be_clickable(locator))
        try:
            el.click()
        except (ElementClickInterceptedException, StaleElementReferenceException):
            self.d.execute_script("arguments[0].click();", el)

    def set_text(self, locator, text):
        el = self.wait.until(EC.visibility_of_element_located(locator))
        el.clear()
        el.send_keys(text)

    def select(self, locator, value, reloads=False):
        el = self.wait.until(EC.presence_of_element_located(locator))
        marker = self.d.find_element(By.TAG_NAME, "html")
        Select(el).select_by_value(value)
        if reloads:                      # onchange="reloadPage()" -> wait for refresh
            try:
                WebDriverWait(self.d, 6).until(EC.staleness_of(marker))
            except TimeoutException:
                pass
            self.page_ready()

    def page_hint(self):
        """Short description of the current page for error messages."""
        try:
            heads = [h.text.strip() for h in self.d.find_elements(By.CSS_SELECTOR, "h1,h2,h3,.pageTitle,.title") if h.text.strip()]
            errs = [e.text.strip() for e in self.d.find_elements(
                By.CSS_SELECTOR, ".error, .errorMessage, .errors, [class*='error'], [class*='Error']") if e.text.strip()]
            return f"url={self.d.current_url} | headings={heads[:3]} | page_errors={errs[:3]}"
        except Exception:
            return "page info unavailable"

    def radio(self, name, value):
        """Click a radio by name/value using JS (works even if the radio is styled/offscreen)."""
        sel = f"input[name='{name}'][value='{value}']"
        try:
            el = WebDriverWait(self.d, 8).until(EC.presence_of_element_located((By.CSS_SELECTOR, sel)))
        except TimeoutException:
            raise RuntimeError(f"Radio not found: {name}={value} -> {self.page_hint()}")
        self.d.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        self.d.execute_script("arguments[0].click();", el)

    def accept_alert(self, timeout=10):
        try:
            WebDriverWait(self.d, timeout).until(EC.alert_is_present())
            alert = self.d.switch_to.alert
            log.info("Alert: %s", alert.text[:80])
            alert.accept()
            return True
        except (TimeoutException, NoAlertPresentException):
            return False

    def next(self):
        """Click Next and wait until the NEXT page has really loaded (old page goes stale)."""
        old = self.d.find_element(By.TAG_NAME, "html")
        self.click((By.XPATH, "//input[@type='button' and normalize-space(@value)='Next']"))
        try:
            WebDriverWait(self.d, 20).until(EC.staleness_of(old))
        except TimeoutException:
            log.warning("Page did not change after Next - %s", self.page_hint())
        self.page_ready()
        time.sleep(0.5)

    def home(self):
        self.click((By.XPATH, "//span[normalize-space()='ProviderConnect Home']"))
        self.accept_alert(timeout=5)     # "You have not successfully completed..." -> OK
        self.page_ready()

    # --- workflow ----------------------------------------------------------
    def start_request(self, p):
        self.click((By.XPATH, "//a[contains(@href,'rfsDisclaimer.action')]"))
        self.click((By.ID, "submitbtn"))                                   # disclaimer Next
        self.set_text((By.ID, "memberNumber"), p["member_id"])
        self.set_text((By.ID, "birthDateString"), p["dob"])
        self.click((By.ID, "btnSubmit"))                                   # Search
        self.click((By.ID, "submitbtnNext"))                               # Next
        self.page_ready()
        try:                                                               # optional step
            WebDriverWait(self.d, 4).until(EC.element_to_be_clickable((By.ID, "btnInitialReview"))).click()
            self.page_ready()
        except TimeoutException:
            pass

    def pick_vendor(self, idx):
        radios = self.wait.until(lambda d: d.find_elements(By.NAME, "vendorCapture"))
        if idx >= len(radios):
            raise RuntimeError(f"Only {len(radios)} vendor radios found, wanted index {idx}")
        r = radios[idx]
        m = re.search(r"captureVendor\('([^']+)'", r.get_attribute("onclick") or "")
        code = m.group(1) if m else ""
        self.d.execute_script("arguments[0].click();", r)
        self.click((By.XPATH, "//input[@type='button' and normalize-space(@value)='Next']"))
        self.page_ready()
        return code

    def level_of_care(self, p):
        self.set_text((By.ID, "clinicalReviewEntry.requestedStartDateStr"), p["start_date"])
        self.select((By.ID, "clinicalReviewEntry.levelOfService"), "OP", reloads=True)
        self.select((By.ID, "reviewHeader.treatmentType"), "P", reloads=True)
        self.select((By.ID, "reviewHeader.requestedLevelOfCare"), "O", reloads=True)
        self.select((By.ID, "reviewDetail1.typeOfCare"), "COTPO")          # Outpatient - Office
        self.click((By.ID, "reviewDetail.urgentIndicatorN"))
        self.click((By.XPATH, "//input[@value='Next' and contains(@onclick,'clickNext')]"))
        self.accept_alert(timeout=10)                                      # "no document attached" -> OK

    def contact_or_duplicate(self):
        def cond(d):
            if d.find_elements(By.NAME, "reviewDetail3.contactName"):
                return "ok"
            if "prior to the expiration date" in d.find_element(By.TAG_NAME, "body").text:
                return "dup"
            return False
        return WebDriverWait(self.d, TIMEOUT).until(cond)

    def contact_page(self, p):
        self.set_text((By.NAME, "reviewDetail3.contactName"), p["contact_name"])
        area = self.d.find_elements(By.CSS_SELECTOR, "input[name='reviewDetail3.phoneAreaCode']")
        area[0].clear(); area[0].send_keys(PHONE[0])
        exch = area[1] if len(area) > 1 else self.d.find_element(By.ID, "phoneExchange")
        exch.clear(); exch.send_keys(PHONE[1])
        self.set_text((By.ID, "phoneNumber"), PHONE[2])
        self.radio("reviewDetail5.newRegistration", "N")
        self.radio("reviewDetail5.stepDownToOp", "A")
        self.select((By.ID, "reviewDetail.whoCode"), "E")                  # Other
        self.set_text((By.ID, "reviewDetail5.firstContactDateStr"), FIRST_CONTACT_DATE)
        self.select((By.ID, "reviewDetail5.firstContactWas"), "T")         # Telephone
        self.select((By.ID, "reviewDetail5.referralType"), "R")            # Routine
        self.set_text((By.ID, "reviewDetail5.firstApptDateStr"), FIRST_CONTACT_DATE)
        self.set_text((By.ID, "reviewDetail5.firstApptAcceptDateStr"), FIRST_CONTACT_DATE)
        self.set_text((By.ID, "reviewDetail5.firstFace2FaceApptStr"), FIRST_CONTACT_DATE)
        self.next()

    def set_icd(self, code):
        """
        The ICD field has an onkeyup lookup that rewrites the box while you type, so fast
        typing can lose the last characters (F33.9 -> F33.). Type slowly, wait for the
        lookup, verify the value, and fall back to setting it directly + firing the events.
        """
        loc = (By.ID, "reviewDetail1.primaryBehavioralICDCode")
        norm = lambda s: re.sub(r"[^A-Z0-9]", "", (s or "").upper())
        for attempt in range(3):
            el = self.wait.until(EC.visibility_of_element_located(loc))
            el.clear()
            for ch in code:
                el.send_keys(ch)
                time.sleep(0.4)
            time.sleep(2)                                   # let the lookup finish
            el = self.d.find_element(*loc)
            if norm(el.get_attribute("value")) == norm(code):
                log.info("ICD code set: %s", el.get_attribute("value"))
                return
            self.d.execute_script(
                "const e=arguments[0]; e.value=arguments[1];"
                "e.dispatchEvent(new Event('input',{bubbles:true}));"
                "e.dispatchEvent(new KeyboardEvent('keyup',{bubbles:true}));"
                "e.dispatchEvent(new Event('change',{bubbles:true}));", el, code)
            time.sleep(2)
            el = self.d.find_element(*loc)
            if norm(el.get_attribute("value")) == norm(code):
                log.info("ICD code set (direct): %s", el.get_attribute("value"))
                return
            log.warning("ICD field shows %r, expected %r - retrying", el.get_attribute("value"), code)
        raise RuntimeError(f"ICD code would not stick: wanted {code!r}, field has {el.get_attribute('value')!r}")

    def wait_icd_description(self):
        """
        After the ICD code is entered the portal auto-fills the description box
        (primaryBehavioralICDCodeDescStr). Clicking Next before that happens makes the
        portal throw a validation error, so wait until the description has text.
        """
        loc = (By.ID, "primaryBehavioralICDCodeDescStr")
        filled = lambda d: (d.find_element(*loc).get_attribute("value") or "").strip()

        # Leave the ICD box (Tab = blur) so the lookup is triggered
        self.d.find_element(By.ID, "reviewDetail1.primaryBehavioralICDCode").send_keys(Keys.TAB)
        try:
            desc = WebDriverWait(self.d, 12).until(filled)
        except TimeoutException:
            # Nudge: focus + blur the description box to fire its own onblur lookup
            self.d.execute_script("const e=arguments[0]; e.focus(); e.blur();", self.d.find_element(*loc))
            try:
                desc = WebDriverWait(self.d, 12).until(filled)
            except TimeoutException:
                raise RuntimeError("ICD description did not auto-fill - the code may not be valid for the "
                                   "selected category (Depressive Disorders)")
        log.info("ICD description: %s", desc[:60])
        time.sleep(1)                                        # let the page settle before Next

    def diagnosis_page(self, p):
        self.select((By.ID, "reviewDetail1.primaryBehavioralDiagnosticCategory"), DIAGNOSIS_CATEGORY)
        self.set_icd(p["icd_code"])
        self.wait_icd_description()
        self.select((By.ID, "reviewDetail1.primaryMedicalDiagnosticCategory"), "UNK")
        box = self.d.find_element(By.NAME, "reviewDetail1.axis4NoneIndicator")
        if not box.is_selected():
            self.d.execute_script("arguments[0].click();", box)
        self.next()

    def risk_page(self):
        for name in RISK_RADIOS_N:
            self.radio(name, "N")
        self.radio("reviewDetail5.cooccurringMhOrSa", "U")
        self.next()
        self.next()

    def treatment_page(self):
        self.radio("reviewDetail5.psyMedEvalIndicated", "N")
        self.radio("reviewDetail5.provInfoForPeerSupport", "N")
        self.radio("reviewDetail4.familySptInvolveTreat", "N")
        self.radio("reviewDetail5.famRecMhsaTrtmt", "A")
        self.select((By.ID, "reviewDetail5.contactSchool"), "4")           # Adult not attending school
        self.select((By.ID, "reviewDetail5.contactMedProv"), "NA")
        self.select((By.ID, "reviewDetail5.contactPrevBhProv"), "N")
        self.radio("reviewDetail1.treatmentPlanDevelopedWithPatient", "N")
        self.radio("reviewDetail5.treatmentPlanExist", "N")
        self.set_text((By.ID, "reviewDetail5.dateToAchieveTpStr"), TREATMENT_PLAN_DATE)
        self.next()
        self.next()

    def accept_and_capture(self):
        self.click((By.XPATH, "//input[@name='ACCEPT' or @value='Accept']"))
        self.page_ready()

        def has_auth(d):
            vals = [" ".join(e.text.split()) for e in d.find_elements(By.CSS_SELECTOR, "div.display")]
            return vals if any(AUTH_REGEX.match(v) for v in vals) else False

        vals = WebDriverWait(self.d, TIMEOUT).until(has_auth)
        return {name: vals[i] if i < len(vals) else "" for i, name in enumerate(RESULT_FIELDS)}

    # --- one patient x one vendor -------------------------------------------
    def run_one(self, p, idx):
        out = {"Member ID": p["member_id"], "Vendor #": idx}
        self.start_request(p)
        out["Vendor Code"] = self.pick_vendor(idx)
        self.level_of_care(p)

        if self.contact_or_duplicate() == "dup":
            out["Status"] = "ALREADY AUTHORIZED"
            out["Message"] = "Start date is before last authorization expiration"
            self.home()
            return out

        self.contact_page(p)
        self.diagnosis_page(p)
        self.risk_page()
        self.treatment_page()

        if self.dry_run:
            out["Status"] = "DRY RUN"
            out["Message"] = "Stopped before Accept"
            self.home()
            return out

        out.update(self.accept_and_capture())
        out["Status"] = "SUCCESS"
        self.home()
        return out


# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default=None, help="patients Excel file (opens a file picker if omitted)")
    ap.add_argument("--output", default=None, help="results Excel file (default: auth_results.xlsx next to the input)")
    ap.add_argument("--dry-run", action="store_true", help="stop before the final Accept click")
    ap.add_argument("--limit", type=int, default=0, help="only process the first N patients")
    args = ap.parse_args()

    if not args.input:
        args.input = pick_excel_file()
        if not args.input:
            log.error("No file selected - exiting.")
            return
    if not args.output:
        args.output = str(Path(args.input).parent / OUTPUT_FILE)
    log.info("Input : %s", args.input)
    log.info("Output: %s", args.output)

    patients = read_patients(args.input)
    if args.limit:
        patients = patients[: args.limit]
    wb, ws = open_results(args.output)
    done = already_done(ws)
    SCREENSHOT_DIR.mkdir(exist_ok=True)

    driver = webdriver.Chrome()
    driver.maximize_window()
    driver.get(PORTAL_URL)
    input("Log in to ProviderConnect, land on the home page, then press Enter here...")
    bot = Bot(driver, dry_run=args.dry_run)

    failures_in_a_row = 0
    for p in patients:
        for idx in range(VENDOR_COUNT):
            if (p["member_id"], idx) in done:
                log.info("Skip %s vendor %d (already done)", p["member_id"], idx)
                continue
            log.info("Member %s - vendor %d/%d", p["member_id"], idx + 1, VENDOR_COUNT)
            try:
                row = bot.run_one(p, idx)
                failures_in_a_row = 0
            except Exception as exc:                                    # keep going
                log.exception("Failed")
                shot = SCREENSHOT_DIR / f"{p['member_id']}_v{idx}_{int(time.time())}.png"
                try:
                    driver.save_screenshot(str(shot))
                    shot.with_suffix(".html").write_text(driver.page_source, encoding="utf-8")
                    bot.accept_alert(timeout=2)
                    bot.home()
                except Exception:
                    pass
                row = {"Member ID": p["member_id"], "Vendor #": idx, "Status": "ERROR",
                       "Message": f"{type(exc).__name__}: {str(exc)[:200]}"}
                failures_in_a_row += 1
            row["Timestamp"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            save_row(wb, ws, args.output, row)
            if failures_in_a_row >= 3:
                log.error("3 failures in a row - stopping so you can check the portal.")
                driver.quit()
                return
    log.info("Finished. Results in %s", args.output)
    driver.quit()


if __name__ == "__main__":
    main()
