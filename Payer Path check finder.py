"""
Payerpath lookup: find the Check # and Remittance for each claim row in Excel.

Input Excel (sheet 1), header row required:
    Date From | Date Through | Patient Control Number
The script adds/fills these columns:
    Check Number | Remittance | Status
Output: <input>_updated.xlsx (original file is left untouched).

Setup:  pip install playwright openpyxl && playwright install chromium
Credentials (optional - if not set, you log in by hand in the browser):
    Windows:   set PAYERPATH_CUSTOMER_ID=...  &  set PAYERPATH_USER=...  &  set PAYERPATH_PASS=...
"""
import os
import re
import sys
from datetime import datetime, date

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# ----------------------------- CONFIG ---------------------------------
INPUT_FILE = r"C:\Users\lmahalingam\Desktop\Personal\Python\Real Project\Payer path Check finder\input_template.xlsx"

LOGIN_URL = "https://www.payerpath.com/UI/Account/Login/0"
CLAIMS_URL = "https://www.payerpath.com/UI/Claims/Claim/ListFilter?refresh=true"

CUSTOMER_ID = os.environ.get("PAYERPATH_CUSTOMER_ID", "")
USERNAME = os.environ.get("PAYERPATH_USER", "")
PASSWORD = os.environ.get("PAYERPATH_PASS", "")

DATE_FORMAT = "%m/%d/%Y"              # portal's date format

# The dates in your Excel are single days (e.g. 04/29/2026 - 04/29/2026). If the claim was created
# on a different day, the search finds nothing. The PCN is unique, so a wide range is safer.
USE_EXCEL_DATES = True                # True = use Date From / Date Through from each Excel row
WIDE_DATE_FROM = "01/01/2025"
WIDE_DATE_THROUGH = datetime.now().strftime(DATE_FORMAT)   # today
RETRY_WIDE_IF_NOT_FOUND = False       # True = if the Excel dates find nothing, retry once with the wide range
USE_TRANSMITTED_FILTER = True         # False = search all statuses, not only "Transmitted"
HEADLESS = False                      # keep False: login may need a manual step
RESULT_WAIT_MS = 10_000

# Results-grid hooks taken from the page HTML you shared
CHECK_DIV = "div[style*='50.8' i]"           # <div style="WIDTH:50.80mm;">CHECK#</div>
REMIT_SPAN = "span[title='Remittance']"      # <span title="Remittance">$</span> + amount
REMIT_LINK = "a.listactionlink[title='Remittance']"   # the link that wraps the "$": onclick="return CallAction(this)"
# -----------------------------------------------------------------------

OUT_COLS = ["Check Number", "Remittance", "Status", "Row Text"]


def to_text(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime(DATE_FORMAT)
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def login(page):
    """Auto-login if credentials are set, otherwise wait for you to log in by hand."""
    if CUSTOMER_ID and USERNAME and PASSWORD:
        page.fill("#CustomerName", CUSTOMER_ID)
        page.fill("#UserName", USERNAME)
        page.fill("#Password", PASSWORD)
        submit = page.locator("input[type='submit'], button[type='submit']").first
        if submit.count():
            submit.click()
        else:
            page.press("#Password", "Enter")
    else:
        print("No credentials set - please log in manually in the browser window.")

    # Wait until we are off the login page (gives you time for any verification code)
    page.wait_for_url(lambda u: "/Account/Login" not in u, timeout=120_000)
    page.wait_for_load_state("networkidle")


def set_datepicker(page, selector, value):
    field = page.locator(selector)
    field.click(timeout=FAST)
    field.fill(value, timeout=FAST)
    field.press("Tab", timeout=FAST)
    page.keyboard.press("Escape")


FAST = 3_000   # ms to wait for a normal click/fill before using the JavaScript fallback


def open_filter_panel(page):
    """If the filter fields are hidden (collapsed panel), try to expand it."""
    if page.locator("#CreateDate_From").is_visible():
        return
    for sel in ("text=/^\\s*(Show )?Filters?\\s*$/i", "a:has-text('Filter')", "button:has-text('Filter')",
                ".filter-toggle", "[data-toggle='collapse']"):
        loc = page.locator(sel).first
        try:
            if loc.count() and loc.is_visible():
                loc.click(timeout=FAST)
                page.wait_for_timeout(500)
                if page.locator("#CreateDate_From").is_visible():
                    return
        except Exception:
            pass


def set_radio(page, selector):
    """Tick a radio button; if it is hidden/styled, click its label, then fall back to JavaScript."""
    loc = page.locator(selector)
    try:
        loc.check(timeout=FAST)
        return
    except Exception:
        pass
    label = page.locator(f"label[for='{selector.lstrip('#')}']")
    try:
        label.first.click(timeout=FAST)
        if loc.is_checked():
            return
    except Exception:
        pass
    loc.evaluate("""el => { el.checked = true;
        el.dispatchEvent(new Event('click', {bubbles:true}));
        el.dispatchEvent(new Event('change', {bubbles:true})); }""")


def set_text(page, selector, value, picker=False):
    """Fill a text box; if it is hidden, set the value with JavaScript."""
    loc = page.locator(selector)
    try:
        if picker:
            set_datepicker(page, selector, value)
        else:
            loc.fill(value, timeout=FAST)
    except Exception:
        pass
    # Verify: the box must hold exactly what we typed (date pickers sometimes reformat or reset it)
    try:
        ok = loc.input_value() == value
    except Exception:
        ok = False
    if not ok:
        loc.evaluate("""(el, v) => { el.value = v;
            el.dispatchEvent(new Event('input', {bubbles:true}));
            el.dispatchEvent(new Event('change', {bubbles:true})); }""", value)
        if picker:
            page.keyboard.press("Escape")


def click_button(page, selector):
    loc = page.locator(selector)
    try:
        loc.click(timeout=FAST)
    except Exception:
        loc.evaluate("el => el.click()")


def lookup(page, claims_url, date_from, date_through, pcn):
    """Filter on the three inputs. Returns (check_number, remittance, status)."""
    page.goto(claims_url)
    page.wait_for_load_state("networkidle")

    if not getattr(page, "_shot_done", False):       # one screenshot to help debugging
        page.screenshot(path="claims_page.png", full_page=True)
        page._shot_done = True

    open_filter_panel(page)
    if USE_TRANSMITTED_FILTER:
        set_radio(page, "#TransmissionStatusType_1")
    set_text(page, "#CreateDate_From", date_from, picker=True)
    set_text(page, "#CreateDate_Through", date_through, picker=True)
    set_text(page, "#PatientControlNumber_From", pcn)
    # Range filter: if there is a "Through" box, use the same number so it is an exact match
    if page.locator("#PatientControlNumber_Through").count():
        set_text(page, "#PatientControlNumber_Through", pcn)

    first = not getattr(page, "_diag_done", False)
    if first:                                        # diagnostics for the first row only
        page._diag_done = True
        print("--- DIAGNOSTICS (first row) ---")
        for sel in ("#TransmissionStatusType_1", "#CreateDate_From", "#CreateDate_Through",
                    "#PatientControlNumber_From", "#applyfilter"):
            loc = page.locator(sel)
            print(f"  {sel}: found={loc.count()} visible={loc.first.is_visible() if loc.count() else False}")
        print("  TransmissionStatusType_1 checked:", page.locator("#TransmissionStatusType_1").is_checked())
        print("  PCN box value:", page.locator("#PatientControlNumber_From").input_value())
        print("  Date From box :", page.locator("#CreateDate_From").input_value(), "(wanted", date_from + ")")
        print("  Date Through box:", page.locator("#CreateDate_Through").input_value(), "(wanted", date_through + ")")
        page.screenshot(path="filters_filled.png", full_page=True)

    click_button(page, "#applyfilter")
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(1500)                      # let the results grid draw

    if first:
        print("  URL after Apply:", page.url)
        print("  Check cells found:", page.locator(CHECK_DIV).count())
        print("  table rows on page:", page.locator("tr").count())
        print("  first 300 chars of page text:", page.locator("body").inner_text()[:300].replace("\n", " | "))
        page.screenshot(path="after_apply.png", full_page=True)
        print("--- saved filters_filled.png and after_apply.png ---")

    found = wait_for_results(page)
    if not found:
        dump_debug(page, pcn)
        # The Check # cell was not recognised - but the "$" Remittance link may still be there. Click it.
        popup = click_remittance_for_pcn(page, pcn)
        if popup is not None:
            return (check_from(popup), money_from(popup),
                    "Found via Remittance click" if money_from(popup) or check_from(popup)
                    else "Remittance clicked - nothing readable", popup.replace("\n", " | ")[:500])
        body = page.locator("body").inner_text()
        pcn_row = page.locator("tr", has_text=pcn)
        if pcn_row.count():
            txt = " | ".join(t for t in pcn_row.first.inner_text().split("\n") if t.strip())
            return "", "", "PCN row found - Check # cell not recognised", txt[:500]
        if re.search(r"no (records|claims|results|data)|0 (records|results)", body, re.I):
            return "", "", "No claims for this filter", ""
        rows_n = page.locator("tr").count()
        return "", "", f"Not Found (page has {rows_n} table rows)", ""

    # Prefer rows that mention this PCN; if the grid does not show the PCN, keep all rows
    mine = [f for f in found if pcn.lower() in f["text"].lower()]
    use = mine or found
    checks = [f["check"] for f in use]
    remits = [f["remit"] if re.search(r"\d", f["remit"]) else "" for f in use]   # "$" alone = no amount
    status = "Found" if len(use) == 1 else f"Found ({len(use)} rows)"
    if not any(remits):
        # Amount is not in the grid - click the "$" (Remittance) link and read what opens
        for i, c in enumerate(checks):
            remits[i] = read_remittance_by_click(page, c, pcn)
        status += " (via click)" if any(remits) else " - remittance not read"
        if not any(remits):
            dump_debug(page, pcn)
    return "; ".join(checks), "; ".join(remits), status, " || ".join(f["text"].replace("\n", " | ")[:300] for f in use)


MONEY = re.compile(r"\$\s*[\d,]+\.\d{2}|\$\s*[\d,]+\b")
DIALOG_SEL = ".modal.in, .modal.show, .modal:visible, [role=dialog], .ui-dialog, .popover, .bootbox"


def money_from(text):
    m = MONEY.search(text or "")
    return re.sub(r"\s+", "", m.group(0)) if m else ""


# JavaScript: find a visible Check # cell (the div with WIDTH:50.80mm) and the text around it
POPUP_JS = r"""
(sel) => {
  for (const div of document.querySelectorAll(sel)) {
    if (!div.getClientRects().length) continue;
    const check = (div.innerText || div.textContent || '').trim();
    if (!check) continue;
    let node = div, txt = '';
    for (let i = 0; i < 12 && node; i++, node = node.parentElement) {
      txt = node.innerText || '';
      if (/\$\s*[\d,]+(\.\d{2})?/.test(txt)) break;      // stop at the smallest block that has an amount
    }
    return {check: check, text: txt.slice(0, 3000), full: (document.body.innerText || '').slice(0, 12000)};
  }
  return null;
}
"""

_popup_debug_count = 0


def poll_popup(context, timeout_ms=12_000):
    """After clicking '$': wait until a Check # cell appears in ANY tab or iframe."""
    waited = 0
    while waited <= timeout_ms:
        for pg in context.pages:
            for fr in pg.frames:
                try:
                    hit = fr.evaluate(POPUP_JS, CHECK_DIV)
                except Exception:
                    continue
                if hit:
                    return hit, pg
        context.pages[0].wait_for_timeout(500)
        waited += 500
    return None, None


def click_and_capture(page, span, pcn):
    """Click a '$' Remittance link and return the text of whatever opens
    (dialog, iframe, new tab, or text that appears on the page)."""
    global _popup_debug_count
    safe = "".join(ch for ch in pcn if ch.isalnum())[:30]
    ctx = page.context
    before_pages = list(ctx.pages)
    before_lines = set(page.locator("body").inner_text().splitlines())
    span.scroll_into_view_if_needed(timeout=FAST)
    clickable(span).click(timeout=FAST)

    # A) the popup shows the Check # cell (the div you identified) - wait for it, up to 12 s
    hit, hit_page = poll_popup(ctx)
    if _popup_debug_count < 3 or not hit:           # keep evidence for the first rows / any failure
        _popup_debug_count += 1
        try:
            (hit_page or page).screenshot(path=f"popup_{safe}.png", full_page=True)
            with open(f"popup_{safe}.html", "w", encoding="utf-8") as fh:
                fh.write((hit_page or page).content())
        except Exception:
            pass
    text = None
    if hit:
        pay = payment_from(hit.get("full", "")) or payment_from(hit["text"])
        # Payment # (e.g. V2571247) is the real check/EFT number; the 50.80mm cell can be the NPI
        prefix = f"Payment # {pay}" if pay else f"Check # {hit['check']}"
        text = f"{prefix}\n{hit['text']}"

    # B) fallbacks: a dialog on the page, or text that appeared
    if text is None:
        dlg = page.locator(DIALOG_SEL).locator("visible=true").first
        frame_text = ""
        for fr in page.frames[1:]:                  # popup loaded inside an iframe, without the Check # div
            try:
                t = fr.locator("body").inner_text(timeout=2000)
            except Exception:
                continue
            if money_from(t) or check_from(t):
                frame_text = t
                break
        if frame_text:
            text = frame_text
        elif dlg.count():
            text = dlg.inner_text()
        else:
            after = page.locator("body").inner_text().splitlines()
            text = "\n".join(ln for ln in after if ln not in before_lines)

    # tidy up so the next row starts clean
    for pg in ctx.pages:
        if pg not in before_pages:
            try:
                pg.close()
            except Exception:
                pass
    try:
        page.keyboard.press("Escape")
    except Exception:
        pass
    return text


def clickable(span):
    """The '$' is often inside a link/button - click that, otherwise the span itself."""
    link = span.locator("xpath=ancestor-or-self::a[contains(@class,'listactionlink')][1]")
    if not link.count():
        link = span.locator("xpath=ancestor-or-self::*[self::a or self::button or @onclick][1]")
    return link if link.count() else span


PAYMENT_RE = re.compile(r"Payment\s*(?:#|No\.?|Number)\s*[:\-]?[\s|:]*([A-Za-z0-9][A-Za-z0-9\-]{3,29})")


def payment_from(text):
    """'Payment #: V2571247' -> 'V2571247' (works with tabs, line breaks or ' | ' between label and value)."""
    m = PAYMENT_RE.search(text or "")
    return m.group(1) if m else ""


def check_from(text):
    pay = payment_from(text)
    if pay:
        return pay
    """Pull a check # out of popup text: after a 'Check' label, else a token like 26126B1001586295."""
    m = re.search(r"check\s*(?:#|no\.?|number)?\s*[:\-]?\s*([A-Z0-9]{8,25})\b", text or "", re.I)
    if m and re.search(r"\d", m.group(1)):
        return m.group(1)
    m = re.search(r"\b(?=[A-Z0-9]*\d)(?=[A-Z0-9]*[A-Z])[A-Z0-9]{12,20}\b", text or "")
    return m.group(0) if m else ""


def read_remittance_by_click(page, check, pcn):
    """Click the '$' of the row with this check # and read the amount that opens."""
    try:
        cell = page.locator(CHECK_DIV).filter(has_text=check).first
        row = cell.locator("xpath=ancestor::*[.//span[@title='Remittance']][1]")
        return money_from(click_and_capture(page, row.locator(REMIT_SPAN).first, pcn))
    except Exception as e:
        print("   click-read failed:", str(e).splitlines()[0])
        return ""


def click_remittance_for_pcn(page, pcn):
    """No Check # cell was recognised, but the '$' links may be on the page.
    Click the one in the row of this PCN (or the only/first one) and read the popup."""
    spans = page.locator(REMIT_SPAN).locator("visible=true")
    n = spans.count()
    if n == 0:
        return None
    target = None
    for i in range(min(n, 50)):
        sp = spans.nth(i)
        mine = sp.evaluate("""(el, p) => { let n = el;
            for (let i = 0; i < 10 && n; i++, n = n.parentElement) {
              if ((n.innerText || '').includes(p))
                return n.querySelectorAll('span[title="Remittance"]').length === 1; }
            return false; }""", pcn)
        if mine:
            target = sp
            break
    if target is None and n == 1:
        target = spans.first
    if target is None:
        return None
    text = click_and_capture(page, target, pcn)
    return text


# JavaScript run inside the page: finds every Check # cell and its Remittance amount.
# It does not depend on <tr>/<td> - it works from the two elements you identified.
EXTRACT_JS = r"""
(sel) => {
  const out = [];
  document.querySelectorAll(sel).forEach(div => {
    if (!div.getClientRects().length) return;          // skip hidden / template elements
    const check = (div.innerText || div.textContent || '').trim();
    if (!check) return;
    // the "row" = nearest table row / grid row, else keep climbing until a Remittance span is inside
    let row = div.closest('tr, [role=row], .row, li');
    let span = row ? row.querySelector('span[title="Remittance"]') : null;
    let node = div.parentElement;
    while (!span && node && node !== document.body) {
      span = node.querySelector('span[title="Remittance"]');
      if (span) row = node;
      node = node.parentElement;
    }
    let remit = '';
    if (span) {
      remit = (span.parentElement.innerText || '').trim();
      if (!/\d/.test(remit)) {                       // amount is in the next cell/element
        const cell = span.closest('td, div');
        const nxt = cell && cell.nextElementSibling;
        if (nxt) remit = '$' + (nxt.innerText || '').trim().replace(/^\$/, '');
      }
    }
    const text = row ? (row.innerText || '') : '';
    if (!/\d/.test(remit)) {                          // last resort: first money value in the row
      const m = text.match(/\$\s*[\d,]+(\.\d{2})?/);
      if (m) remit = m[0].replace(/\s+/g, '');
    }
    out.push({check: check, remit: remit.replace(/\s+/g, ''), text: text});
  });
  return out;
}
"""


def wait_for_results(page, timeout_ms=None):
    """Poll the page (and any iframes) until Check # cells show up."""
    timeout_ms = timeout_ms or RESULT_WAIT_MS
    waited = 0
    while waited <= timeout_ms:
        for frame in page.frames:
            try:
                found = frame.evaluate(EXTRACT_JS, CHECK_DIV)
            except Exception:
                continue
            if found:
                return found
        page.wait_for_timeout(500)
        waited += 500
    return []


def dump_debug(page, pcn):
    """Save what the page looked like so the selectors can be corrected."""
    safe = "".join(ch for ch in pcn if ch.isalnum())[:30]
    try:
        page.screenshot(path=f"debug_{safe}.png", full_page=True)
        with open(f"debug_{safe}.html", "w", encoding="utf-8") as fh:
            fh.write(page.content())
    except Exception:
        pass


def save_workbook(wb, out_path):
    try:
        wb.save(out_path)
    except PermissionError:
        print(f"!! Cannot save {out_path} - close it in Excel. Will retry on the next row.")


def main():
    in_path = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    out_path = in_path.rsplit(".", 1)[0] + "_updated.xlsx"

    if not os.path.exists(in_path):
        sys.exit(f"Input file not found: {in_path}")

    resume = os.path.exists(out_path)
    wb = load_workbook(out_path if resume else in_path)   # resume from the previous run if there is one
    ws = wb.active
    if resume:
        print("Resuming from", out_path, "(rows already marked Found are skipped)")

    headers = {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}
    for needed in ("Date From", "Date Through", "Patient Control Number"):
        if needed not in headers:
            sys.exit(f"Input Excel must have a '{needed}' column.")
    for name in OUT_COLS:                      # add output columns if missing
        if name not in headers:
            headers[name] = ws.max_column + 1
            ws.cell(row=1, column=headers[name], value=name)

    total = ws.max_row - 1
    errors_in_a_row = 0

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        page = browser.new_context().new_page()
        page.set_default_timeout(20_000)

        page.goto(LOGIN_URL)
        login(page)

        # Everything below must stay INSIDE the "with" block, while the browser is open
        for r in range(2, ws.max_row + 1):
            d_from = to_text(ws.cell(r, headers["Date From"]).value)
            d_thru = to_text(ws.cell(r, headers["Date Through"]).value)
            pcn = to_text(ws.cell(r, headers["Patient Control Number"]).value)
            if not pcn:
                continue                         # blank row

            prev = ws.cell(r, headers["Status"]).value
            if prev and str(prev).startswith("Found"):
                continue                         # already done in an earlier run
            check, remit, status, rtext = "", "", "", ""    # always defined, whatever happens below
            if not USE_EXCEL_DATES:
                d_from, d_thru = WIDE_DATE_FROM, WIDE_DATE_THROUGH
            if not d_from or not d_thru:
                status = "Skipped (dates missing)"
            else:
                try:
                    check, remit, status, rtext = lookup(page, CLAIMS_URL, d_from, d_thru, pcn)
                    if (USE_EXCEL_DATES and RETRY_WIDE_IF_NOT_FOUND and not check and not remit
                            and not status.startswith("Found")):
                        check, remit, status, rtext = lookup(page, CLAIMS_URL, WIDE_DATE_FROM, WIDE_DATE_THROUGH, pcn)
                        status += " (wide dates)"
                    errors_in_a_row = 0
                except Exception as e:           # keep going on a bad row
                    if "has been closed" in str(e):
                        print("The browser window was closed - stopping. Please leave it open while the bot runs.")
                        save_workbook(wb, out_path)
                        return
                    status = f"Error: {str(e).splitlines()[0]}"
                    errors_in_a_row += 1
                    print("ERROR on row", r, "-", status)
                    try:
                        page.screenshot(path=f"error_row_{r}.png")
                    except Exception:
                        pass

            ws.cell(r, headers["Check Number"], check).number_format = "@"
            ws.cell(r, headers["Remittance"], remit)
            ws.cell(r, headers["Status"], status)
            ws.cell(r, headers["Row Text"], rtext)
            print(f"[{r - 1}/{total}] PCN {pcn}: {status} | Check {check} | {remit}")
            save_workbook(wb, out_path)          # save after every row so nothing is lost
            if errors_in_a_row >= 3:             # something is wrong with the page - stop early
                print("Stopping: 3 errors in a row. Check claims_page.png and error_row_*.png.")
                break

        browser.close()

    save_workbook(wb, out_path)
    print("Done. Saved:", out_path)


if __name__ == "__main__":
    main()