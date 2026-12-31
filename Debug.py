from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

import os
import re


# ============================================================
# SETTINGS
# ============================================================

DEBUG_FOLDER = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "UHC_Check_Debug"
)

os.makedirs(
    DEBUG_FOLDER,
    exist_ok=True
)


# ============================================================
# START CHROME
# ============================================================

options = Options()

driver = webdriver.Chrome(
    options=options
)

driver.maximize_window()


# ============================================================
# OPEN UHC
# ============================================================

driver.get(
    "https://www.uhcprovider.com/"
)

print()
print("=" * 80)
print("UHC CHECK NUMBER DEBUG TOOL")
print("=" * 80)
print()

print("Chrome opened.")
print("Please login to UHC manually.")
print()

input(
    "After login is completed, press ENTER here..."
)


# ============================================================
# MANUAL NAVIGATION
# ============================================================

print()
print("=" * 80)
print("MANUAL NAVIGATION")
print("=" * 80)
print()

print(
    "Navigate manually to the CLAIM DETAIL PAGE."
)

print()

print("IMPORTANT:")
print(
    "Do not go to the search page after this."
)

print(
    "Open one claim where the Check Number is visible."
)

print()

input(
    "When the claim DETAIL page is fully loaded, press ENTER..."
)


# ============================================================
# CURRENT PAGE INFORMATION
# ============================================================

print()
print("=" * 80)
print("CURRENT PAGE")
print("=" * 80)

print()

print("URL:")
print(
    driver.current_url
)

print()

print("TITLE:")
print(
    driver.title
)

print()


# ============================================================
# SAVE COMPLETE PAGE HTML
# ============================================================

html = driver.page_source

html_file = os.path.join(
    DEBUG_FOLDER,
    "claim_detail_full.html"
)

with open(
    html_file,
    "w",
    encoding="utf-8"
) as f:

    f.write(html)


print(
    f"Full HTML saved:\n{html_file}"
)


# ============================================================
# SAVE VISIBLE PAGE TEXT
# ============================================================

body_text = ""

try:

    body_text = driver.find_element(
        By.TAG_NAME,
        "body"
    ).text

except Exception as e:

    print(
        f"Could not get body text: {e}"
    )


text_file = os.path.join(
    DEBUG_FOLDER,
    "claim_detail_visible_text.txt"
)

with open(
    text_file,
    "w",
    encoding="utf-8"
) as f:

    f.write(body_text)


print(
    f"Visible text saved:\n{text_file}"
)


# ============================================================
# SEARCH PAGE FOR CHECK-RELATED TEXT
# ============================================================

print()
print("=" * 80)
print("CHECK / PAYMENT SEARCH")
print("=" * 80)


search_terms = [
    "check",
    "check number",
    "check#",
    "check no",
    "payment",
    "payment number",
    "eft",
    "payment amount"
]


for term in search_terms:

    print()
    print("-" * 80)
    print(
        f"SEARCH TERM: {term}"
    )
    print("-" * 80)

    try:

        elements = driver.find_elements(
            By.XPATH,
            f"//*[contains("
            f"translate(normalize-space(.), "
            f"'ABCDEFGHIJKLMNOPQRSTUVWXYZ', "
            f"'abcdefghijklmnopqrstuvwxyz'), "
            f"'{term.lower()}')]"
        )

        print(
            f"Elements found: {len(elements)}"
        )

        for index, element in enumerate(
            elements[:20],
            start=1
        ):

            try:

                text = element.text.strip()

                tag = element.tag_name

                outer_html = element.get_attribute(
                    "outerHTML"
                )

                print()

                print(
                    f"[{index}] TAG: {tag}"
                )

                print(
                    f"TEXT: {repr(text)}"
                )

                print(
                    "HTML:"
                )

                print(
                    outer_html[:3000]
                )

            except Exception as e:

                print(
                    f"Element read error: {e}"
                )

    except Exception as e:

        print(
            f"Search error: {e}"
        )


# ============================================================
# INSPECT ALL TABLE CELLS
# ============================================================

print()
print("=" * 80)
print("TABLE CELL INSPECTION")
print("=" * 80)

try:

    cells = driver.find_elements(
        By.XPATH,
        "//td"
    )

    print(
        f"Total <td> elements: {len(cells)}"
    )

    for index, cell in enumerate(
        cells,
        start=1
    ):

        try:

            text = cell.text.strip()

            if not text:
                continue

            print()
            print(
                f"TD #{index}"
            )

            print(
                f"TEXT: {repr(text)}"
            )

            print(
                f"DATA-TESTID: "
                f"{cell.get_attribute('data-testid')}"
            )

            print(
                f"CLASS: "
                f"{cell.get_attribute('class')}"
            )

            print(
                "OUTER HTML:"
            )

            print(
                cell.get_attribute(
                    "outerHTML"
                )[:2000]
            )

        except Exception:

            pass

except Exception as e:

    print(
        f"Table inspection error: {e}"
    )


# ============================================================
# SEARCH FOR POSSIBLE CHECK NUMBER VALUES
# ============================================================

print()
print("=" * 80)
print("POSSIBLE CHECK NUMBER VALUES")
print("=" * 80)


possible_values = set()


for element in driver.find_elements(
    By.XPATH,
    "//*"
):

    try:

        text = element.text.strip()

        if not text:
            continue

        # Only inspect reasonably short values.
        if len(text) > 100:
            continue

        # Remove spaces for checking.
        compact = re.sub(
            r"\s+",
            "",
            text
        )

        # General candidate pattern.
        if re.fullmatch(
            r"[A-Za-z0-9#\-_\/]+",
            compact
        ):

            # Avoid common labels.
            if compact.lower() not in {
                "payment",
                "provider",
                "check",
                "eft",
                "number",
                "amount",
                "date",
                "status",
                "finalized",
                "claim"
            }:

                possible_values.add(
                    text
                )

    except Exception:

        pass


for value in sorted(
    possible_values
):

    print(
        repr(value)
    )


# ============================================================
# SCREENSHOT
# ============================================================

screenshot_file = os.path.join(
    DEBUG_FOLDER,
    "claim_detail.png"
)

try:

    driver.save_screenshot(
        screenshot_file
    )

    print()

    print(
        f"Screenshot saved:\n{screenshot_file}"
    )

except Exception as e:

    print(
        f"Screenshot failed: {e}"
    )


# ============================================================
# FINISHED
# ============================================================

print()
print("=" * 80)
print("DEBUG COMPLETED")
print("=" * 80)

print()

print(
    f"Debug folder:\n{DEBUG_FOLDER}"
)

print()

print(
    "Please send me the output showing the Check Number element."
)

input(
    "\nPress ENTER to close Chrome..."
)


# ============================================================
# CLOSE CHROME
# ============================================================

driver.quit()
