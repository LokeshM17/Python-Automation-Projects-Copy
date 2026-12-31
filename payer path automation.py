# ===============================================================
# PAYER PATH ERA DOWNLOAD AUTOMATION BOT
# DIRECT ERA + 835 FALLBACK
# ===============================================================

import os
import time
import pandas as pd

from tkinter import Tk, messagebox
from tkinter.filedialog import askopenfilename

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service

from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from webdriver_manager.chrome import ChromeDriverManager


# ===============================================================
# URL
# ===============================================================

URL = "https://www.payerpath.com/UI/Account/Login/0"


# ===============================================================
# SELECT EXCEL
# ===============================================================

root = Tk()
root.withdraw()

excel_file = askopenfilename(
    title="Select Payment Excel",
    filetypes=[("Excel Files","*.xlsx *.xls")]
)

root.destroy()


if not excel_file:

    messagebox.showerror(
        "Error",
        "Excel not selected"
    )

    quit()



# ===============================================================
# PATH SETTINGS
# ===============================================================

main_folder = os.path.dirname(excel_file)


download_folder = os.path.join(
    main_folder,
    "ERA_Downloads"
)


os.makedirs(
    download_folder,
    exist_ok=True
)


output_file = os.path.join(
    main_folder,
    "ERA_Status_Updated.xlsx"
)



# ===============================================================
# READ EXCEL
# ===============================================================

df = pd.read_excel(
    excel_file,
    dtype=str
)



required_columns = [
    "Payment#",
    "Payment Date From",
    "Payment Date Through"
]


for col in required_columns:

    if col not in df.columns:

        messagebox.showerror(
            "Missing Column",
            col
        )

        quit()



if "Status" not in df.columns:

    df["Status"] = ""



df["Status"] = (
    df["Status"]
    .fillna("")
    .astype(object)
)



# ===============================================================
# CLEAN PAYMENT NUMBER
# ===============================================================

def clean_payment(value):

    value = str(value)


    if "E+" in value.upper():

        value = str(
            int(
                float(value)
            )
        )


    if value.endswith(".0"):

        value = value[:-2]


    return value.strip()



df["Payment#"] = df["Payment#"].apply(
    clean_payment
)



print(
    "Total Payments:",
    len(df)
)



# ===============================================================
# CHROME SETTINGS
# ===============================================================

options = webdriver.ChromeOptions()


profile = os.path.join(
    main_folder,
    "PayerPath_Profile"
)


options.add_argument(
    "--user-data-dir=" + profile
)



options.add_experimental_option(
    "prefs",
    {
        "download.default_directory":
            os.path.abspath(download_folder),

        "download.prompt_for_download":
            False,

        "download.directory_upgrade":
            True,

        "safebrowsing.enabled":
            True
    }
)



driver = webdriver.Chrome(
    service=Service(
        ChromeDriverManager().install()
    ),
    options=options
)


driver.maximize_window()



driver.execute_cdp_cmd(
    "Page.setDownloadBehavior",
    {
        "behavior":"allow",
        "downloadPath":
            os.path.abspath(download_folder)
    }
)



driver.get(URL)


wait = WebDriverWait(
    driver,
    60
)



# ===============================================================
# LOGIN POPUP
# ===============================================================

root = Tk()
root.withdraw()

root.attributes(
    "-topmost",
    True
)


messagebox.showinfo(
    "PayerPath Login",

    """
Login to PayerPath.

After login:

1. Open Remittance Report
2. Wait until filters are visible
3. Click OK

"""
)


root.destroy()



# ===============================================================
# WAIT REPORT PAGE
# ===============================================================

wait.until(
    EC.presence_of_element_located(
        (
            By.ID,
            "ReportDate_From"
        )
    )
)


print(
    "Report Ready"
)



# ===============================================================
# PAYMENT LOOP
# ===============================================================

for index,row in df.iterrows():

    payment = row["Payment#"]

    try:

        print(
            "Processing:",
            payment
        )


        date_from = pd.to_datetime(
            row["Payment Date From"]
        ).strftime(
            "%m/%d/%Y"
        )


        date_to = pd.to_datetime(
            row["Payment Date Through"]
        ).strftime(
            "%m/%d/%Y"
        )


        # DATE FROM

        field = driver.find_element(
            By.ID,
            "ReportDate_From"
        )

        field.clear()

        field.send_keys(
            date_from
        )


        # DATE THROUGH

        field = driver.find_element(
            By.ID,
            "ReportDate_Through"
        )

        field.clear()

        field.send_keys(
            date_to
        )


        # PAYMENT FROM

        field = driver.find_element(
            By.ID,
            "CheckNumber_From"
        )

        field.clear()

        field.send_keys(
            payment
        )


        # PAYMENT THROUGH

        field = driver.find_element(
            By.ID,
            "CheckNumber_Through"
        )

        field.clear()

        field.send_keys(
            payment
        )


        # APPLY FILTER

        driver.find_element(
            By.ID,
            "SubmitFilter"
        ).click()


        time.sleep(5)
