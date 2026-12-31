# ============================================================
# TMHP EV AUTOMATION BOT
# PART 1 - LOGIN + NAVIGATION
# ============================================================


import sys
import time
import tkinter as tk

from tkinter import (
    filedialog,
    messagebox
)


import pandas as pd


from selenium import webdriver

from selenium.webdriver.common.by import By

from selenium.webdriver.common.keys import Keys

from selenium.webdriver.support.ui import WebDriverWait

from selenium.webdriver.support import expected_conditions as EC


from selenium.webdriver.chrome.service import Service

from webdriver_manager.chrome import ChromeDriverManager



# ============================================================
# CONFIGURATION
# ============================================================


TMHP_URL = "https://www.tmhp.com/"

WAIT_TIME = 120



# ============================================================
# SELECT EXCEL FILE
# ============================================================


root = tk.Tk()

root.withdraw()


EXCEL_FILE = filedialog.askopenfilename(

    title="Select TMHP Eligibility Excel",

    filetypes=[
        (
            "Excel Files",
            "*.xlsx *.xls"
        )
    ]

)


root.destroy()



if not EXCEL_FILE:


    messagebox.showerror(

        "Excel Error",

        "Excel file not selected"

    )


    sys.exit()



print(
    "Selected Excel:",
    EXCEL_FILE
)



# ============================================================
# OPEN CHROME
# ============================================================


chrome_options = webdriver.ChromeOptions()


chrome_options.add_argument(
    "--start-maximized"
)


chrome_options.add_experimental_option(

    "excludeSwitches",

    [
        "enable-automation"
    ]

)



driver = webdriver.Chrome(

    service=Service(

        ChromeDriverManager().install()

    ),

    options=chrome_options

)



wait = WebDriverWait(

    driver,

    WAIT_TIME

)

search_wait = WebDriverWait(

    driver,

    10

)



# ============================================================
# OPEN TMHP
# ============================================================


driver.get(

    TMHP_URL

)



input(

    "\nLogin to TMHP Home page and press ENTER..."

)



print(

    "TMHP Login Completed"

)




# ============================================================
# OPEN TEXMEDCONNECT
# ============================================================


print(
    "Opening TexMedConnect..."
)



old_windows = driver.window_handles



texmed_link = wait.until(

    EC.element_to_be_clickable(

        (
            By.LINK_TEXT,

            "TexMedConnect"

        )

    )

)



driver.execute_script(

    "arguments[0].click();",

    texmed_link

)



print(
    "TexMedConnect clicked"
)



# ============================================================
# SWITCH TO TEXMEDCONNECT WINDOW
# ============================================================


time.sleep(5)



new_windows = driver.window_handles



print(
    "Windows:",
    len(new_windows)
)



for window in new_windows:


    if window not in old_windows:


        driver.switch_to.window(

            window

        )


        break



time.sleep(10)



print(
    "Current URL:",
    driver.current_url
)



print(
    "Title:",
    driver.title
)



# ============================================================
# CLICK ELIGIBILITY
# ============================================================


print(
    "Opening Eligibility..."
)



eligibility_link = wait.until(

    EC.element_to_be_clickable(

        (
            By.ID,

            "ctl00_treeViewn3"

        )

    )

)



driver.execute_script(

    "arguments[0].click();",

    eligibility_link

)



print(
    "Eligibility Clicked"
)



# ============================================================
# WAIT FOR ELIGIBILITY PAGE
# ============================================================


wait.until(

    EC.url_contains(

        "/EV/"

    )

)



time.sleep(5)



print(
    "Eligibility Page Loaded"
)



print(
    driver.current_url
)



# ============================================================
# DATE FIELD TEST
# ============================================================


date_fields = wait.until(

    EC.presence_of_all_elements_located(

        (

            By.XPATH,

            "//input[contains(@class,'igte_TMCEditInContainer')]"

        )

    )

)



print(

    "Date Fields Found:",

    len(date_fields)

)
# ============================================================
# PART 2 - EXCEL + DATE UPDATE + PATIENT SEARCH
# ============================================================


# ============================================================
# READ EXCEL
# ============================================================


print(
    "Reading Excel..."
)


df = pd.read_excel(

    EXCEL_FILE,

    dtype=str

).fillna("")



required_columns = [

    "Policy No",

    "DOB",

    "First Name",

    "Last Name",

    "SSN",

    "Eligibility From",

    "Eligibility Through"

]



for col in required_columns:


    if col not in df.columns:


        messagebox.showerror(

            "Missing Column",

            col

        )


        driver.quit()

        sys.exit()



# Add status column

if "Status" not in df.columns:

    df["Status"] = ""




# ============================================================
# UPDATE DATE FUNCTION
# ============================================================


def update_dates(

        eligibility_from,

        eligibility_through

):


    try:


        date_fields = wait.until(

            EC.presence_of_all_elements_located(

                (

                    By.XPATH,

                    "//input[contains(@class,'igte_TMCEditInContainer')]"

                )

            )

        )



        print(

            "Date Fields:",

            len(date_fields)

        )



        # -------------------------
        # FROM DATE
        # -------------------------


        from_date = date_fields[0]


        driver.execute_script(

            "arguments[0].click();",

            from_date

        )


        from_date.send_keys(

            Keys.CONTROL + "a"

        )


        from_date.send_keys(

            Keys.DELETE

        )


        from_date.send_keys(

            eligibility_from

        )


        from_date.send_keys(

            Keys.TAB

        )



        print(

            "From Date Updated:",

            eligibility_from

        )



        time.sleep(1)



        # -------------------------
        # THROUGH DATE
        # -------------------------


        through_date = date_fields[1]


        driver.execute_script(

            "arguments[0].click();",

            through_date

        )


        through_date.send_keys(

            Keys.CONTROL + "a"

        )


        through_date.send_keys(

            Keys.DELETE

        )


        through_date.send_keys(

            eligibility_through

        )


        through_date.send_keys(

            Keys.TAB

        )



        print(

            "Through Date Updated:",

            eligibility_through

        )



        return True



    except Exception as e:


        print(

            "Date Update Error:",

            e

        )


        return False
# ============================================================
# GET DOB FIELD
# ============================================================


def get_dob_field():


    try:


        date_fields = wait.until(

            EC.presence_of_all_elements_located(

                (

                    By.XPATH,

                    "//input[contains(@class,'igte_TMCEditInContainer')]"

                )

            )

        )


        print(

            "Date Fields Available:",

            len(date_fields)

        )


        # FIELD ORDER:
        # 0 = Eligibility From
        # 1 = Eligibility Through
        # 2 = DOB


        dob_box = date_fields[2]


        return dob_box



    except Exception as e:


        print(

            "DOB Field Error:",

            e

        )


        return None




# ============================================================
# UPDATE DOB
# ============================================================


def enter_dob(dob):


    dob_box = get_dob_field()



    if dob_box is None:


        return False



    try:


        driver.execute_script(

            "arguments[0].click();",

            dob_box

        )



        dob_box.send_keys(

            Keys.CONTROL+"a"

        )



        dob_box.send_keys(

            Keys.DELETE

        )



        dob_box.send_keys(

            dob

        )



        dob_box.send_keys(

            Keys.TAB

        )



        print(

            "DOB Updated:",

            dob

        )



        return True



    except Exception as e:


        print(

            "DOB Update Error:",

            e

        )


        return False






# ============================================================
# METHOD 1
# FIRST NAME + LAST NAME + DOB
# ============================================================


def search_method_1(

        firstname,

        lastname,

        dob

):


    try:


        print(

            "Trying Method 1"

        )



        first_box = search_wait.until(

            EC.element_to_be_clickable(

                (

                    By.ID,

                    "ctl00_MainBody_ctl00_firstTextBox"

                )

            )

        )



        last_box = driver.find_element(

            By.ID,

            "ctl00_MainBody_ctl00_lastTextBox"

        )



        # Clear First Name

        first_box.click()

        first_box.send_keys(

            Keys.CONTROL+"a"

        )

        first_box.send_keys(

            Keys.DELETE

        )



        # Clear Last Name

        last_box.click()

        last_box.send_keys(

            Keys.CONTROL+"a"

        )

        last_box.send_keys(

            Keys.DELETE

        )



        first_box.send_keys(

            firstname

        )


        last_box.send_keys(

            lastname

        )



        # DOB

        enter_dob(dob)



        driver.find_element(

            By.ID,

            "ctl00_MainBody_ctl00_LookupClaim"

        ).click()



        search_wait.until(

            EC.presence_of_element_located(

                (

                    By.ID,

                    "ctl00_MainBody_ctl00_InquiryPCN"

                )

            )

        )



        print(

            "Method 1 Success"

        )


        return True



    except Exception as e:


        print(

            "Method 1 Failed:",

            e

        )


        return False






# ============================================================
# METHOD 2
# POLICY + DOB
# ============================================================


def search_method_2(

        policy,

        dob

):


    try:


        print(

            "Trying Method 2"

        )



        policy_box = search_wait.until(

            EC.element_to_be_clickable(

                (

                    By.ID,

                    "ctl00_MainBody_ctl00_pcnTextBox"

                )

            )

        )



        policy_box.click()



        policy_box.send_keys(

            Keys.CONTROL+"a"

        )


        policy_box.send_keys(

            Keys.DELETE

        )



        policy_box.send_keys(

            policy

        )



        # DOB

        enter_dob(dob)



        driver.find_element(

            By.ID,

            "ctl00_MainBody_ctl00_LookupClaim"

        ).click()



        search_wait.until(

            EC.presence_of_element_located(

                (

                    By.ID,

                    "ctl00_MainBody_ctl00_InquiryPCN"

                )

            )

        )



        print(

            "Method 2 Success"

        )


        return True



    except Exception as e:


        print(

            "Method 2 Failed:",

            e

        )


        return False






# ============================================================
# METHOD 3
# SSN + LAST NAME
# ============================================================


def search_method_3(

        ssn,

        lastname

):


    try:


        print(

            "Trying Method 3"

        )



        ssn_box = search_wait.until(

            EC.element_to_be_clickable(

                (

                    By.ID,

                    "ctl00_MainBody_ctl00_ssnTextBox"

                )

            )

        )



        last_box = driver.find_element(

            By.ID,

            "ctl00_MainBody_ctl00_lastTextBox"

        )



        for box in [

            ssn_box,

            last_box

        ]:


            box.click()


            box.send_keys(

                Keys.CONTROL+"a"

            )


            box.send_keys(

                Keys.DELETE

            )



        ssn_box.send_keys(

            ssn

        )



        last_box.send_keys(

            lastname

        )



        driver.find_element(

            By.ID,

            "ctl00_MainBody_ctl00_LookupClaim"

        ).click()



        search_wait.until(

            EC.presence_of_element_located(

                (

                    By.ID,

                    "ctl00_MainBody_ctl00_InquiryPCN"

                )

            )

        )


        print(

            "Method 3 Success"

        )


        return True



    except Exception as e:


        print(

            "Method 3 Failed:",

            e

        )


        return False

# ============================================================
# PART 3 - PROCESS PATIENT + EXTRACTION + SAVE
# ============================================================


# ============================================================
# OUTPUT COLUMNS
# ============================================================


output_columns = [

    "Inquiry PCN",

    "Eligibility Result",

    "Medical Coverage",

    "Program",

    "Benefit Plan",

    "Medicare",

    "Hospice",

    "Managed Care"

]


for col in output_columns:


    if col not in df.columns:


        df[col] = ""
# ============================================================
# MAIN PATIENT PROCESS LOOP
# ============================================================


for index, row in df.iterrows():


    print("\n")
    print("="*60)

    print(
        "Processing Patient:",
        index + 1,
        "of",
        len(df)
    )

    print("="*60)



    try:


        policy = str(
            row["Policy No"]
        ).strip()


        dob = str(
            row["DOB"]
        ).strip()


        firstname = str(
            row["First Name"]
        ).strip().upper()


        lastname = str(
            row["Last Name"]
        ).strip().upper()


        ssn = str(
            row["SSN"]
        ).strip()


        eligibility_from = str(
            row["Eligibility From"]
        ).strip()


        eligibility_through = str(
            row["Eligibility Through"]
        ).strip()



        # Update Eligibility Dates

        update_dates(

            eligibility_from,

            eligibility_through

        )



        found = False



        # Method 1

        if search_method_1(

            firstname,

            lastname,

            dob

        ):

            found = True



        # Method 2

        elif search_method_2(

            policy,

            dob

        ):

            found = True



        # Method 3

        elif search_method_3(

            ssn,

            lastname

        ):

            found = True




        if found:


            print(
                "Patient Found"
            )


            extract_result(index)


            df.loc[index,"Status"] = "COMPLETED"



        else:


            print(
                "Patient Not Found"
            )


            df.loc[index,"Status"] = "NOT FOUND"



        # Save after every patient

        df.to_excel(

            EXCEL_FILE,

            index=False

        )


        print(
            "Excel Updated"
        )



    except Exception as e:


        print(

            "Patient Error:",

            e

        )


        df.loc[index,"Status"] = "ERROR"



        df.to_excel(

            EXCEL_FILE,

            index=False

        )



# ============================================================
# COMPLETED
# ============================================================


messagebox.showinfo(

    "TMHP EV",

    "Eligibility Verification Completed"

)


print(

    "TMHP EV BOT COMPLETED"

)



driver.quit()

# ============================================================
# CLICK NEW LOOKUP (FRAME HANDLING)
# ============================================================

def click_new_lookup():

    try:

        print("Returning to New Lookup...")


        # First check main page

        try:

            new_lookup = WebDriverWait(
                driver,
                20
            ).until(

                EC.element_to_be_clickable(

                    (
                        By.ID,
                        "ctl00_MainBody_ctl00_lnkNewLookup"
                    )

                )

            )


            print(
                "New Lookup Found Main Page"
            )


        except:


            print(
                "Checking Frames for New Lookup..."
            )


            frames = driver.find_elements(
                By.TAG_NAME,
                "iframe"
            )


            print(
                "Frames:",
                len(frames)
            )


            new_lookup = None


            for i, frame in enumerate(frames):


                try:

                    driver.switch_to.frame(frame)


                    print(
                        "Checking Frame:",
                        i
                    )


                    new_lookup = driver.find_element(

                        By.ID,

                        "ctl00_MainBody_ctl00_lnkNewLookup"

                    )


                    print(
                        "New Lookup Found Frame:",
                        i
                    )


                    break


                except:


                    driver.switch_to.default_content()


                    continue



            if new_lookup is None:


                print(
                    "New Lookup Not Found"
                )


                driver.switch_to.default_content()


                return False



        # Click New Lookup


        driver.execute_script(

            "arguments[0].click();",

            new_lookup

        )


        print(
            "New Lookup Clicked"
        )


        driver.switch_to.default_content()



        # Wait for search page again


        WebDriverWait(

            driver,

            30

        ).until(

            EC.presence_of_element_located(

                (

                    By.ID,

                    "ctl00_MainBody_ctl00_firstTextBox"

                )

            )

        )


        print(
            "Search Page Ready"
        )


        return True



    except Exception as e:


        print(
            "New Lookup Error:",
            e
        )


        driver.switch_to.default_content()


        return False
        print(
            "Patient Found"
        )


        # -----------------------------
        # EXTRACT RESULT
        # -----------------------------

        extract_result(index)


        df.loc[index,"Status"] = "COMPLETED"


        print(
            "Result Extracted"
        )


        # -----------------------------
        # SAVE AFTER EACH PATIENT
        # -----------------------------

        df.to_excel(

            EXCEL_FILE,

            index=False

        )


        print(
            "Excel Updated"
        )


        # -----------------------------
        # RETURN TO NEW LOOKUP
        # -----------------------------

        click_new_lookup()



    except Exception as e:


        print(

            "Patient Error:",

            e

        )


        df.loc[index,"Status"] = "ERROR"


        df.to_excel(

            EXCEL_FILE,

            index=False

        )



# ============================================================
# COMPLETED
# ============================================================


try:


    messagebox.showinfo(

        "TMHP EV",

        "Eligibility Verification Completed"

    )


except:


    pass



print(

    "TMHP EV BOT COMPLETED"

)



driver.quit()
