import os
import re
import shutil
import csv
import tkinter as tk
from tkinter import filedialog, messagebox
from datetime import datetime


# ============================================================
# CONFIGURATION
# ============================================================

EXCEL_FILE_NAME = "Facility_Status.xlsx"

PAYMENT_RECEIVED = "Payment Received"
NEED_TO_SEND_INVOICE = "Need to Send Invoice"

INVOICE_DETAILS_FILE = "Invoice_Details.txt"


# ============================================================
# NORMALIZE TEXT
# ============================================================

def normalize_text(value):

    if value is None:
        return ""

    value = str(value).strip()

    value = re.sub(
        r"\s+",
        " ",
        value
    )

    return value


# ============================================================
# NORMALIZE FACILITY NAME
# ============================================================

def normalize_name(value):

    if value is None:
        return ""

    value = str(value).strip()

    # Convert & and AND to the same format
    value = re.sub(
        r"\s*&\s*",
        " and ",
        value,
        flags=re.IGNORECASE
    )

    # Remove punctuation
    value = re.sub(
        r"[^A-Za-z0-9]+",
        " ",
        value
    )

    # Lowercase
    value = value.lower()

    # Remove extra spaces
    value = re.sub(
        r"\s+",
        " ",
        value
    ).strip()

    return value


# ============================================================
# NORMALIZE INVOICE NUMBER
# ============================================================

def normalize_invoice_number(value):

    if value is None:
        return ""

    value = str(value).strip()

    # Remove spaces
    value = re.sub(
        r"\s+",
        "",
        value
    )

    # Convert underscore to hyphen
    value = value.replace(
        "_",
        "-"
    )

    # Uppercase
    value = value.upper()

    return value


# ============================================================
# CLEAN WINDOWS FOLDER NAME
# ============================================================

def clean_folder_name(name):

    if not name:
        return ""

    name = str(name).strip()

    # Remove invalid Windows characters
    name = re.sub(
        r'[<>:"/\\|?*]',
        "",
        name
    )

    # Remove extra spaces
    name = re.sub(
        r"\s+",
        " ",
        name
    ).strip()

    # Windows does not allow trailing dot/space
    name = name.rstrip(" .")

    # Avoid Windows reserved names
    reserved_names = {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        "COM1",
        "COM2",
        "COM3",
        "COM4",
        "COM5",
        "COM6",
        "COM7",
        "COM8",
        "COM9",
        "LPT1",
        "LPT2",
        "LPT3",
        "LPT4",
        "LPT5",
        "LPT6",
        "LPT7",
        "LPT8",
        "LPT9"
    }

    if name.upper() in reserved_names:
        name = f"_{name}"

    return name


# ============================================================
# EXTRACT INVOICE NUMBER FROM PDF FILE NAME
# ============================================================

def extract_invoice_number(filename):

    name = os.path.splitext(
        os.path.basename(filename)
    )[0]

    # Remove duplicate suffix
    name = re.sub(
        r"\s*\(\d+\)\s*$",
        "",
        name
    )

    # --------------------------------------------------------
    # Common invoice number pattern
    #
    # Examples:
    #
    # D26-02-1248
    # D26_02_1248
    # D26-02-1248A
    # D26-2-1248
    # --------------------------------------------------------

    patterns = [

        r"\b[A-Z]\d{2}[-_]\d{1,3}[-_]\d+[A-Z0-9]*\b",

        r"\b[A-Z]{1,5}\d{2,}[-_]\d{2,}[-_]\d+[A-Z0-9]*\b",

        r"\b(?:INV|INVOICE)[-_ ]?[A-Z0-9]+[-_][A-Z0-9-]+\b"

    ]

    for pattern in patterns:

        match = re.search(
            pattern,
            name,
            flags=re.IGNORECASE
        )

        if match:

            return normalize_invoice_number(
                match.group(0)
            )

    return ""


# ============================================================
# EXTRACT FACILITY NAME FROM PDF
# ============================================================

def extract_facility_name(filename):

    name = os.path.splitext(
        os.path.basename(filename)
    )[0]

    name = re.sub(
        r"\s*\(\d+\)\s*$",
        "",
        name
    )

    name = name.replace(
        "_",
        " "
    )

    month_pattern = (
        r"(?:"
        r"January|February|March|April|May|June|July|August|"
        r"September|October|November|December|"
        r"Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec"
        r")"
    )

    match = re.search(
        month_pattern + r"\s+\d{4}",
        name,
        flags=re.IGNORECASE
    )

    if match:

        return clean_folder_name(
            name[:match.start()]
        )

    match = re.search(
        r"\b20\d{2}\b",
        name
    )

    if match:

        return clean_folder_name(
            name[:match.start()]
        )

    service_pattern = (
        r"\b(?:"
        r"PSYCHOLOGY|"
        r"PSYCHIATRY|"
        r"PSYCHIATRIC|"
        r"INVOICE"
        r")\b"
    )

    match = re.search(
        service_pattern,
        name,
        flags=re.IGNORECASE
    )

    if match:

        return clean_folder_name(
            name[:match.start()]
        )

    invoice_number = extract_invoice_number(
        filename
    )

    if invoice_number:

        position = name.upper().find(
            invoice_number
        )

        if position > 0:

            return clean_folder_name(
                name[:position]
            )

    return clean_folder_name(name)


# ============================================================
# READ EXCEL
# ============================================================

def read_excel_status(excel_path):

    try:

        from openpyxl import load_workbook

    except ImportError:

        raise RuntimeError(
            "openpyxl is not installed.\n\n"
            "Please run:\n\n"
            "pip install openpyxl"
        )

    workbook = load_workbook(
        excel_path,
        data_only=True
    )

    sheet = workbook.active

    rows = list(
        sheet.iter_rows(
            values_only=True
        )
    )

    if not rows:

        raise RuntimeError(
            "The Excel file is empty."
        )

    # --------------------------------------------------------
    # Read headers
    # --------------------------------------------------------

    headers = []

    for header in rows[0]:

        if header is None:

            headers.append("")

        else:

            headers.append(
                str(header).strip()
            )

    header_map = {
        header.lower(): index
        for index, header in enumerate(headers)
        if header
    }

    # --------------------------------------------------------
    # Required columns
    # --------------------------------------------------------

    required_columns = [
        "facility name",
        "invoice number",
        "payment status"
    ]

    missing_columns = []

    for column in required_columns:

        if column not in header_map:

            missing_columns.append(
                column
            )

    if missing_columns:

        raise RuntimeError(
            "The Excel file is missing required columns:\n\n"
            +
            "\n".join(
                f"- {column.title()}"
                for column in missing_columns
            )
            +
            "\n\nRequired columns are:\n"
            "Facility Name\n"
            "Invoice Number\n"
            "Payment Status"
        )

    facility_column = header_map[
        "facility name"
    ]

    invoice_column = header_map[
        "invoice number"
    ]

    status_column = header_map[
        "payment status"
    ]

    # Optional columns

    invoice_date_column = header_map.get(
        "invoice date"
    )

    service_type_column = header_map.get(
        "service type"
    )

    billed_amount_column = header_map.get(
        "billed amount"
    )

    moa_column = header_map.get(
        "moa details"
    )

    invoices = {}

    duplicate_invoices = []

    # --------------------------------------------------------
    # Read Excel rows
    # --------------------------------------------------------

    for excel_row, row in enumerate(
        rows[1:],
        start=2
    ):

        if not row:
            continue

        # ----------------------------------------------------
        # Facility
        # ----------------------------------------------------

        facility_value = (
            row[facility_column]
            if facility_column < len(row)
            else None
        )

        if facility_value is None:
            continue

        facility_name = normalize_text(
            facility_value
        )

        if not facility_name:
            continue

        # ----------------------------------------------------
        # Invoice Number
        # ----------------------------------------------------

        invoice_value = (
            row[invoice_column]
            if invoice_column < len(row)
            else None
        )

        invoice_number = normalize_invoice_number(
            invoice_value
        )

        if not invoice_number:

            raise RuntimeError(
                f"Missing Invoice Number in Excel row "
                f"{excel_row}.\n\n"
                "Every invoice row must have a unique "
                "Invoice Number."
            )

        # ----------------------------------------------------
        # Payment Status
        # ----------------------------------------------------

        status_value = (
            row[status_column]
            if status_column < len(row)
            else None
        )

        status = normalize_text(
            status_value
        )

        if status.lower() == PAYMENT_RECEIVED.lower():

            status = PAYMENT_RECEIVED

        elif status.lower() == NEED_TO_SEND_INVOICE.lower():

            status = NEED_TO_SEND_INVOICE

        else:

            raise RuntimeError(
                f"Invalid Payment Status in Excel row "
                f"{excel_row}.\n\n"
                f'Value found: "{status}"\n\n'
                f"Use exactly one of:\n"
                f"- {PAYMENT_RECEIVED}\n"
                f"- {NEED_TO_SEND_INVOICE}"
            )

        # ----------------------------------------------------
        # Optional details
        # ----------------------------------------------------

        invoice_date = ""

        if (
            invoice_date_column is not None
            and
            invoice_date_column < len(row)
        ):

            value = row[
                invoice_date_column
            ]

            if value is not None:

                if hasattr(value, "strftime"):

                    invoice_date = value.strftime(
                        "%m/%d/%Y"
                    )

                else:

                    invoice_date = str(
                        value
                    ).strip()

        service_type = ""

        if (
            service_type_column is not None
            and
            service_type_column < len(row)
        ):

            value = row[
                service_type_column
            ]

            if value is not None:

                service_type = str(
                    value
                ).strip()

        billed_amount = ""

        if (
            billed_amount_column is not None
            and
            billed_amount_column < len(row)
        ):

            value = row[
                billed_amount_column
            ]

            if value is not None:

                billed_amount = str(
                    value
                ).strip()

        moa_details = ""

        if (
            moa_column is not None
            and
            moa_column < len(row)
        ):

            value = row[
                moa_column
            ]

            if value is not None:

                moa_details = str(
                    value
                ).strip()

        # ----------------------------------------------------
        # Check duplicate Invoice Number
        # ----------------------------------------------------

        if invoice_number in invoices:

            duplicate_invoices.append(
                (
                    invoice_number,
                    invoices[
                        invoice_number
                    ]["excel_row"],
                    excel_row
                )
            )

            continue

        # ----------------------------------------------------
        # Save invoice data
        # ----------------------------------------------------

        invoices[invoice_number] = {

            "facility_name":
                facility_name,

            "invoice_number":
                invoice_number,

            "payment_status":
                status,

            "invoice_date":
                invoice_date,

            "service_type":
                service_type,

            "billed_amount":
                billed_amount,

            "moa_details":
                moa_details,

            "excel_row":
                excel_row
        }

    # --------------------------------------------------------
    # Duplicate invoice validation
    # --------------------------------------------------------

    if duplicate_invoices:

        duplicate_text = []

        for invoice_number, row1, row2 in duplicate_invoices:

            duplicate_text.append(
                f"{invoice_number} "
                f"(Excel rows {row1} and {row2})"
            )

        raise RuntimeError(
            "Duplicate Invoice Number(s) found in Excel.\n\n"
            +
            "\n".join(
                duplicate_text
            )
            +
            "\n\nInvoice Number must be unique."
        )

    return invoices


# ============================================================
# FIND EXISTING FACILITY FOLDER
# ============================================================

def find_existing_folder(
    parent_folder,
    facility_name
):

    target = normalize_name(
        facility_name
    )

    if not os.path.exists(
        parent_folder
    ):

        return None

    for item in os.listdir(
        parent_folder
    ):

        full_path = os.path.join(
            parent_folder,
            item
        )

        if not os.path.isdir(
            full_path
        ):

            continue

        if normalize_name(
            item
        ) == target:

            return full_path

    return None


# ============================================================
# CREATE FACILITY FOLDER
# ============================================================

def get_facility_folder(
    parent_folder,
    facility_name
):

    existing_folder = find_existing_folder(
        parent_folder,
        facility_name
    )

    if existing_folder:

        return existing_folder, "Existing"

    clean_name = clean_folder_name(
        facility_name
    )

    if not clean_name:

        raise RuntimeError(
            "Facility Name is empty."
        )

    facility_folder = os.path.join(
        parent_folder,
        clean_name
    )

    os.makedirs(
        facility_folder,
        exist_ok=True
    )

    return facility_folder, "Created"


# ============================================================
# GET UNIQUE FILE NAME
# ============================================================

def get_unique_destination(
    folder,
    filename
):

    original_path = os.path.join(
        folder,
        filename
    )

    if not os.path.exists(
        original_path
    ):

        return original_path

    base, extension = os.path.splitext(
        filename
    )

    counter = 1

    while True:

        new_filename = (
            f"{base}_Duplicate_{counter}"
            f"{extension}"
        )

        new_path = os.path.join(
            folder,
            new_filename
        )

        if not os.path.exists(
            new_path
        ):

            return new_path

        counter += 1


# ============================================================
# CREATE / UPDATE INVOICE DETAILS FILE
# ============================================================

def update_invoice_details_file(
    facility_folder,
    invoice_data
):

    details_file = os.path.join(
        facility_folder,
        INVOICE_DETAILS_FILE
    )

    invoice_number = invoice_data[
        "invoice_number"
    ]

    facility_name = invoice_data[
        "facility_name"
    ]

    payment_status = invoice_data[
        "payment_status"
    ]

    invoice_date = invoice_data[
        "invoice_date"
    ]

    service_type = invoice_data[
        "service_type"
    ]

    billed_amount = invoice_data[
        "billed_amount"
    ]

    moa_details = invoice_data[
        "moa_details"
    ]

    # --------------------------------------------------------
    # Read existing details
    # --------------------------------------------------------

    existing_content = ""

    if os.path.isfile(
        details_file
    ):

        try:

            with open(
                details_file,
                "r",
                encoding="utf-8"
            ) as file:

                existing_content = file.read()

        except Exception:

            existing_content = ""

    # --------------------------------------------------------
    # Prevent duplicate invoice details
    # --------------------------------------------------------

    invoice_marker = (
        f"Invoice Number: {invoice_number}"
    )

    if invoice_marker in existing_content:

        return details_file, "Already Updated"

    # --------------------------------------------------------
    # Create header if file is new
    # --------------------------------------------------------

    if not existing_content.strip():

        existing_content = (
            "FACILITY INVOICE DETAILS\n"
            "==================================================\n\n"
            f"Facility Name: {facility_name}\n\n"
        )

    else:

        if (
            f"Facility Name: {facility_name}"
            not in existing_content
        ):

            existing_content = (
                f"Facility Name: {facility_name}\n\n"
                +
                existing_content
            )

    # --------------------------------------------------------
    # Format new invoice details
    # --------------------------------------------------------

    new_details = []

    new_details.append(
        "--------------------------------------------------"
    )

    new_details.append(
        f"Invoice Number: {invoice_number}"
    )

    new_details.append(
        f"Payment Status: {payment_status}"
    )

    if invoice_date:

        new_details.append(
            f"Invoice Date: {invoice_date}"
        )

    if service_type:

        new_details.append(
            f"Service Type: {service_type}"
        )

    if billed_amount:

        new_details.append(
            f"Billed Amount: {billed_amount}"
        )

    if moa_details:

        new_details.append(
            f"MOA Details: {moa_details}"
        )

    new_details.append(
        f"Processed Date: "
        f"{datetime.now().strftime('%m/%d/%Y %H:%M:%S')}"
    )

    new_details.append(
        "--------------------------------------------------"
    )

    new_details_text = (
        "\n".join(
            new_details
        )
        +
        "\n\n"
    )

    # --------------------------------------------------------
    # Append
    # --------------------------------------------------------

    with open(
        details_file,
        "a",
        encoding="utf-8"
    ) as file:

        file.write(
            new_details_text
        )

    return details_file, "Updated"


# ============================================================
# COPY MOA FILE
# ============================================================

def copy_moa_file(
    moa_value,
    facility_folder,
    root_folder
):

    if not moa_value:

        return "", "No MOA file specified"

    possible_paths = [

        moa_value,

        os.path.join(
            root_folder,
            moa_value
        )
    ]

    source = None

    for path in possible_paths:

        try:

            path = os.path.abspath(
                path
            )

        except Exception:

            continue

        if os.path.isfile(
            path
        ):

            source = path

            break

    if source is None:

        return (
            "",
            f"MOA file not found: {moa_value}"
        )

    destination = get_unique_destination(
        facility_folder,
        os.path.basename(source)
    )

    shutil.copy2(
        source,
        destination
    )

    return (
        destination,
        "MOA file copied"
    )


# ============================================================
# CREATE MAIN FOLDERS
# ============================================================

def create_main_folders(
    root_folder
):

    payment_folder = os.path.join(
        root_folder,
        PAYMENT_RECEIVED
    )

    invoice_folder = os.path.join(
        root_folder,
        NEED_TO_SEND_INVOICE
    )

    status_folder = os.path.join(
        root_folder,
        "Status"
    )

    os.makedirs(
        payment_folder,
        exist_ok=True
    )

    os.makedirs(
        invoice_folder,
        exist_ok=True
    )

    os.makedirs(
        status_folder,
        exist_ok=True
    )

    return (
        payment_folder,
        invoice_folder,
        status_folder
    )


# ============================================================
# FIND PDF FILES
# ============================================================

def find_pdf_files(
    root_folder
):

    pdf_files = []

    for item in os.listdir(
        root_folder
    ):

        full_path = os.path.join(
            root_folder,
            item
        )

        if not os.path.isfile(
            full_path
        ):

            continue

        if not item.lower().endswith(
            ".pdf"
        ):

            continue

        pdf_files.append(
            full_path
        )

    return sorted(
        pdf_files
    )


# ============================================================
# PROCESS ALL INVOICES
# ============================================================

def organize_invoices(
    root_folder,
    excel_path
):

    # --------------------------------------------------------
    # Create main folders
    # --------------------------------------------------------

    (
        payment_folder,
        invoice_folder,
        status_folder
    ) = create_main_folders(
        root_folder
    )

    # --------------------------------------------------------
    # Read Excel
    # --------------------------------------------------------

    invoice_map = read_excel_status(
        excel_path
    )

    # --------------------------------------------------------
    # Find PDFs
    # --------------------------------------------------------

    pdf_files = find_pdf_files(
        root_folder
    )

    total = len(
        pdf_files
    )

    moved = 0

    unmatched = 0

    failed = 0

    invoice_details_updated = 0

    moa_copied = 0

    report_rows = []

    print()
    print("=" * 90)
    print("FACILITY INVOICE ORGANIZER")
    print("=" * 90)
    print()

    print(
        f"PDFs found              : {total}"
    )

    print(
        f"Invoices in Excel       : "
        f"{len(invoice_map)}"
    )

    print()

    # ========================================================
    # PROCESS EACH PDF
    # ========================================================

    for number, pdf_path in enumerate(
        pdf_files,
        start=1
    ):

        filename = os.path.basename(
            pdf_path
        )

        print(
            f"[{number}/{total}] {filename}"
        )

        invoice_number = ""

        try:

            # ------------------------------------------------
            # Extract Invoice Number
            # ------------------------------------------------

            invoice_number = extract_invoice_number(
                filename
            )

            if not invoice_number:

                unmatched += 1

                report_rows.append([

                    filename,

                    "",

                    "",

                    "",

                    "",

                    "INVOICE NUMBER NOT FOUND",

                    "",

                    ""

                ])

                print(
                    "    Invoice Number : NOT FOUND"
                )

                print()

                continue

            print(
                f"    Invoice Number : "
                f"{invoice_number}"
            )

            # ------------------------------------------------
            # Find Invoice in Excel
            # ------------------------------------------------

            invoice_data = invoice_map.get(
                invoice_number
            )

            if invoice_data is None:

                unmatched += 1

                filename_facility = (
                    extract_facility_name(
                        filename
                    )
                )

                report_rows.append([

                    filename,

                    invoice_number,

                    filename_facility,

                    "",

                    "",

                    "INVOICE NUMBER NOT FOUND IN EXCEL",

                    "",

                    ""

                ])

                print(
                    "    NOT FOUND IN EXCEL"
                )

                print()

                continue

            # ------------------------------------------------
            # Get Excel details
            # ------------------------------------------------

            facility_name = invoice_data[
                "facility_name"
            ]

            payment_status = invoice_data[
                "payment_status"
            ]

            # ------------------------------------------------
            # Select main folder
            # ------------------------------------------------

            if (
                payment_status
                == PAYMENT_RECEIVED
            ):

                parent_folder = (
                    payment_folder
                )

            else:

                parent_folder = (
                    invoice_folder
                )

            # ------------------------------------------------
            # Create / find facility folder
            # ------------------------------------------------

            (
                facility_folder,
                folder_status
            ) = get_facility_folder(
                parent_folder,
                facility_name
            )

            # ------------------------------------------------
            # Destination PDF
            # ------------------------------------------------

            destination = get_unique_destination(
                facility_folder,
                filename
            )

            # ------------------------------------------------
            # Move PDF
            # ------------------------------------------------

            shutil.move(
                pdf_path,
                destination
            )

            moved += 1

            # ------------------------------------------------
            # Update Invoice Details
            # ------------------------------------------------

            (
                details_file,
                details_status
            ) = update_invoice_details_file(
                facility_folder,
                invoice_data
            )

            if details_status == "Updated":

                invoice_details_updated += 1

            # ------------------------------------------------
            # MOA file
            # ------------------------------------------------

            moa_file_destination = ""

            moa_file_status = (
                "No MOA file specified"
            )

            moa_details = invoice_data[
                "moa_details"
            ]

            if moa_details:

                possible_moa_paths = [

                    moa_details,

                    os.path.join(
                        root_folder,
                        moa_details
                    )
                ]

                moa_exists = False

                for path in possible_moa_paths:

                    if os.path.isfile(
                        os.path.abspath(path)
                    ):

                        moa_exists = True

                        break

                if moa_exists:

                    (
                        moa_file_destination,
                        moa_file_status
                    ) = copy_moa_file(
                        moa_details,
                        facility_folder,
                        root_folder
                    )

                    if moa_file_destination:

                        moa_copied += 1

                else:

                    moa_file_status = (
                        "MOA details entered - "
                        "no file path found"
                    )

            # ------------------------------------------------
            # Report
            # ------------------------------------------------

            report_rows.append([

                filename,

                invoice_number,

                facility_name,

                payment_status,

                facility_folder,

                "MOVED",

                moa_file_status,

                destination

            ])

            # ------------------------------------------------
            # Console output
            # ------------------------------------------------

            print(
                f"    Facility        : "
                f"{facility_name}"
            )

            print(
                f"    Payment Status  : "
                f"{payment_status}"
            )

            print(
                f"    Folder          : "
                f"{folder_status}"
            )

            print(
                "    PDF             : MOVED"
            )

            print(
                f"    Invoice Details: "
                f"{details_status}"
            )

            print()

        except Exception as error:

            failed += 1

            report_rows.append([

                filename,

                invoice_number,

                "",

                "",

                "",

                "FAILED",

                str(error),

                ""

            ])

            print(
                f"    FAILED: {error}"
            )

            print()

    # ========================================================
    # CREATE CSV REPORT
    # ========================================================

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    report_path = os.path.join(
        status_folder,
        f"Invoice_Processing_Report_"
        f"{timestamp}.csv"
    )

    with open(
        report_path,
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as csv_file:

        writer = csv.writer(
            csv_file
        )

        writer.writerow([

            "PDF Name",

            "Invoice Number",

            "Facility Name",

            "Payment Status",

            "Facility Folder",

            "PDF Status",

            "MOA Status",

            "PDF Destination"

        ])

        writer.writerows(
            report_rows
        )

    # ========================================================
    # SUMMARY
    # ========================================================

    print()
    print("=" * 90)
    print("PROCESS COMPLETED")
    print("=" * 90)
    print()

    print(
        f"Total PDFs              : {total}"
    )

    print(
        f"Moved                   : {moved}"
    )

    print(
        f"Not matched             : {unmatched}"
    )

    print(
        f"Failed                  : {failed}"
    )

    print(
        f"Invoice details updated : "
        f"{invoice_details_updated}"
    )

    print(
        f"MOA files copied        : "
        f"{moa_copied}"
    )

    print()

    print(
        "Report:"
    )

    print(
        report_path
    )

    print()

    return {

        "total":
            total,

        "moved":
            moved,

        "unmatched":
            unmatched,

        "failed":
            failed,

        "invoice_details_updated":
            invoice_details_updated,

        "moa_copied":
            moa_copied,

        "report":
            report_path
    }


# ============================================================
# SELECT MAIN FOLDER
# ============================================================

def select_folder():

    root = tk.Tk()

    root.withdraw()

    root.attributes(
        "-topmost",
        True
    )

    folder = filedialog.askdirectory(

        title=(
            "Select the MAIN folder "
            "containing your invoice PDFs"
        )
    )

    root.destroy()

    return folder


# ============================================================
# SELECT EXCEL
# ============================================================

def select_excel():

    root = tk.Tk()

    root.withdraw()

    root.attributes(
        "-topmost",
        True
    )

    file_path = filedialog.askopenfilename(

        title=(
            "Select Facility_Status.xlsx"
        ),

        filetypes=[

            (
                "Excel files",
                "*.xlsx"
            ),

            (
                "Excel Macro files",
                "*.xlsm"
            ),

            (
                "All files",
                "*.*"
            )

        ]
    )

    root.destroy()

    return file_path


# ============================================================
# SHOW ERROR
# ============================================================

def show_error(
    title,
    message
):

    root = tk.Tk()

    root.withdraw()

    root.attributes(
        "-topmost",
        True
    )

    messagebox.showerror(
        title,
        message
    )

    root.destroy()


# ============================================================
# SHOW COMPLETION
# ============================================================

def show_completion(
    result
):

    root = tk.Tk()

    root.withdraw()

    root.attributes(
        "-topmost",
        True
    )

    messagebox.showinfo(

        "Invoice Organizer Completed",

        "Processing completed!\n\n"

        f"Total PDFs: "
        f"{result['total']}\n"

        f"Moved: "
        f"{result['moved']}\n"

        f"Not matched: "
        f"{result['unmatched']}\n"

        f"Failed: "
        f"{result['failed']}\n"

        f"Invoice details updated: "
        f"{result['invoice_details_updated']}\n"

        f"MOA files copied: "
        f"{result['moa_copied']}\n\n"

        "The processing report is available "
        "inside the Status folder."
    )

    root.destroy()


# ============================================================
# MAIN
# ============================================================

def main():

    print()
    print("=" * 90)
    print("FACILITY INVOICE ORGANIZER")
    print("=" * 90)
    print()

    # --------------------------------------------------------
    # Select main folder
    # --------------------------------------------------------

    root_folder = select_folder()

    if not root_folder:

        print(
            "No folder selected."
        )

        return

    print(
        f"Selected folder:\n{root_folder}"
    )

    print()

    # --------------------------------------------------------
    # Automatically find Excel
    # --------------------------------------------------------

    automatic_excel = os.path.join(
        root_folder,
        EXCEL_FILE_NAME
    )

    if os.path.isfile(
        automatic_excel
    ):

        excel_path = automatic_excel

        print(
            "Facility_Status.xlsx "
            "found automatically."
        )

    else:

        print(
            "Facility_Status.xlsx "
            "was not found in the main folder."
        )

        print(
            "Please select the Excel file."
        )

        print()

        excel_path = select_excel()

    if not excel_path:

        print(
            "No Excel file selected."
        )

        return

    print()

    print(
        f"Excel:\n{excel_path}"
    )

    print()

    # --------------------------------------------------------
    # Process
    # --------------------------------------------------------

    try:

        result = organize_invoices(
            root_folder,
            excel_path
        )

    except Exception as error:

        print()
        print("=" * 90)
        print("ERROR")
        print("=" * 90)
        print()

        print(
            str(error)
        )

        print()

        show_error(
            "Invoice Organizer Error",
            str(error)
        )

        return

    # --------------------------------------------------------
    # Completion
    # --------------------------------------------------------

    show_completion(
        result
    )

    print(
        "Processing completed."
    )

    print(
        f"Report: {result['report']}"
    )


# ============================================================
# START PROGRAM
# ============================================================

if __name__ == "__main__":

    main()
