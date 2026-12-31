"""
extract_admission_fields.py

Extracts specific fields from "CareOne" style Admission Record PDFs
(or similar SNF admission forms that use the same grid layout) into a CSV.

HOW IT WORKS
------------
Page 1 of this form is a bordered grid table. pdfplumber can pull that
grid out as rows/columns. Two patterns show up in the grid:

1. "Stacked" fields  -> a row of labels, immediately followed by a row
   of values in the same columns.
   e.g. row: "Resident Name | Preferred Name | Unit | ..."
        row: "Martin, Valerie |  | Unit 2 | ..."

2. "Inline" fields (Payer Information section) -> label and value sit
   in the SAME row, alternating.
   e.g. row: "Primary Payer | Medicare A | Medicare # | 4TJ2FQ0KQ90 | Group # | | Ins. Company | Medicare Novitas"

The script finds each label by exact text, then reads its value using
whichever rule applies to that label.

USAGE
-----
    pip install pdfplumber --break-system-packages

    python extract_admission_fields.py /path/to/one.pdf
    python extract_admission_fields.py /path/to/folder_of_pdfs/ -o output.csv
"""

import sys
import csv
import argparse
from pathlib import Path

import pdfplumber


# Labels that follow the "stacked" pattern: value is directly below the
# label, in the same column, on the next row of the table.
STACKED_LABELS = {
    "Resident Name",
    "Previous address",
    "Sex",
    "Birthdate",
    "Age",
    "Medicare (HIC) #",
    "Medicare Beneficiary ID",
    "Medicaid #",
    "Insurance Name:",
    "Insurance Policy #:",
    "Managed Medicaid Plan Name",
    "Managed Medicaid Policy #",
    "Secondary Insurance Plan Name",
    "Secondary Insurance Policy #",
}

# The output field name -> source label (for the stacked section)
STACKED_FIELD_MAP = {
    "Resident Name": "Resident Name",
    "Previous Address": "Previous address",
    "Sex": "Sex",
    "Birthdate": "Birthdate",
    "Age": "Age",
    "Medicare HIC#": "Medicare (HIC) #",
    "Medicare Benf ID": "Medicare Beneficiary ID",
    "Medicaid #": "Medicaid #",
    "Insurance Name": "Insurance Name:",
    "Insurance Policy#": "Insurance Policy #:",
    "Managed Medicaid": "Managed Medicaid Plan Name",
    "Managed Medicaid Policy#": "Managed Medicaid Policy #",
    "Sec Ins Plan Name": "Secondary Insurance Plan Name",
    "Sec Ins Policy#": "Secondary Insurance Policy #",
}

# Output fields that come from the "inline" Payer Information rows.
# Each is (row_label, which_occurrence_of_that_sub_label_in_the_row)
# Primary Payer row: Primary Payer | <val> | Medicare # | <val> | Group # | <val> | Ins. Company | <val>
# Second Payer row : Second Payer  | <val> | Policy #   | <val> | Group # | <val> | Ins. Company | <val>


def _clean_row(row):
    """Drop merged-cell Nones, strip whitespace, keep '' for blank cells."""
    return [c.strip() if isinstance(c, str) else c for c in row if c is not None]


def _extract_page1_table(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        tables = page.extract_tables()
    if not tables:
        raise ValueError(f"No table found on page 1 of {pdf_path}")
    return [_clean_row(r) for r in tables[0]]


def _find_stacked_value(rows, label):
    """Find `label` in some row, return the value in the same column
    position of the NEXT row (the classic label-row/value-row pattern)."""
    for i, row in enumerate(rows[:-1]):
        if label in row:
            col = row.index(label)
            nxt = rows[i + 1]
            return nxt[col] if col < len(nxt) else ""
    return ""


def _find_inline_row(rows, first_label):
    """Find the row that STARTS with first_label (Primary Payer / Second
    Payer) and return it as a flat, cleaned list of cells."""
    for row in rows:
        if row and row[0] == first_label:
            return row
    return []


def _value_after(row, label, occurrence=1):
    """Within a single flat row, return the cell right after the Nth
    occurrence of `label`."""
    seen = 0
    for i, cell in enumerate(row):
        if cell == label:
            seen += 1
            if seen == occurrence:
                return row[i + 1] if i + 1 < len(row) else ""
    return ""


def extract_fields(pdf_path):
    rows = _extract_page1_table(pdf_path)
    result = {}

    # --- Stacked (label-row / value-row) fields ---
    for out_field, label in STACKED_FIELD_MAP.items():
        result[out_field] = _find_stacked_value(rows, label)

    # --- Payer Information (inline) fields ---
    primary_row = _find_inline_row(rows, "Primary Payer")
    second_row = _find_inline_row(rows, "Second Payer")

    result["Primary Payer"] = _value_after(primary_row, "Primary Payer")
    result["Medicare #"] = _value_after(primary_row, "Medicare #")
    result["Group # (Primary)"] = _value_after(primary_row, "Group #")
    result["Ins Company (Primary)"] = _value_after(primary_row, "Ins. Company")

    result["Sec Payer"] = _value_after(second_row, "Second Payer")
    result["Policy#"] = _value_after(second_row, "Policy #")
    result["Group # (Sec)"] = _value_after(second_row, "Group #")
    result["Ins Company (Sec)"] = _value_after(second_row, "Ins. Company")

    return result


# Order requested by the user, mapped to the keys produced above
OUTPUT_COLUMNS = [
    ("Resident Name", "Resident Name"),
    ("Previous Address", "Previous Address"),
    ("Sex", "Sex"),
    ("Birthdate", "Birthdate"),
    ("Age", "Age"),
    ("Medicare HIC#", "Medicare HIC#"),
    ("Medicare Benf ID", "Medicare Benf ID"),
    ("Medicaid #", "Medicaid #"),
    ("Insurance Name", "Insurance Name"),
    ("Insurance Policy#", "Insurance Policy#"),
    ("Managed Medicaid", "Managed Medicaid"),
    ("Managed Medicaid Policy#", "Managed Medicaid Policy#"),
    ("Sec Ins Plan Name", "Sec Ins Plan Name"),
    ("Sec Ins Policy#", "Sec Ins Policy#"),
    ("Primary Payer", "Primary Payer"),
    ("Medicare #", "Medicare #"),
    ("Group #", "Group # (Primary)"),
    ("Ins company", "Ins Company (Primary)"),
    ("Sec Payer", "Sec Payer"),
    ("Policy#", "Policy#"),
    ("Group #", "Group # (Sec)"),
    ("Ins company", "Ins Company (Sec)"),
]


def process_path(input_path, output_csv):
    input_path = Path(input_path)
    pdf_files = [input_path] if input_path.is_file() else sorted(input_path.glob("*.pdf"))

    if not pdf_files:
        print(f"No PDFs found at {input_path}")
        return

    # OUTPUT_COLUMNS legitimately repeats "Group #" / "Ins company" (once for
    # the primary payer, once for the secondary payer) -- exactly like the
    # form itself. We keep rows as plain lists (in OUTPUT_COLUMNS order) so
    # those duplicate headers don't collide the way dict keys would.
    rows_out = []
    for pdf_file in pdf_files:
        try:
            data = extract_fields(pdf_file)
            row = [pdf_file.name] + [data.get(key, "") for _, key in OUTPUT_COLUMNS]
            rows_out.append(row)
            print(f"Extracted: {pdf_file.name}")
        except Exception as e:
            print(f"FAILED on {pdf_file.name}: {e}")

    if not rows_out:
        return

    header_labels = ["__source_file"] + [display_name for display_name, _ in OUTPUT_COLUMNS]

    with open(output_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header_labels)
        writer.writerows(rows_out)

    print(f"\nSaved {len(rows_out)} record(s) to {output_csv}")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        # Run from a terminal with arguments, e.g.:
        #   python extract_admission_fields.py "C:\path\to\pdfs" -o out.csv
        parser = argparse.ArgumentParser(description="Extract fields from CareOne-style admission record PDFs.")
        parser.add_argument("input", help="Path to a single PDF or a folder of PDFs")
        parser.add_argument("-o", "--output", default="extracted_fields.csv", help="Output CSV path")
        args = parser.parse_args()
        process_path(args.input, args.output)
    else:
        # No arguments given -- happens when you click "Run" in IDLE/an editor,
        # or double-click the .py file. Pop up a folder picker so you just
        # click your way to the folder instead of typing a path.
        print("No command-line arguments given -- opening a folder picker...\n")

        # Change this if you want a different starting folder to open to.
        DEFAULT_FOLDER = r"C:\Users\lmahalingam\Desktop\Personal\Python\Real Project\SCT PDF Extraction"

        folder = None
        try:
            import tkinter as tk
            from tkinter import filedialog

            root = tk.Tk()
            root.withdraw()          # hide the empty main window
            root.attributes("-topmost", True)  # bring the dialog to the front

            start_dir = DEFAULT_FOLDER if Path(DEFAULT_FOLDER).is_dir() else str(Path.home())
            folder = filedialog.askdirectory(
                title="Select the folder containing your admission record PDFs",
                initialdir=start_dir,
            )
            root.destroy()
        except Exception as e:
            print(f"(Folder picker unavailable: {e})")

        if not folder:
            # User cancelled the dialog, or tkinter isn't available -- fall
            # back to typing the path in.
            folder = input(
                f"Enter the folder containing your PDFs\n"
                f"(press Enter to use: {DEFAULT_FOLDER}): "
            ).strip().strip('"')
            if not folder:
                folder = DEFAULT_FOLDER

        output = str(Path(folder) / "extracted_fields.csv")
        print(f"\nFolder selected: {folder}")
        print(f"Output will be saved to: {output}\n")

        process_path(folder, output)
        try:
            input("\nDone. Press Enter to close this window...")
        except EOFError:
            pass
