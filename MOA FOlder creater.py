import os
import re
import shutil
import csv
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox


# ============================================================
# FACILITY PDF ORGANIZER
# ============================================================

def normalize_name(name):
    """
    Normalize facility names so that:
        Cedar HIll
        Cedar Hill
        CEDAR HILL

    are treated as the same facility.

    Also treats:
        &
        and

    as equivalent.
    """

    if not name:
        return ""

    name = name.strip()

    # Replace & with "and"
    name = re.sub(r"\s*&\s*", " and ", name, flags=re.IGNORECASE)

    # Normalize "and"
    name = re.sub(r"\band\b", " and ", name, flags=re.IGNORECASE)

    # Remove punctuation
    name = re.sub(r"[^A-Za-z0-9]+", " ", name)

    # Lowercase
    name = name.lower()

    # Remove duplicate spaces
    name = re.sub(r"\s+", " ", name).strip()

    return name


def clean_facility_name(filename):
    """
    Extract the facility name from the PDF filename.

    Examples:

    Alcoa Pines Feb 2026 Psychology Invoice D26-02-1248.pdf
        -> Alcoa Pines

    Allegiant Wellness & Rehab Apr 2026 Psychiatry Invoice M26-04-12772.pdf
        -> Allegiant Wellness & Rehab

    Cedar Hill Continuing Care Center PSYCHOLOGY Invoice D26-06-18828.pdf
        -> Cedar Hill Continuing Care Center
    """

    # Remove .pdf
    name = os.path.splitext(filename)[0]

    # Remove duplicate marker such as (1), (2)
    name = re.sub(r"\s*\(\d+\)\s*$", "", name)

    # --------------------------------------------------------
    # First priority:
    # Month + year
    # --------------------------------------------------------

    month_pattern = (
        r"\b(?:"
        r"January|February|March|April|May|June|July|August|"
        r"September|October|November|December|"
        r"Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec"
        r")\b"
    )

    match = re.search(
        month_pattern + r"\s+\d{4}",
        name,
        flags=re.IGNORECASE
    )

    if match:
        facility = name[:match.start()].strip()
        return clean_folder_name(facility)

    # --------------------------------------------------------
    # Second priority:
    # Four digit year
    # --------------------------------------------------------

    match = re.search(r"\b20\d{2}\b", name)

    if match:
        facility = name[:match.start()].strip()
        return clean_folder_name(facility)

    # --------------------------------------------------------
    # Third priority:
    # Psychology / Psychiatry / Invoice
    # --------------------------------------------------------

    service_pattern = (
        r"\b(?:"
        r"PSYCHOLOGY|PSYCHIATRY|PSYCHIATRIC|INVOICE"
        r")\b"
    )

    match = re.search(
        service_pattern,
        name,
        flags=re.IGNORECASE
    )

    if match:
        facility = name[:match.start()].strip()
        return clean_folder_name(facility)

    # --------------------------------------------------------
    # If nothing matched, use the complete filename
    # --------------------------------------------------------

    return clean_folder_name(name)


def clean_folder_name(name):
    """
    Clean the final facility folder name.
    """

    name = name.strip()

    # Replace underscores with spaces
    name = name.replace("_", " ")

    # Remove trailing separators
    name = re.sub(r"[\s._-]+$", "", name)

    # Remove duplicate spaces
    name = re.sub(r"\s+", " ", name)

    return name.strip()


def find_existing_facility_folder(root_folder, facility_name):
    """
    Find an existing folder using normalized comparison.

    Example:

        Existing folder:
            Cedar Hill

        New facility:
            Cedar HIll

    Both will match.
    """

    target_normalized = normalize_name(facility_name)

    try:
        items = os.listdir(root_folder)
    except Exception:
        return None

    for item in items:

        full_path = os.path.join(root_folder, item)

        if not os.path.isdir(full_path):
            continue

        # Do not use Status as a facility folder
        if item.lower() == "status":
            continue

        if normalize_name(item) == target_normalized:
            return full_path

    return None


def get_unique_destination(destination_folder, filename):
    """
    Prevent overwriting an existing PDF.

    Example:

        Invoice.pdf
        Invoice_Duplicate_1.pdf
        Invoice_Duplicate_2.pdf
    """

    destination = os.path.join(destination_folder, filename)

    if not os.path.exists(destination):
        return destination

    base, extension = os.path.splitext(filename)

    counter = 1

    while True:

        new_filename = (
            f"{base}_Duplicate_{counter}{extension}"
        )

        destination = os.path.join(
            destination_folder,
            new_filename
        )

        if not os.path.exists(destination):
            return destination

        counter += 1


def organize_pdfs(root_folder):

    status_folder = os.path.join(
        root_folder,
        "Status"
    )

    os.makedirs(status_folder, exist_ok=True)

    # --------------------------------------------------------
    # IMPORTANT:
    # Only process PDFs in the MAIN folder.
    #
    # This prevents the program from processing PDFs that
    # were already moved into facility folders.
    # --------------------------------------------------------

    pdf_files = []

    for item in os.listdir(root_folder):

        full_path = os.path.join(
            root_folder,
            item
        )

        if (
            os.path.isfile(full_path)
            and item.lower().endswith(".pdf")
        ):
            pdf_files.append(full_path)

    total = len(pdf_files)

    moved = 0
    failed = 0

    report_rows = []

    print()
    print("=" * 70)
    print("FACILITY PDF ORGANIZER")
    print("=" * 70)
    print()

    print(f"PDF files found: {total}")
    print()

    for index, pdf_path in enumerate(pdf_files, start=1):

        filename = os.path.basename(pdf_path)

        print(
            f"[{index}/{total}] Processing: {filename}"
        )

        try:

            # ------------------------------------------------
            # Extract facility name
            # ------------------------------------------------

            facility_name = clean_facility_name(
                filename
            )

            if not facility_name:
                raise Exception(
                    "Could not determine facility name"
                )

            # ------------------------------------------------
            # Look for an existing matching folder
            # ------------------------------------------------

            facility_folder = (
                find_existing_facility_folder(
                    root_folder,
                    facility_name
                )
            )

            # ------------------------------------------------
            # Create folder if it doesn't exist
            # ------------------------------------------------

            if facility_folder is None:

                facility_folder = os.path.join(
                    root_folder,
                    facility_name
                )

                os.makedirs(
                    facility_folder,
                    exist_ok=True
                )

                folder_action = "Created Folder"

            else:

                folder_action = "Existing Folder"

            # ------------------------------------------------
            # Create destination filename
            # ------------------------------------------------

            destination = get_unique_destination(
                facility_folder,
                filename
            )

            # ------------------------------------------------
            # MOVE PDF
            # ------------------------------------------------

            shutil.move(
                pdf_path,
                destination
            )

            moved += 1

            print(
                f"    Facility : {facility_name}"
            )

            print(
                f"    Folder   : {facility_folder}"
            )

            print(
                f"    Status   : MOVED"
            )

            print()

            report_rows.append([
                filename,
                facility_name,
                os.path.basename(facility_folder),
                destination,
                folder_action,
                "MOVED",
                ""
            ])

        except Exception as error:

            failed += 1

            print(
                f"    Status   : FAILED"
            )

            print(
                f"    Error    : {error}"
            )

            print()

            report_rows.append([
                filename,
                "",
                "",
                "",
                "",
                "FAILED",
                str(error)
            ])

    # --------------------------------------------------------
    # Create CSV report
    # --------------------------------------------------------

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    report_file = os.path.join(
        status_folder,
        f"Invoice_Sorting_{timestamp}.csv"
    )

    with open(
        report_file,
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as csv_file:

        writer = csv.writer(csv_file)

        writer.writerow([
            "PDF Name",
            "Facility Name",
            "Destination Folder",
            "Destination Path",
            "Folder Action",
            "Status",
            "Error"
        ])

        writer.writerows(report_rows)

    # --------------------------------------------------------
    # Final summary
    # --------------------------------------------------------

    print("=" * 70)
    print("PROCESS COMPLETED")
    print("=" * 70)

    print()
    print(f"Total PDFs : {total}")
    print(f"Moved      : {moved}")
    print(f"Failed     : {failed}")
    print()
    print(f"Report     : {report_file}")
    print()
    print("=" * 70)

    return total, moved, failed, report_file


def select_folder():

    root = tk.Tk()

    root.withdraw()

    root.attributes("-topmost", True)

    folder = filedialog.askdirectory(
        title="Select the folder containing the invoice PDFs"
    )

    root.destroy()

    return folder


# ============================================================
# MAIN
# ============================================================

if __name__ == "__main__":

    print()
    print("=" * 70)
    print("FACILITY PDF ORGANIZER")
    print("=" * 70)
    print()

    selected_folder = select_folder()

    if not selected_folder:

        print("No folder selected.")
        input("Press Enter to exit...")
        exit()

    print()
    print(f"Selected folder:")
    print(selected_folder)
    print()

    total, moved, failed, report = organize_pdfs(
        selected_folder
    )

    # --------------------------------------------------------
    # Completion message
    # --------------------------------------------------------

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    messagebox.showinfo(
        "PDF Organizer Completed",
        f"Process completed!\n\n"
        f"Total PDFs: {total}\n"
        f"Moved: {moved}\n"
        f"Failed: {failed}\n\n"
        f"Report saved in the Status folder."
    )

    root.destroy()
