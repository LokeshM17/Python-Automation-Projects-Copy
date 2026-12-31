import os
import re
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox
from datetime import datetime

# ============================================================
# NPI -> PRACTICE -> FOLDER MAPPING
# ============================================================

NPI_MAPPING = {
    "1285898098": {
        "practiceName": "Senior Care Therapy",
        "folder": "SCT"
    },
    "1437628203": {
        "practiceName": "Senior Care Therapy Psychology of New York",
        "folder": "SCT"
    },
    "1912500463": {
        "practiceName": "Senior Care Therapy of LCSW of Maryland",
        "folder": "SCT"
    },
    "1932677168": {
        "practiceName": "Senior Care Therapy LCSW of New York",
        "folder": "SCT"
    },
    "1003320672": {
        "practiceName": "Senior Care Therapy of Pennsylvania",
        "folder": "SCT"
    },
    "1265017180": {
        "practiceName": "Senior Care Therapy of Virginia",
        "folder": "SCT"
    },

    "1538499181": {
        "practiceName": "NJ Memory and Behavioral Care",
        "folder": "Pelrous"
    },
    "1336912005": {
        "practiceName": "NY Memory and Behavioral Care",
        "folder": "Pelrous"
    },
    "1659263457": {
        "practiceName": "MD Memory and Behavioral Care",
        "folder": "Pelrous"
    },
    "1437855855": {
        "practiceName": "PA Memory and Behavioral Care",
        "folder": "Pelrous"
    },

    "1477859544": {
        "practiceName": "NYNJ Psychiatric Associates",
        "folder": "NYNJ"
    },
    "1932926060": {
        "practiceName": "PSYCHIATRIC NYNJ PLLC",
        "folder": "NYNJ"
    }
}


# ============================================================
# CONFIGURATION
# ============================================================

SUPPORTED_EXTENSIONS = (
    ".835",
    ".txt",
    ".edi"
)

LOG_FILE_NAME = "NPI_Folder_Sorting_Log.csv"

# Create regex containing all NPIs
NPI_PATTERN = re.compile(
    r"(?<!\d)(" + "|".join(map(re.escape, NPI_MAPPING.keys())) + r")(?!\d)"
)


# ============================================================
# SELECT SOURCE FOLDER
# ============================================================

def select_folder():
    root = tk.Tk()
    root.withdraw()

    folder = filedialog.askdirectory(
        title="Select Folder Containing 835 Files"
    )

    root.destroy()

    return folder


# ============================================================
# READ 835 FILE
# ============================================================

def read_835_file(file_path):
    """
    Read the 835 file using several possible encodings.
    """

    encodings = [
        "utf-8",
        "utf-8-sig",
        "cp1252",
        "latin-1"
    ]

    for encoding in encodings:
        try:
            with open(
                file_path,
                "r",
                encoding=encoding,
                errors="strict"
            ) as file:
                return file.read()

        except UnicodeDecodeError:
            continue

    # Last option
    with open(
        file_path,
        "r",
        encoding="latin-1",
        errors="ignore"
    ) as file:
        return file.read()


# ============================================================
# FIND MATCHING NPI
# ============================================================

def find_matching_npi(content):
    """
    Search the entire 835 file for the NPIs from the mapping.

    Returns:
        NPI if found
        None if no NPI is found
    """

    matches = NPI_PATTERN.findall(content)

    if not matches:
        return None

    # Remove duplicates while preserving order
    unique_matches = list(dict.fromkeys(matches))

    # If one or more valid NPIs are found,
    # use the first valid NPI.
    return unique_matches[0]


# ============================================================
# SAFE DESTINATION PATH
# ============================================================

def get_safe_destination(destination_folder, filename):
    """
    Prevent overwriting an existing file.
    """

    destination_path = os.path.join(
        destination_folder,
        filename
    )

    if not os.path.exists(destination_path):
        return destination_path

    name, extension = os.path.splitext(filename)

    counter = 1

    while True:

        new_filename = f"{name}_{counter}{extension}"

        destination_path = os.path.join(
            destination_folder,
            new_filename
        )

        if not os.path.exists(destination_path):
            return destination_path

        counter += 1


# ============================================================
# WRITE CSV LOG
# ============================================================

def write_log(log_file, rows):

    import csv

    file_exists = os.path.exists(log_file)

    with open(
        log_file,
        "a",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        writer = csv.writer(file)

        if not file_exists:

            writer.writerow([
                "Processed Date",
                "File Name",
                "Matched NPI",
                "Practice Name",
                "Folder",
                "Original Path",
                "Destination Path",
                "Status",
                "Error"
            ])

        for row in rows:
            writer.writerow(row)


# ============================================================
# PROCESS FILES
# ============================================================

def process_files(source_folder):

    # --------------------------------------------------------
    # Create destination folders
    # --------------------------------------------------------

    sct_folder = os.path.join(
        source_folder,
        "SCT"
    )

    pelrous_folder = os.path.join(
        source_folder,
        "Pelrous"
    )

    nynj_folder = os.path.join(
        source_folder,
        "NYNJ"
    )

    unmatched_folder = os.path.join(
        source_folder,
        "Unmatched"
    )

    for folder in [
        sct_folder,
        pelrous_folder,
        nynj_folder,
        unmatched_folder
    ]:
        os.makedirs(
            folder,
            exist_ok=True
        )

    # --------------------------------------------------------
    # Folder dictionary
    # --------------------------------------------------------

    destination_folders = {
        "SCT": sct_folder,
        "Pelrous": pelrous_folder,
        "NYNJ": nynj_folder
    }

    # --------------------------------------------------------
    # Get files
    # --------------------------------------------------------

    all_files = []

    for filename in os.listdir(source_folder):

        file_path = os.path.join(
            source_folder,
            filename
        )

        if not os.path.isfile(file_path):
            continue

        # Do not process the log file
        if filename == LOG_FILE_NAME:
            continue

        # Only process supported files
        extension = os.path.splitext(
            filename
        )[1].lower()

        if extension in SUPPORTED_EXTENSIONS:
            all_files.append(filename)

    # --------------------------------------------------------
    # Counters
    # --------------------------------------------------------

    total_files = len(all_files)
    matched_count = 0
    unmatched_count = 0
    error_count = 0

    log_rows = []

    # --------------------------------------------------------
    # Process each file
    # --------------------------------------------------------

    for index, filename in enumerate(all_files, start=1):

        original_path = os.path.join(
            source_folder,
            filename
        )

        print()
        print("=" * 80)
        print(f"Processing {index} of {total_files}")
        print(f"File: {filename}")

        processed_date = datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        try:

            # ------------------------------------------------
            # Read file
            # ------------------------------------------------

            content = read_835_file(
                original_path
            )

            # ------------------------------------------------
            # Find NPI
            # ------------------------------------------------

            matched_npi = find_matching_npi(
                content
            )

            # ------------------------------------------------
            # NPI NOT FOUND
            # ------------------------------------------------

            if not matched_npi:

                destination_path = get_safe_destination(
                    unmatched_folder,
                    filename
                )

                shutil.move(
                    original_path,
                    destination_path
                )

                unmatched_count += 1

                print("NPI: NOT FOUND")
                print("Status: Moved to Unmatched")

                log_rows.append([
                    processed_date,
                    filename,
                    "",
                    "",
                    "Unmatched",
                    original_path,
                    destination_path,
                    "Unmatched",
                    ""
                ])

                continue

            # ------------------------------------------------
            # Get mapping
            # ------------------------------------------------

            mapping = NPI_MAPPING.get(
                matched_npi
            )

            if not mapping:

                destination_path = get_safe_destination(
                    unmatched_folder,
                    filename
                )

                shutil.move(
                    original_path,
                    destination_path
                )

                unmatched_count += 1

                log_rows.append([
                    processed_date,
                    filename,
                    matched_npi,
                    "",
                    "Unmatched",
                    original_path,
                    destination_path,
                    "NPI Found But Not Mapped",
                    ""
                ])

                continue

            # ------------------------------------------------
            # Practice
            # ------------------------------------------------

            practice_name = mapping[
                "practiceName"
            ]

            folder_name = mapping[
                "folder"
            ]

            destination_folder = destination_folders.get(
                folder_name
            )

            if not destination_folder:

                destination_folder = unmatched_folder

            # ------------------------------------------------
            # Destination
            # ------------------------------------------------

            destination_path = get_safe_destination(
                destination_folder,
                filename
            )

            # ------------------------------------------------
            # Move file
            # ------------------------------------------------

            shutil.move(
                original_path,
                destination_path
            )

            matched_count += 1

            print(f"NPI: {matched_npi}")
            print(f"Practice: {practice_name}")
            print(f"Folder: {folder_name}")
            print("Status: Successfully Moved")

            log_rows.append([
                processed_date,
                filename,
                matched_npi,
                practice_name,
                folder_name,
                original_path,
                destination_path,
                "Success",
                ""
            ])

        except Exception as e:

            error_count += 1

            error_message = str(e)

            print(f"ERROR: {error_message}")

            log_rows.append([
                processed_date,
                filename,
                "",
                "",
                "",
                original_path,
                "",
                "Error",
                error_message
            ])

    # --------------------------------------------------------
    # Write log
    # --------------------------------------------------------

    log_file = os.path.join(
        source_folder,
        LOG_FILE_NAME
    )

    write_log(
        log_file,
        log_rows
    )

    # --------------------------------------------------------
    # Summary
    # --------------------------------------------------------

    print()
    print("=" * 80)
    print("PROCESS COMPLETED")
    print("=" * 80)

    print(f"Total Files     : {total_files}")
    print(f"Matched Files   : {matched_count}")
    print(f"Unmatched Files : {unmatched_count}")
    print(f"Errors          : {error_count}")
    print(f"Log File        : {log_file}")

    # --------------------------------------------------------
    # Show message
    # --------------------------------------------------------

    root = tk.Tk()
    root.withdraw()

    messagebox.showinfo(
        "835 NPI Sorting Completed",
        f"Processing Completed!\n\n"
        f"Total Files: {total_files}\n"
        f"Matched: {matched_count}\n"
        f"Unmatched: {unmatched_count}\n"
        f"Errors: {error_count}\n\n"
        f"Folders created:\n"
        f"SCT\n"
        f"Pelrous\n"
        f"NYNJ\n"
        f"Unmatched\n\n"
        f"Log:\n{LOG_FILE_NAME}"
    )

    root.destroy()


# ============================================================
# MAIN
# ============================================================

def main():

    print("=" * 80)
    print("835 NPI FOLDER SORTING BOT")
    print("=" * 80)

    print()
    print("Select the folder containing your 835 files...")

    source_folder = select_folder()

    if not source_folder:

        print("No folder selected.")
        return

    print()
    print(f"Selected Folder:")
    print(source_folder)

    process_files(
        source_folder
    )


# ============================================================
# START PROGRAM
# ============================================================

if __name__ == "__main__":
    main()

