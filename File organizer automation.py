import os
import shutil

folder = r"C:\Users\lmahalingam\Downloads"

files = os.listdir(folder)

excel_folder = os.path.join(folder,"EXCEL")
pdf_folder = os.path.join(folder,"PDF")
csv_folder = os.path.join(folder,"CSV")
zip_folder = os.path.join(folder,"ZIP")
others_folder = os.path.join(folder,"OTHERS")

os.makedirs(excel_folder, exist_ok = True)
os.makedirs(pdf_folder, exist_ok = True)
os.makedirs(zip_folder, exist_ok = True)
os.makedirs(others_folder, exist_ok = True)

print("Folder Created Succesfully!")

for file in files:

    source = os.path.join(folder,file)

    if not os.path.isfile(source):
        continue

    if file.lower().endswith(".xlsx"):
        destination = os.path.join(excel_folder,file)
        folder_name = "EXCEL"

        print("Moved to Excel File:", file)

    elif file.lower().endswith("pdf"):
        destination = os.path.join(pdf_folder,file)
        folder_name = "PDF"

        print("Moved to PDF Files:",file)

    elif file.lower().endswith("csv"):
        destination = os.path.join(csv_folder,file)
        folder_name = "CSV"

        print("Moved to CSV files:",file)

    elif file.lower().endswith("zip"):
        destination = os.path.join(zip_folder,file)
        folder_name = "ZIP"

    else:
        continue

    try:
        if os.path.exists(source):
            shutil.move(source, destination)
            print("Moved to",folder_name + ":",file)

        else:

                print("File not found, skipped:",file)

    except Exception as error:
        print("Could not move:",file)
        print("Reason",error)

    
print("Automation Completed!!!!")
