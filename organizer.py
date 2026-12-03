"""
Folder Organizer.

- Moves loose files from a folder into category subfolders (Images, Documents...).
- Logs every operation (organizer.log) and keeps a cumulative Excel history (report.xlsx).
- Settings you can change: TARGET_FOLDER and CATEGORIES (except 'Others').
"""
from pathlib import Path
import sys
import logging
from datetime import datetime
import pandas as pd

# The log and the report live next to the script, OUTSIDE the organized folder,
# otherwise the script would try to move its own output files.
LOG_FILE = Path(__file__).resolve().parent / "organizer.log"
REPORT_FILE = Path(__file__).resolve().parent / "report.xlsx"

# Every event is written to the log file and also shown in the terminal.
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)

# Change this to the folder you want to organize. (Tip: copy the path from the address bar in File Explorer.)
TARGET_FOLDER = Path(r"C:\Users\YOUR_USER\Downloads")

# Each category becomes a subfolder named after its key.
# To add a new category, add a key and list its extensions.
CATEGORIES = {
    'Images': ['.jpg', '.jpeg', '.png', '.gif', '.jfif', '.webp'],
    'Documents': ['.pdf', '.docx', '.txt', '.pptx', '.html', '.json'],
    'Spreadsheets': ['.xlsx', '.csv'],
    'Archives': ['.zip', '.rar', '.7z', '.gz'],
    'Programs': ['.exe', '.msi'],
    'Audio': ['.mp3', '.m4a'],
    'Videos': ['.mp4'],
    # 'Others' is intentionally empty: any file not matched by the other categories is sent here.
    # This key MUST exist, because it is also the fallback destination.
    'Others': []
}

# Fail early if the target folder is invalid, before touching anything.
if not TARGET_FOLDER.is_dir():
    logging.critical("Invalid or nonexistent directory")
    # The CRITICAL message was already shown in the terminal by logging, so exit without repeating it.
    sys.exit(1)

# Create the subfolders from CATEGORIES.
for subfolder in CATEGORIES:
    try:
        (TARGET_FOLDER / subfolder).mkdir(exist_ok=True)
    except OSError as error:
        # A failure here is global (the environment is wrong), so log it and stop instead of trying to move files.
        logging.critical(f"Could not create subfolder '{subfolder}': {error}")
        sys.exit(1)

# One entry per processed file (success or error). At the end, it becomes the Excel report.
records = []

for file_path in TARGET_FOLDER.iterdir():
    # Safety check: skip directories, only files should be moved.
    if not file_path.is_file():
        continue

    category_found = None

    for category, extensions in CATEGORIES.items():
        # .lower() makes the match case-insensitive, so PHOTO.JPG and photo.jpg are treated the same.
        if file_path.suffix.lower() in extensions:
            category_found = category
            break
    # The fallback is only decided after every category has been checked.
    if category_found is None:
        category_found = 'Others'

    destination = TARGET_FOLDER / category_found / file_path.name

    # If a file with the same name already exists at the destination, add a counter
    # (photo_1.jpeg, photo_2.jpeg...) so the existing file is never overwritten.
    if destination.exists():
        counter = 1
        candidate = TARGET_FOLDER / category_found / f'{file_path.stem}_{counter}{file_path.suffix}'
        while candidate.exists():
            counter += 1
            candidate = TARGET_FOLDER / category_found / f'{file_path.stem}_{counter}{file_path.suffix}'
        # The free name replaces the original destination.
        destination = candidate

    # Moving a file can fail (locked, no permission), so it is guarded to keep the script from crashing.
    try:
        file_path.rename(destination)
        logging.info(f"{file_path.name} moved to {category_found}")
        # Success: record the final name, which may differ from the original if there was a collision.
        records.append({
            "file": file_path.name,
            "final_name": destination.name,
            "category": category_found,
            "source_folder": str(TARGET_FOLDER),
            "destination_folder": str(destination.parent),
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "status": "success",
            "details": ""
        })
    except OSError as error:
        logging.error(f"Failed to move {file_path.name}: {error}")
        # A failure on one file does not stop the script: it is recorded and the loop moves on.
        # final_name and destination_folder stay empty because the file was not moved.
        records.append({
            "file": file_path.name,
            "final_name": "",
            "category": category_found,
            "source_folder": str(TARGET_FOLDER),
            "destination_folder": "",
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "status": "error",
            "details": str(error)
        })

# Only touch the report if something was processed in this run.
if not records:
    logging.info("Nothing to record")
else:
    new_data = pd.DataFrame(records)
    try:
        # If a report already exists, append the new rows to the existing history.
        if REPORT_FILE.exists():
            old_data = pd.read_excel(REPORT_FILE)
            final_data = pd.concat([old_data, new_data], ignore_index=True)
        else:
            final_data = new_data
        # index=False prevents pandas from writing its row index as an extra column on every run.
        final_data.to_excel(REPORT_FILE, index=False)
    except OSError as error:
        # Usually happens when the report is open in Excel.
        # The files were already moved, so just log the error and finish normally.
        logging.error(f"Could not write the report (close the file if it is open): {error}")