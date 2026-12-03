# Folder Organizer

A Python automation script that cleans up messy folders (such as *Downloads*) by sorting loose files into category subfolders, while keeping a full audit trail in a log file and a cumulative Excel report.

![Python](https://img.shields.io/badge/python-3.11%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)
![Platform](https://img.shields.io/badge/platform-Windows-lightgrey)

## Features

- **Automatic categorization** by file extension (Images, Documents, Spreadsheets, Archives, Programs, Audio, Videos, and a fallback for everything else).
- **Case-insensitive matching**: `PHOTO.JPG` and `photo.jpg` end up in the same place.
- **Collision-safe**: if a file with the same name already exists at the destination, the new one is renamed (`report.pdf` -> `report_1.pdf`, `report_2.pdf`...) instead of being overwritten.
- **Fault tolerant**: a locked or inaccessible file is logged and skipped; the rest of the run continues.
- **Fail-fast on environment errors**: an invalid target folder or a failure creating subfolders stops the script before any file is touched, with a non-zero exit code.
- **Dual logging**: every event goes to the terminal and to `organizer.log`, with timestamp and severity level.
- **Cumulative Excel report**: each run appends its results to `report.xlsx`, building a history over time.
- **Easily extensible**: add a new category by editing a single dictionary.

## How it works

```
Target folder
     |
     +-- validate folder and create category subfolders
     |
     +-- for each loose file:
     |      classify by extension (lowercased) -> fallback "Others"
     |      destination exists? -> generate a free name (_1, _2, ...)
     |      move file -> log result -> record it for the report
     |
     +-- append this run's records to report.xlsx
```

## Getting started

### Prerequisites

- Python 3.11 or newer (developed with 3.13; required by the pinned pandas version)
- Windows (developed and tested on Windows 11)

### Installation

```bash
git clone https://github.com/matheusfleite/folder-organizer.git
cd folder-organizer
pip install -r requirements.txt
```

### Configuration

Open `organizer.py` and set the folder you want to organize:

```python
TARGET_FOLDER = Path(r"C:\Users\YOUR_USER\Downloads\test_folder")
```

> **Warning:** this script **moves files** and has no undo. Always try it first on a **copy** of the folder.

### Usage

```bash
python organizer.py
```

## Customization

Categories live in the `CATEGORIES` dictionary. To add a new one, add a key with its list of extensions:

```python
CATEGORIES = {
    'Images': ['.jpg', '.jpeg', '.png', '.gif', '.jfif', '.webp'],
    'Documents': ['.pdf', '.docx', '.txt', '.pptx', '.html', '.json'],
    'Spreadsheets': ['.xlsx', '.csv'],
    'Archives': ['.zip', '.rar', '.7z', '.gz'],
    'Programs': ['.exe', '.msi'],
    'Audio': ['.mp3', '.m4a'],
    'Videos': ['.mp4'],
    'Fonts': ['.ttf', '.otf'],       # <- new category
    'Others': []                     # required: destination of unrecognized files
}
```

Each key becomes a subfolder. The `Others` key must always exist: it is the fallback destination for any extension not listed.

## Output

### Log (`organizer.log`)

```
2026-11-18 22:24:06 | INFO | photo.jpeg moved to Images
2026-11-18 22:24:06 | INFO | report.pdf moved to Documents
2026-11-18 22:24:07 | ERROR | Failed to move budget.xlsx: [WinError 32] The process cannot access the file because it is being used by another process
```

### Report (`report.xlsx`)

| Column | Description |
|---|---|
| `file` | Original file name |
| `final_name` | Final name (differs from the original when a collision was resolved) |
| `category` | Category the file was assigned to |
| `source_folder` | Folder the file came from |
| `destination_folder` | Folder the file was moved to (empty on error) |
| `timestamp` | Date and time of the operation |
| `status` | `success` or `error` |
| `details` | Error message, when applicable |

The log and the report are stored next to the script, **outside** the organized folder, so the script never tries to move its own output files.

## Design decisions

- **`pathlib` over `os.path`:** path building with `/` is more readable and less error-prone.
- **Log and report outside the target folder**: otherwise the script would classify and try to move them.
- **Per-file `try/except OSError`:** one locked file must not abort the whole run. Environment-level failures (invalid folder, cannot create subfolders) are treated differently and stop the script.
- **Collision handling before moving**: avoids silent overwrites, which behave differently across operating systems.
- **Data-driven categories**: classification logic is independent of the category list, so extending it requires no code changes.

## Known limitations

- Only files directly inside the target folder are organized; subfolders and their contents are ignored.
- Compound extensions such as `.tar.gz` are matched by their last part only (`.gz`).
- A corrupted `report.xlsx` is not handled and may raise an error when the history is read.
- There is no dry-run mode or undo.
- Tested on Windows only.

## Roadmap

- [ ] Dry-run mode (preview without moving)
- [ ] Target folder as a command-line argument (`argparse`)
- [ ] Categories loaded from a JSON/YAML config file
- [ ] Recursive mode
- [ ] Scheduled execution (Task Scheduler / cron)
- [ ] Automated tests with `pytest`

## Tech stack

- Python 3
- [pandas](https://pandas.pydata.org/) and [openpyxl](https://openpyxl.readthedocs.io/) for the Excel report
- Standard library: `pathlib`, `logging`, `datetime`, `sys`

## License

Distributed under the MIT License. See `LICENSE` for details.

## Author

**Matheus da Fonseca Leite**

Computer Science student at FEI

[LinkedIn](https://www.linkedin.com/in/matheus-fonseca-leite) | [GitHub](https://github.com/matheusfleite)