# Donor Letters Generator

## Goal

Automate the generation of personalized donor acknowledgment letters by merging data from an Excel spreadsheet into a Word template document.

## How It Works

1. **`donors.xlsx`** — Contains donor information in a structured table. Row 1 holds the column headers (e.g., `FIRST_NAME`, `LAST_NAME`, donation details); each subsequent row represents one donor.
2. **`DonorTemplate.docx`** — A Word document template with `{{PLACEHOLDER}}` variables that match the column headers in the spreadsheet.
3. **`donorsLetters.py`** — Reads every donor row from the Excel file, loads the template fresh for each person, replaces all placeholders with the donor's data, and saves an individual `.docx` file named `FirstNameLastName.docx`.

## Usage

```bash
pip install openpyxl python-docx
python donorsLetters.py
```

After running the script, one personalized letter per donor is saved in the same directory.

## Requirements

- Python 3.x
- `openpyxl`
- `python-docx`
