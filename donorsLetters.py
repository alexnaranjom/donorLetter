
from openpyxl import load_workbook
from docx import Document
from datetime import datetime

PATH = r'C:\letters\donorLetter'
EXCEL_PATH = f'{PATH}\\donors.xlsx'
TEMPLATE_PATH = f'{PATH}\\DonorTemplate.docx'


# Load Excel workbook
wb = load_workbook(EXCEL_PATH)
ws = wb.active


# Extract header and values (assumes row 1 = header, row 2 = data)
headers = [cell.value for cell in ws[1]]
values = []

for cell in ws[2]:
    if isinstance(cell.value, datetime):
        values.append(cell.value.strftime('%m/%d/%Y'))
    else:
        values.append(cell.value)

data = dict(zip(headers, values))

def replace_in_runs(runs, data):
    for run in runs:
        for key, value in data.items():
            placeholder = f'{{{{{key}}}}}'
            if placeholder in run.text:
                run.text = run.text.replace(placeholder, str(value))

for row in ws.iter_rows(min_row=2):
    values = []
    for cell in row:
        if isinstance(cell.value, datetime):
            values.append(cell.value.strftime('%m/%d/%Y'))
        else:
            values.append(cell.value)

    data = dict(zip(headers, values))

    # Load template fresh for each person
    doc = Document(TEMPLATE_PATH)

    # Replace placeholders
    for para in doc.paragraphs:
        replace_in_runs(para.runs, data)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    replace_in_runs(para.runs, data)

    # Save with dynamic name
    first = data.get('FIRST_NAME', '')
    last = data.get('LAST_NAME', '')
    nameFile = f'{first}{last}'
    doc.save(f'{PATH}\\{nameFile}.docx')