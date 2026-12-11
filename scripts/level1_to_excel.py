import os

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

PDF = "sample_pdfs/level1_basic_employee_list.pdf"
OUT = "output/level1_employee_list.xlsx"

with pdfplumber.open(PDF) as pdf:
    table = pdf.pages[0].extract_table()

header, rows = table[0], table[1:]
for r in rows:
    r[4] = int(r[4].replace(",", ""))   # salary

wb = Workbook()
ws = wb.active
ws.title = "Employee List"
ws.append(header)
for r in rows:
    ws.append(r)

thin = Side(style="thin")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
for cell in ws[1]:
    cell.font = Font(bold=True)
    cell.fill = PatternFill("solid", fgColor="D9D9D9")
    cell.alignment = Alignment(horizontal="center")
for row in ws.iter_rows():
    for cell in row:
        cell.border = border
for cell in ws["E"][1:]:
    cell.number_format = "#,##0"
for col, width in zip("ABCDE", (8, 18, 14, 12, 12)):
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT}: {len(rows)} employees")
