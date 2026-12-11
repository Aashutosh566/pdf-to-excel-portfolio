import os
from datetime import date

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

PDF = "sample_pdfs/level3_multipage_sales_report.pdf"
OUT = "output/level3_multipage_sales_report.xlsx"

header, rows = None, []
with pdfplumber.open(PDF) as pdf:
    for page in pdf.pages:
        table = page.extract_table()
        if header is None:
            header = table[0]
        rows += [r for r in table if r != header]   # header repeats on every page


def num(s):
    return int(s.replace(",", ""))


data = [[r[0], date.fromisoformat(r[1]), r[2], r[3], num(r[4]), num(r[5]), num(r[6])]
        for r in rows]

assert len(data) == 150, f"Expected 150 orders, got {len(data)}"
ids = [d[0] for d in data]
assert ids == [f"ORD-{1001 + i}" for i in range(150)], "Order IDs missing or out of order"
for d in data:
    assert d[4] * d[5] == d[6], f"Qty x Unit Price != Total in {d[0]}"

wb = Workbook()
ws = wb.active
ws.title = "Sales Report"
ws.append(header)
for d in data:
    ws.append(d)

thin = Side(style="thin")
for row in ws.iter_rows():
    for c in row:
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9D9D9")
    c.alignment = Alignment(horizontal="center")
for c in ws["B"][1:]:
    c.number_format = "DD-MM-YYYY"
for col in "EFG":
    for c in ws[col][1:]:
        c.number_format = "#,##0"
for col, width in zip("ABCDEFG", (11, 12, 9, 12, 6, 11, 12)):
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT}: {len(data)} orders, grand total {sum(d[6] for d in data):,}")
