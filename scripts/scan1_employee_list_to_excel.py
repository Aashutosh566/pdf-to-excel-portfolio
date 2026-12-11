import os
import re

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from ocr_helpers import best_read, clean, grid_cells, render

PDF = "sample_pdfs/scan1_employee_list.pdf"
OUT = "output/scan1_employee_list.xlsx"
REVIEW_BELOW = 85
WHITELIST = {"ID": "E0123456789", "Salary": "0123456789,"}

page = next(render(PDF))
grey, bw, tilt = clean(page)
cells = grid_cells(bw)
print(f"Straightened by {tilt} degrees, found {len(cells)} rows x {len(cells[0])} columns")

header = [best_read([grey, bw], box)[0] for box in cells[0]]
assert header == ["ID", "Name", "Department", "City", "Salary"], f"Header read as {header}"
table = [[best_read([grey, bw], box, WHITELIST.get(header[i])) for i, box in enumerate(row)]
         for row in cells[1:]]


def fix_name(s):
    # OCR often reads a capital I as l, e.g. "lyer"
    return re.sub(r"\bl(?=[a-z])", "I", s)


rows, flags = [], []
for r, row in enumerate(table, start=2):
    (eid, c0), (name, c1), (dept, c2), (city, c3), (sal, c4) = row
    fixed_name = fix_name(name)
    if fixed_name != name:
        flags.append((r, "Name", fixed_name, c1, f"auto-fixed from '{name}'"))
    if not re.fullmatch(r"E\d{3}", eid):
        flags.append((r, "ID", eid, c0, "not in E### format"))
    if not re.fullmatch(r"\d{1,3}(,\d{3})+", sal):
        flags.append((r, "Salary", sal, c4, "not a valid number format"))
    for col, text, conf in (("ID", eid, c0), ("Name", fixed_name, c1), ("Department", dept, c2),
                            ("City", city, c3), ("Salary", sal, c4)):
        if conf < REVIEW_BELOW:
            flags.append((r, col, text, conf, f"low OCR confidence ({conf:.0f}%)"))
    rows.append([eid, fixed_name, dept, city, int(sal.replace(",", "")) if sal else None])

assert len(rows) == 15, f"Expected 15 employees, got {len(rows)}"
assert [r[0] for r in rows] == [f"E{i:03}" for i in range(1, 16)], "IDs not E001..E015 in order"

wb = Workbook()
ws = wb.active
ws.title = "Employee List"
ws.append(header)
for r in rows:
    ws.append(r)
thin = Side(style="thin")
for row in ws.iter_rows():
    for c in row:
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9D9D9")
    c.alignment = Alignment(horizontal="center")
for c in ws["E"][1:]:
    c.number_format = "#,##0"
for col, width in zip("ABCDE", (8, 18, 14, 12, 12)):
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"

# anything uncertain goes yellow so it gets checked by hand
yellow = PatternFill("solid", fgColor="FFF2CC")
for r, col, text, conf, reason in flags:
    c = ws.cell(row=r, column=header.index(col) + 1)
    c.fill = yellow
    c.comment = Comment(f"OCR: {reason}. Check against the scan.", "OCR")

rv = wb.create_sheet("Check These")
rv.append(["Row", "Column", "Value read", "Confidence %", "Why"])
for r, col, text, conf, reason in flags:
    rv.append([r, col, text, round(conf), reason])
for c in rv[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9D9D9")
for col, width in zip("ABCDE", (6, 12, 16, 13, 34)):
    rv.column_dimensions[col].width = width

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT}: {len(rows)} employees, {len(flags)} cell(s) flagged for review")
