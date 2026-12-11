import os
import re
from collections import defaultdict
from datetime import datetime

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

PDF = "sample_pdfs/level2_borderless_bank_statement.pdf"
OUT = "output/level2_bank_statement.xlsx"
HEADERS = ["Date", "Description", "Ref No", "Debit", "Credit", "Balance"]
TEXT_COLS = ["Date", "Description", "Ref No"]
NUM_COLS = ["Debit", "Credit", "Balance"]

with pdfplumber.open(PDF) as pdf:
    words = []
    for page in pdf.pages:
        words += page.extract_words()

# No borders and one of Debit/Credit is always empty, so columns are
# decided by x position under the header, not by word order.
header_top = next(w["top"] for w in words if w["text"] == "Date")
hdr = {w["text"]: w for w in words if abs(w["top"] - header_top) < 2}
left = {"Date": hdr["Date"]["x0"], "Description": hdr["Description"]["x0"],
        "Ref No": hdr["Ref"]["x0"]}
right = {c: hdr[c]["x1"] for c in NUM_COLS}
first_num_x = min(right.values()) - 60
AMOUNT = re.compile(r"^[\d,]+\.\d{2}$")

lines = defaultdict(list)
for w in words:
    if w["top"] > header_top + 5:
        lines[round(w["top"])].append(w)

rows = []
for top in sorted(lines):
    row = {c: "" for c in HEADERS}
    for w in sorted(lines[top], key=lambda w: w["x0"]):
        if w["x1"] > first_num_x and AMOUNT.match(w["text"]):
            # amounts are right aligned
            col = min(NUM_COLS, key=lambda c: abs(right[c] - w["x1"]))
        else:
            col = max((c for c in TEXT_COLS if left[c] <= w["x0"] + 1), key=lambda c: left[c])
        row[col] = (row[col] + " " + w["text"]).strip()
    rows.append(row)


def num(s):
    return float(s.replace(",", "")) if s else None


data = [[datetime.strptime(r["Date"], "%d-%m-%Y").date(), r["Description"],
         int(r["Ref No"]), num(r["Debit"]), num(r["Credit"]), num(r["Balance"])]
        for r in rows]

for prev, cur in zip(data, data[1:]):
    expected = round(prev[5] - (cur[3] or 0) + (cur[4] or 0), 2)
    assert abs(expected - cur[5]) < 0.02, f"Balance mismatch at {cur}"

wb = Workbook()
ws = wb.active
ws.title = "Bank Statement"
ws.append(HEADERS)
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
for c in ws["A"][1:]:
    c.number_format = "DD-MM-YYYY"
for col in "DEF":
    for c in ws[col][1:]:
        c.number_format = "#,##0.00"
for col, width in zip("ABCDEF", (12, 20, 10, 12, 12, 14)):
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT}: {len(data)} transactions, balance check passed")
