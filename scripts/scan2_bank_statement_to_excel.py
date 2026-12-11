import os
import re
from datetime import datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from ocr_helpers import clean, group_lines, ocr_words, render

PDF = "sample_pdfs/scan2_bank_statement.pdf"
OUT = "output/scan2_bank_statement.xlsx"
HEADERS = ["Date", "Description", "Ref No", "Debit", "Credit", "Balance"]
NUM_COLS = ["Debit", "Credit", "Balance"]
REVIEW_BELOW = 80

# common OCR letter/digit mixups, only used on number columns
DIGIT_FIX = str.maketrans({"O": "0", "o": "0", "D": "0", "S": "5", "s": "5",
                           "l": "1", "I": "1", "|": "1", "B": "8", "Z": "2"})
AMOUNT = re.compile(r"^[\d,]+\.\d{2}$")

lines = []
for page in render(PDF):
    grey, bw, tilt = clean(page)
    print(f"Straightened by {tilt} degrees")
    lines += group_lines(ocr_words(grey, min_conf=0))

h_index = next(i for i, l in enumerate(lines) if [w["text"] for w in l][:2] == ["Date", "Description"])
hdr = {w["text"]: w for w in lines[h_index]}
left = {"Date": hdr["Date"]["x0"], "Description": hdr["Description"]["x0"], "Ref No": hdr["Ref"]["x0"]}
right = {c: hdr[c]["x1"] for c in NUM_COLS}
num_area = min(right.values()) - 250

rows = []
for line in lines[h_index + 1:]:
    row = {c: "" for c in HEADERS}
    conf = {c: 100.0 for c in HEADERS}
    for w in line:
        text = w["text"]
        fixed = text.translate(DIGIT_FIX)
        if w["x1"] > num_area and AMOUNT.match(fixed):
            col, text = min(NUM_COLS, key=lambda c: abs(right[c] - w["x1"])), fixed
        else:
            col = max((c for c in left if left[c] <= w["x0"] + 10), key=lambda c: left[c])
            if col in ("Date", "Ref No"):
                text = fixed
        row[col] = (row[col] + " " + text).strip()
        conf[col] = min(conf[col], w["conf"])
    rows.append((row, conf))

flags = []
data = []
for r, (row, conf) in enumerate(rows, start=2):
    if not re.fullmatch(r"\d{2}-\d{2}-\d{4}", row["Date"]):
        flags.append((r, "Date", f"read as '{row['Date']}'"))
    if not re.fullmatch(r"\d{6}", row["Ref No"]):
        flags.append((r, "Ref No", f"read as '{row['Ref No']}'"))
    for c in ["Date", "Ref No"] + NUM_COLS:
        if row[c] and conf[c] < REVIEW_BELOW:
            flags.append((r, c, f"low OCR confidence ({conf[c]:.0f}%)"))
    num = lambda s: float(s.replace(",", "")) if s else None
    data.append([datetime.strptime(row["Date"], "%d-%m-%Y").date(), row["Description"],
                 row["Ref No"], num(row["Debit"]), num(row["Credit"]), num(row["Balance"])])

assert len(data) == 25, f"Expected 25 transactions, got {len(data)}"
for r, d in enumerate(data, start=2):
    if (d[3] is None) == (d[4] is None):
        flags.append((r, "Debit", "row needs exactly one of Debit / Credit"))
balance_errors = 0
for r, (prev, cur) in enumerate(zip(data, data[1:]), start=3):
    expected = round(prev[5] - (cur[3] or 0) + (cur[4] or 0), 2)
    if abs(expected - cur[5]) > 0.01:
        balance_errors += 1
        flags.append((r, "Balance", f"balance check failed: expected {expected:,.2f}"))
if balance_errors == 0:
    # if every balance adds up the amounts are fine, no need to flag them
    flags = [f for f in flags if not (f[1] in NUM_COLS and f[2].startswith("low OCR"))]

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

yellow = PatternFill("solid", fgColor="FFF2CC")
for r, col, reason in flags:
    c = ws.cell(row=r, column=HEADERS.index(col) + 1)
    c.fill = yellow
    c.comment = Comment(f"OCR: {reason}. Check against the scan.", "OCR")
rv = wb.create_sheet("Check These")
rv.append(["Row", "Column", "Why"])
for f in flags:
    rv.append(list(f))
for c in rv[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9D9D9")
rv.column_dimensions["C"].width = 45

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT}: {len(data)} transactions, balance check failures: {balance_errors}, "
      f"cells flagged: {len(flags)}")
