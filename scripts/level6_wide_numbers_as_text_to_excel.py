import os
import re

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PDF = "sample_pdfs/level6_wide_numbers_as_text.pdf"
OUT = "output/level6_wide_numbers_as_text.xlsx"


def to_number(s):
    s = s.strip()
    if s == "-":
        return 0
    if s.endswith("%"):
        return float(s[:-1]) / 100
    m = re.fullmatch(r"\(([\d,]+)\)", s)    # (23,064) means negative
    if m:
        return -int(m.group(1).replace(",", ""))
    return int(s.replace(",", ""))


def back_to_text(v, is_pct):
    if is_pct:
        return f"{v * 100:.1f}%"
    if v == 0:
        return "-"
    return f"({-v:,})" if v < 0 else f"{v:,}"


with pdfplumber.open(PDF) as pdf:
    table = pdf.pages[0].extract_table()
header, rows = table[0], table[1:]

data = [[r[0], *[to_number(v) for v in r[1:]]] for r in rows]

# every number should format back to exactly what the PDF shows
assert len(data) == 7 and all(len(r) == 14 for r in data), "Table shape differs from the PDF"
for raw, clean in zip(rows, data):
    for col, (text, value) in enumerate(zip(raw[1:], clean[1:]), start=1):
        assert back_to_text(value, header[col] == "YoY %") == text, \
            f"{raw[0]} {header[col]}: '{text}' became {value}"

wb = Workbook()
ws = wb.active
ws.title = "Net Profit by Store"
ws.append(header[:13] + ["Annual Total", header[13]])
for i, r in enumerate(data, start=2):
    ws.append(r[:13] + [f"=SUM(B{i}:M{i})", r[13]])

ACCOUNTING = '#,##0;[Red](#,##0);"-"'
thin = Side(style="thin")
for row in ws.iter_rows():
    for c in row:
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        if c.row > 1 and 2 <= c.column <= 14:
            c.number_format = ACCOUNTING
        if c.row > 1 and c.column == 15:
            c.number_format = "0.0%"
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9D9D9")
    c.alignment = Alignment(horizontal="center")
for c in ws["N"]:
    c.font = Font(bold=True)
ws.column_dimensions["A"].width = 10
for col in range(2, 14):
    ws.column_dimensions[get_column_letter(col)].width = 10
ws.column_dimensions["N"].width = 13
ws.column_dimensions["O"].width = 8
ws.freeze_panes = "B2"

os.makedirs("output", exist_ok=True)
wb.save(OUT)
negatives = sum(1 for r in data for v in r[1:13] if v < 0)
dashes = sum(1 for r in rows for v in r[1:13] if v == "-")
print(f"Saved {OUT}: 7 stores x 12 months, {negatives} negatives, {dashes} dashes")
