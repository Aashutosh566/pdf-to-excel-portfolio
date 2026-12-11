import os
import re

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

PDF = "sample_pdfs/level4_multiple_tables_financial.pdf"
OUT = "output/level4_multiple_tables_financial.xlsx"

tables = []
with pdfplumber.open(PDF) as pdf:
    page = pdf.pages[0]
    lines = page.extract_text_lines()
    for t in page.find_tables():
        # caption is the closest line above the table
        above = [l for l in lines if l["bottom"] <= t.bbox[1]]
        caption = above[-1]["text"]
        assert caption.startswith("Table"), f"No caption above table: {caption}"
        tables.append((caption, t.extract()))
    title = lines[0]["text"]
    notes = [l["text"] for l in lines
             if l["text"].startswith(("This report", "Notes:")) or l["text"] == "warehouse shifting."]


def clean(rows):
    header, body = rows[0], rows[1:]
    return header, [[r[0], *[int(v.replace(",", "")) for v in r[1:]]] for r in body]


cleaned = [(cap, *clean(rows)) for cap, rows in tables]

assert len(cleaned) == 3, f"Expected 3 tables, got {len(cleaned)}"
assert [len(b) for _, _, b in cleaned] == [5, 6, 4], "Row counts differ from the PDF"
_, _, revenue = cleaned[0]
segments, total_row = revenue[:-1], revenue[-1]
for r in segments:
    assert sum(r[1:5]) == r[5], f"Row total wrong for {r[0]}"
for col in range(1, 6):
    assert sum(r[col] for r in segments) == total_row[col], f"Column total wrong in column {col}"

thin = Side(style="thin")
wb = Workbook()
wb.remove(wb.active)

for caption, header, body in cleaned:
    name = re.sub(r"^Table \d+:\s*", "", caption)[:31]   # sheet names max 31 chars
    ws = wb.create_sheet(name)
    ws.append(header)
    for r in body:
        ws.append(r)
    for row in ws.iter_rows():
        for c in row:
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if c.row > 1 and c.column > 1:
                c.number_format = "#,##0"
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9D9D9")
        c.alignment = Alignment(horizontal="center")
    if body[-1][0] == "Total":
        for c in ws[ws.max_row]:
            c.font = Font(bold=True)
    ws.column_dimensions["A"].width = 16
    for i in range(2, len(header) + 1):
        ws.column_dimensions[chr(64 + i)].width = 12
    ws.freeze_panes = "A2"

info = wb.create_sheet("Report Info")
info.append([title])
info["A1"].font = Font(bold=True, size=13)
info.append([" ".join(notes[:1])])
info.append([" ".join(notes[1:])])
info.column_dimensions["A"].width = 110

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT}")
for caption, _, body in cleaned:
    print(f"  {caption}: {len(body)} rows")
