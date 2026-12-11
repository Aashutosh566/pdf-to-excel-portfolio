import os
import re
from datetime import datetime

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

PDF = "sample_pdfs/level5_messy_invoices.pdf"
OUT = "output/level5_messy_invoices.xlsx"


def num(s):
    return int(s.replace(",", ""))


def find(pattern, text):
    m = re.search(pattern, text)
    assert m, f"Pattern not found: {pattern}"
    return m.group(1).strip()


def to_date(s):
    return datetime.strptime(s, "%d %b %Y").date()


invoices, items = [], []
with pdfplumber.open(PDF) as pdf:
    for page in pdf.pages:
        text = page.extract_text()

        # Totals come from the text, not the table: the bold "Grand Total"
        # runs over the cell border and the table splits it as 'Grand Tota' | 'l71,390'.
        inv_no = find(r"Invoice No:\s*(\S+)", text)
        inv = {
            "Invoice No": inv_no,
            "Invoice Date": to_date(find(r"Invoice Date:\s*(.+)", text)),
            "Due Date": to_date(find(r"Due Date:\s*(.+)", text)),
            "Client": find(r"Bill To:\s*(.+?)\s+Due Date:", text),
            "Address": find(r"Address:\s*(.+?)\s+Client GSTIN:", text),
            "Client GSTIN": find(r"Client GSTIN:\s*(\S+)", text),
            "Subtotal": num(find(r"Subtotal\s*([\d,]+)", text)),
            "GST 18%": num(find(r"GST 18%\s*([\d,]+)", text)),
            "Grand Total": num(find(r"Grand Total\s*([\d,]+)", text)),
        }

        page_items = []
        for r in page.extract_table():
            if r[0] and r[0].isdigit():
                page_items.append({
                    "Invoice No": inv_no,
                    "#": int(r[0]),
                    "Item": r[1].replace("\n", " "),
                    "Description": r[2].replace("\n", " "),
                    "HSN/SAC": r[3],
                    "Qty": num(r[4]),
                    "Rate": num(r[5]),
                    "Amount": num(r[6]),
                })
        inv["Items"] = len(page_items)

        for it in page_items:
            assert it["Qty"] * it["Rate"] == it["Amount"], f"{inv_no} item {it['#']}: Qty x Rate != Amount"
        assert [it["#"] for it in page_items] == list(range(1, len(page_items) + 1)), f"{inv_no}: item numbers skip"
        assert sum(it["Amount"] for it in page_items) == inv["Subtotal"], f"{inv_no}: items != Subtotal"
        assert round(inv["Subtotal"] * 0.18) == inv["GST 18%"], f"{inv_no}: GST is not 18%"
        assert inv["Subtotal"] + inv["GST 18%"] == inv["Grand Total"], f"{inv_no}: Grand Total wrong"

        invoices.append(inv)
        items += page_items

assert len(invoices) == 3 and len(items) == 14, f"Got {len(invoices)} invoices, {len(items)} items"


def write_sheet(ws, rows, widths, formats):
    headers = list(rows[0].keys())
    ws.append(headers)
    for r in rows:
        ws.append([r[h] for h in headers])
    thin = Side(style="thin")
    for row in ws.iter_rows():
        for c in row:
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            c.alignment = Alignment(vertical="top", wrap_text=(headers[c.column - 1] in ("Description", "Address")))
            if c.row > 1 and headers[c.column - 1] in formats:
                c.number_format = formats[headers[c.column - 1]]
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9D9D9")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = "A2"


wb = Workbook()
write_sheet(wb.active, invoices,
            widths=(14, 13, 12, 24, 30, 18, 11, 10, 12, 7),
            formats={"Invoice Date": "DD-MM-YYYY", "Due Date": "DD-MM-YYYY",
                     "Subtotal": "#,##0", "GST 18%": "#,##0", "Grand Total": "#,##0"})
wb.active.title = "Invoices"
write_sheet(wb.create_sheet("Line Items"), items,
            widths=(14, 4, 20, 38, 10, 6, 9, 11),
            formats={"Rate": "#,##0", "Amount": "#,##0"})
wb["Line Items"].auto_filter.ref = wb["Line Items"].dimensions

# Item Lookup sheet: pick an item in B1, formulas do the rest
lk = wb.create_sheet("Item Lookup")
unique_items = sorted({it["Item"] for it in items})
n_items = len(items) + 1
LI = "'Line Items'!"
rng = lambda col: f"{LI}${col}$2:${col}${n_items}"

bold = Font(bold=True)
grey = PatternFill("solid", fgColor="D9D9D9")
yellow = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin")
box = Border(left=thin, right=thin, top=thin, bottom=thin)

lk["A1"] = "Select Item:"
lk["A1"].font = Font(bold=True, size=12)
lk["B1"] = unique_items[0]
lk["B1"].fill = yellow
lk["B1"].font = Font(bold=True, size=12)
lk["B1"].border = box
lk["C1"] = "<- click the cell, then the arrow"

summary = [("Total Qty", f"=SUMIFS({rng('F')},{rng('C')},$B$1)", "#,##0"),
           ("Total Amount", f"=SUMIFS({rng('H')},{rng('C')},$B$1)", "#,##0"),
           ("On invoices", f"=COUNTIFS({rng('C')},$B$1)", "0")]
for i, (label, formula, fmt) in enumerate(summary, start=3):
    lk[f"A{i}"], lk[f"B{i}"] = label, formula
    lk[f"A{i}"].font = bold
    lk[f"B{i}"].number_format = fmt
    lk[f"A{i}"].border = lk[f"B{i}"].border = box

lk["A7"] = "By invoice"
lk["A7"].font = bold
for col, h in zip("ABCD", ("Invoice No", "Client", "Qty", "Amount")):
    lk[f"{col}8"] = h
for r, inv in enumerate(invoices, start=9):
    lk[f"A{r}"], lk[f"B{r}"] = inv["Invoice No"], inv["Client"]
    lk[f"C{r}"] = f"=SUMIFS({rng('F')},{rng('C')},$B$1,{rng('A')},A{r})"
    lk[f"D{r}"] = f"=SUMIFS({rng('H')},{rng('C')},$B$1,{rng('A')},A{r})"

top = 9 + len(invoices) + 2
lk[f"A{top - 1}"] = "All items"
lk[f"A{top - 1}"].font = bold
for col, h in zip("ABC", ("Item", "Total Qty", "Total Amount")):
    lk[f"{col}{top}"] = h
for r, name in enumerate(unique_items, start=top + 1):
    lk[f"A{r}"] = name
    lk[f"B{r}"] = f"=SUMIFS({rng('F')},{rng('C')},A{r})"
    lk[f"C{r}"] = f"=SUMIFS({rng('H')},{rng('C')},A{r})"
last = top + len(unique_items)

for hdr_row, cols in ((8, "ABCD"), (top, "ABC")):
    for col in cols:
        lk[f"{col}{hdr_row}"].font = bold
        lk[f"{col}{hdr_row}"].fill = grey
for row in list(lk[f"A8:D{8 + len(invoices)}"]) + list(lk[f"A{top}:C{last}"]):
    for c in row:
        c.border = box
        if c.column > 2 or (c.column == 2 and c.row > top):
            c.number_format = "#,##0"

# dropdown uses the "All items" list
dv = DataValidation(type="list", formula1=f"=$A${top + 1}:$A${last}", allow_blank=False,
                    showErrorMessage=True, errorTitle="Not an item",
                    error="Please pick an item from the list.")
lk.add_data_validation(dv)
dv.add("B1")

for col, w in zip("ABCD", (20, 24, 12, 13)):
    lk.column_dimensions[col].width = w
wb.move_sheet("Item Lookup", offset=-2)
wb.active = 0

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT}: {len(invoices)} invoices, {len(items)} line items")
