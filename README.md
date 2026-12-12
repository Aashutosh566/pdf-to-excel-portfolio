# PDF to Excel and Lead Lists: Before and After Samples

I turn tables in PDF files into clean, accurate Excel spreadsheets that you can sort, filter, total and import. That includes bank statements, invoices, reports and scanned documents.

I also build and clean lead lists: one row per business, one format throughout, no duplicates, and a source link for every row.

Below are 10 sample jobs. Samples 1–9 show the **original file** next to the **finished Excel file**, and you can download both to compare them yourself. Sample 10 is a list I built from scratch.

> All names, companies, account numbers and figures in samples 1–9 are made up for demonstration. They are not real client data. Sample 10 lists real businesses from public web pages. Emails and phone numbers are hidden in both lead lists.

---

## What you get in every PDF conversion

- **The same data as your PDF:** no missing rows and no columns shifted out of place.
- **Real numbers and dates, not text.** `1,234` becomes a number you can sum, `(5,000)` becomes −5,000, and `05 Oct 2026` becomes a real date.
- **Checked totals:** running balances, subtotals and Qty × Rate are recalculated to confirm the figures match the PDF.
- **Cells to check in yellow:** if any value is uncertain, for example a smudged digit in a scan, the cell is yellow and has a note saying why, so you know exactly what to look at.
- **A ready-to-use layout:** bold, frozen headers, readable column widths, number formats, and one sheet per table.

---

## Samples

| # | Sample | What made it hard |
|---|---|---|
| 1 | [Employee list](#1-employee-list) | Simple grid table, used as the baseline |
| 2 | [Bank statement without borders](#2-bank-statement-without-borders) | No table lines; every row has a blank Debit or Credit |
| 3 | [Multi-page sales report](#3-multi-page-sales-report) | 150 rows over 4 pages, with repeated headers and footers |
| 4 | [Several tables on one page](#4-several-tables-on-one-page) | 3 tables with text between them |
| 5 | [Invoices + item lookup](#5-invoices--item-lookup) | Header fields, multi-line cells, merged cells; adds a dropdown summary |
| 6 | [Accounting-style numbers](#6-accounting-style-numbers) | Negatives in brackets, dashes for zero, percentages |
| 7 | [Scanned employee list (OCR)](#7-scanned-employee-list-ocr) | Image only, no text to copy; tilted and grainy |
| 8 | [Scanned bank statement (OCR)](#8-scanned-bank-statement-ocr) | Scanned and without borders |
| 9 | [Lead list cleaning](#9-lead-list-cleaning) | 100 messy rows with mixed formats and hidden duplicates |
| 10 | [Lead list: gyms in Dwarka, Delhi](#10-lead-list-gyms-in-dwarka-delhi) | Built from scratch, with chain branches kept separate |

---

### 1. Employee list
A single table with grid lines, converted to Excel with the salaries stored as real numbers.

<table><tr><th>Before (PDF)</th><th>After (Excel)</th></tr><tr>
<td><img src="samples/01-employee-list/preview/before.png" width="400"></td>
<td><img src="samples/01-employee-list/preview/after.png" width="400"></td>
</tr></table>

📄 [before.pdf](samples/01-employee-list/before.pdf) · 📊 [after.xlsx](samples/01-employee-list/after.xlsx)

---

### 2. Bank statement without borders
The table has no lines, and each transaction is either a debit or a credit, so one column is always blank. Every value is placed by its position under the headings, so no amount lands in the wrong column.
**Checked:** all 25 running balances add up (previous − debit + credit = balance).

<table><tr><th>Before (PDF)</th><th>After (Excel)</th></tr><tr>
<td><img src="samples/02-bank-statement-no-borders/preview/before.png" width="400"></td>
<td><img src="samples/02-bank-statement-no-borders/preview/after.png" width="400"></td>
</tr></table>

📄 [before.pdf](samples/02-bank-statement-no-borders/before.pdf) · 📊 [after.xlsx](samples/02-bank-statement-no-borders/after.xlsx)

---

### 3. Multi-page sales report
150 orders over 4 pages, merged into one continuous sheet. The repeated header rows and the "Confidential / Page N" footers are removed.
**Checked:** 150 rows, order IDs in sequence with none missing, and Qty × Unit Price = Total on every row. The image shows the first 20 rows.

<table><tr><th>Before (PDF, page 1)</th><th>After (Excel)</th></tr><tr>
<td><img src="samples/03-multipage-sales-report/preview/before.png" width="400"></td>
<td><img src="samples/03-multipage-sales-report/preview/after.png" width="400"></td>
</tr></table>

📄 [before.pdf](samples/03-multipage-sales-report/before.pdf) · 📊 [after.xlsx](samples/03-multipage-sales-report/after.xlsx)

---

### 4. Several tables on one page
Each table goes on its own sheet, named after its caption. The report title, the units ("INR lakhs") and the notes are kept on an info sheet.
**Checked:** each revenue row adds up to its Total column, and each column adds up to the Total row.

<table><tr><th>Before (PDF)</th><th>After (Excel, 3 sheets)</th></tr><tr>
<td><img src="samples/04-multiple-tables-one-page/preview/before.png" width="400"></td>
<td>
<img src="samples/04-multiple-tables-one-page/preview/after-1-revenue.png" width="380"><br><br>
<img src="samples/04-multiple-tables-one-page/preview/after-2-expenses.png" width="320"><br><br>
<img src="samples/04-multiple-tables-one-page/preview/after-3-headcount.png" width="300">
</td></tr></table>

📄 [before.pdf](samples/04-multiple-tables-one-page/before.pdf) · 📊 [after.xlsx](samples/04-multiple-tables-one-page/after.xlsx)

---

### 5. Invoices + item lookup
3 tax invoices become:
- an **Invoices** sheet with one row per invoice;
- a **Line Items** sheet;
- an **Item Lookup** sheet: pick an item from a dropdown to see its total quantity and amount, and the split by invoice.

This handles text-style header fields ("Invoice No: …"), descriptions that wrap onto 2 lines, a merged cell, and a bold total that spills over a cell edge.
**Checked:** Qty × Rate = Amount, the items add up to the Subtotal, GST is exactly 18%, and Subtotal + GST = Grand Total.

<table><tr><th>Before (PDF, 1 of 3 invoices)</th><th>After: Item Lookup (dropdown)</th></tr><tr>
<td><img src="samples/05-invoices-with-item-lookup/preview/before.png" width="420"></td>
<td><img src="samples/05-invoices-with-item-lookup/preview/after-1-item-lookup.png" width="400"></td>
</tr></table>

<table><tr><th>After: Invoices sheet</th></tr><tr>
<td><img src="samples/05-invoices-with-item-lookup/preview/after-2-invoices.png" width="820"></td>
</tr><tr><th>After: Line Items sheet</th></tr><tr>
<td><img src="samples/05-invoices-with-item-lookup/preview/after-3-line-items.png" width="700"></td>
</tr></table>

📄 [before.pdf](samples/05-invoices-with-item-lookup/before.pdf) · 📊 [after.xlsx](samples/05-invoices-with-item-lookup/after.xlsx)

---

### 6. Accounting-style numbers
In the PDF the numbers are text: `(23,064)`, `-` and `-4.6%`. In Excel they are real numbers that still look the same: brackets in red for negatives, a dash for zero, and percentages. A live Annual Total column has been added.
**Checked:** all 84 monthly values and 7 YoY % values convert back to exactly the text printed in the PDF.

<table><tr><th>Before (PDF)</th></tr><tr>
<td><img src="samples/06-accounting-numbers/preview/before.png" width="820"></td>
</tr><tr><th>After (Excel)</th></tr><tr>
<td><img src="samples/06-accounting-numbers/preview/after.png" width="820"></td>
</tr></table>

📄 [before.pdf](samples/06-accounting-numbers/before.pdf) · 📊 [after.xlsx](samples/06-accounting-numbers/after.xlsx)

---

### 7. Scanned employee list (OCR)
The PDF is a scanned image, slightly tilted and grainy, with no text to copy. The page is straightened and cleaned, the table grid is detected, and each cell is read with OCR (text recognition).
**Yellow cells:** OCR is never 100% certain, so values it was unsure of, or that were corrected automatically, are yellow, with a note, and listed on a **Check These** sheet.

<table><tr><th>Before (scanned PDF)</th><th>After (Excel)</th></tr><tr>
<td><img src="samples/07-scanned-employee-list-ocr/preview/before.png" width="400"></td>
<td><img src="samples/07-scanned-employee-list-ocr/preview/after.png" width="400"><br><br>
<b>Check These</b> sheet:<br>
<img src="samples/07-scanned-employee-list-ocr/preview/after-check-these.png" width="400"></td>
</tr></table>

📄 [before.pdf](samples/07-scanned-employee-list-ocr/before.pdf) · 📊 [after.xlsx](samples/07-scanned-employee-list-ocr/after.xlsx)

---

### 8. Scanned bank statement (OCR)
A scanned statement without borders. After OCR, the running balance proves the amounts: if a single digit were misread, the balances would stop adding up and the row would be flagged.
**Checked:** all 25 running balances add up. A few dates and reference numbers are yellow for a quick visual check.

<table><tr><th>Before (scanned PDF)</th><th>After (Excel)</th></tr><tr>
<td><img src="samples/08-scanned-bank-statement-ocr/preview/before.png" width="400"></td>
<td><img src="samples/08-scanned-bank-statement-ocr/preview/after.png" width="400"><br><br>
<b>Check These</b> sheet:<br>
<img src="samples/08-scanned-bank-statement-ocr/preview/after-check-these.png" width="320"></td>
</tr></table>

📄 [before.pdf](samples/08-scanned-bank-statement-ocr/before.pdf) · 📊 [after.xlsx](samples/08-scanned-bank-statement-ocr/after.xlsx)

---

### 9. Lead list cleaning
A messy list of 100 rows becomes 86 clean businesses. Phones, emails, websites, cities and categories are put into one format, and 14 duplicate rows are merged, so no email or website is lost.
**Checked:** compared with the answer key, 601 of 602 cells match. The other one is a phone number that can be read as a mobile or a landline, so it is yellow. The **Merged** sheet shows which rows were joined.
**Hidden here:** the start of each email and the last 5 digits of each phone were hidden after cleaning.

<table><tr><th>Before (first 15 rows)</th></tr><tr>
<td><img src="samples/09-lead-list-cleaning/preview/before.png" width="820"></td>
</tr><tr><th>After (first 15 rows)</th></tr><tr>
<td><img src="samples/09-lead-list-cleaning/preview/after.png" width="820"></td>
</tr><tr><th>Merged sheet</th></tr><tr>
<td><img src="samples/09-lead-list-cleaning/preview/after-merged.png" width="820"></td>
</tr></table>

📊 [before.xlsx](samples/09-lead-list-cleaning/before.xlsx) · 📊 [after.xlsx](samples/09-lead-list-cleaning/after.xlsx)

---

### 10. Lead list: gyms in Dwarka, Delhi
20 real gyms with website, email, phone, address, source and a Google Maps link. 14 come from the gym's own website and 6 from a local directory. Collected in December 2026.
**Yellow cells:** phone numbers found only in the directory, and two gyms listed at the same address. Emails that could not be found are left blank, never guessed.
**Hidden here:** emails and phone numbers are hidden in this public copy.

<table><tr><th>Leads</th></tr><tr>
<td><img src="samples/10-lead-list-gyms-dwarka/preview/leads.png" width="820"></td>
</tr><tr><th>Check These sheet</th></tr><tr>
<td><img src="samples/10-lead-list-gyms-dwarka/preview/check-these.png" width="820"></td>
</tr></table>

📊 [leads.xlsx](samples/10-lead-list-gyms-dwarka/leads.xlsx)

---

## How the work is done
The PDF files were converted with Python:
- `pdfplumber` reads tables from PDFs that contain text;
- Tesseract OCR and OpenCV read scanned documents;
- `openpyxl` builds the Excel files.

The scripts are in [`scripts/`](scripts/). Each PDF goes through the same steps:
1. Inspect the PDF.
2. Extract the data.
3. Convert text to real numbers and dates.
4. Check the totals.
5. Mark anything uncertain in yellow.
6. Format the sheets.

Every Excel file is opened and checked against the PDF before delivery.

Messy lead lists are cleaned with [`clean_leads.py`](scripts/clean_leads.py). It merges a duplicate only when the phone, website or email matches in the same city, keeps branches of a chain separate, and marks anything doubtful in yellow.
