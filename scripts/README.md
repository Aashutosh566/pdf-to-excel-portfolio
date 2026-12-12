# Scripts

These are the Python scripts that produced the samples.

| Script | Sample |
|---|---|
| `level1_to_excel.py` | 1. Employee list |
| `level2_to_excel.py` | 2. Bank statement without borders |
| `level3_multipage_sales_report_to_excel.py` | 3. Multi-page sales report |
| `level4_multiple_tables_financial_to_excel.py` | 4. Several tables on one page |
| `level5_messy_invoices_to_excel.py` | 5. Invoices + item lookup |
| `level6_wide_numbers_as_text_to_excel.py` | 6. Accounting-style numbers |
| `scan1_employee_list_to_excel.py` | 7. Scanned employee list (OCR) |
| `scan2_bank_statement_to_excel.py` | 8. Scanned bank statement (OCR) |
| `clean_leads.py` | 9. Lead list cleaning |
| `ocr_helpers.py` | Shared OCR steps: render, straighten, find the grid, read cells |
| `make_samples.py`, `make_scanned_samples.py` | Generate the made-up sample PDFs |

Requirements:
- `pip install pdfplumber camelot-py openpyxl pypdfium2 pytesseract reportlab`
- [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki), needed only for the scanned samples.

`clean_leads.py` runs on its own: `python clean_leads.py before.xlsx after.xlsx`. The client's cities and categories are set at the top of the file.

The other scripts expect the layout they were written in: PDFs in `sample_pdfs/` and results written to `output/`. Run `make_samples.py` and then `make_scanned_samples.py` first, then each conversion script.
