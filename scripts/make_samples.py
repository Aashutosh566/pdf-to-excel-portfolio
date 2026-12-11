# Builds the made-up sample PDFs into ./sample_pdfs
import os
import random
from datetime import date, timedelta

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle, PageBreak)

random.seed(42)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_pdfs")
os.makedirs(OUT, exist_ok=True)
ss = getSampleStyleSheet()

GRID = TableStyle([
    ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
])


def doc(name, pagesize=A4):
    return SimpleDocTemplate(os.path.join(OUT, name), pagesize=pagesize,
                             leftMargin=15 * mm, rightMargin=15 * mm,
                             topMargin=15 * mm, bottomMargin=15 * mm)


def level1():
    rows = [["ID", "Name", "Department", "City", "Salary"]]
    names = ["Aarav Shah", "Priya Nair", "Rohan Gupta", "Sneha Iyer", "Vikram Rao",
             "Ananya Das", "Karan Mehta", "Isha Verma", "Arjun Pillai", "Meera Joshi",
             "Rahul Singh", "Divya Kapoor", "Nikhil Jain", "Pooja Reddy", "Sanjay Kumar"]
    depts = ["Sales", "HR", "IT", "Finance", "Marketing"]
    cities = ["Mumbai", "Delhi", "Bengaluru", "Pune", "Chennai", "Kolkata"]
    for i, n in enumerate(names, 1):
        rows.append([f"E{i:03}", n, random.choice(depts), random.choice(cities),
                     f"{random.randrange(30000, 120000, 500):,}"])
    t = Table(rows)
    t.setStyle(GRID)
    doc("level1_basic_employee_list.pdf").build(
        [Paragraph("Employee List", ss["Title"]), t])


def level2():
    rows = [["Date", "Description", "Ref No", "Debit", "Credit", "Balance"]]
    bal = 50000.0
    d = date(2026, 11, 1)
    descs = ["UPI/Swiggy", "NEFT/Salary", "ATM Withdrawal", "UPI/Amazon",
             "IMPS/Rent", "POS/Big Bazaar", "Interest Credit", "UPI/Zomato",
             "Electricity Bill", "Mobile Recharge"]
    for _ in range(25):
        d += timedelta(days=random.randint(0, 2))
        desc = random.choice(descs)
        amt = round(random.uniform(100, 8000), 2)
        if desc in ("NEFT/Salary", "Interest Credit"):
            amt = 65000.00 if desc == "NEFT/Salary" else round(random.uniform(50, 300), 2)
            bal += amt
            dr, cr = "", f"{amt:,.2f}"
        else:
            bal -= amt
            dr, cr = f"{amt:,.2f}", ""
        rows.append([d.strftime("%d-%m-%Y"), desc, str(random.randint(100000, 999999)),
                     dr, cr, f"{bal:,.2f}"])
    t = Table(rows)
    t.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("LINEBELOW", (0, 0), (-1, 0), 1, colors.black),
        ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
    ]))
    story = [Paragraph("Sample Bank Ltd. - Account Statement", ss["Title"]),
             Paragraph("Account No: XXXX-XXXX-4821 &nbsp;&nbsp; Period: 01-Nov-2026 to 30-Nov-2026",
                       ss["Normal"]),
             Spacer(1, 8 * mm), t]
    doc("level2_borderless_bank_statement.pdf").build(story)


def level3():
    rows = [["Order ID", "Date", "Region", "Product", "Qty", "Unit Price", "Total"]]
    products = {"Laptop": 55000, "Mouse": 600, "Keyboard": 1500, "Monitor": 12000,
                "Headphones": 2500, "Webcam": 3200, "Printer": 9000}
    regions = ["North", "South", "East", "West"]
    d = date(2026, 1, 1)
    for i in range(1, 151):
        p = random.choice(list(products))
        q = random.randint(1, 20)
        d += timedelta(days=random.randint(0, 2))
        rows.append([f"ORD-{1000 + i}", d.isoformat(), random.choice(regions), p, q,
                     f"{products[p]:,}", f"{products[p] * q:,}"])
    t = Table(rows, repeatRows=1)
    t.setStyle(GRID)

    def footer(c, d_):
        c.setFont("Helvetica", 8)
        c.drawString(15 * mm, 8 * mm, "Confidential - ABC Traders Pvt Ltd")
        c.drawRightString(A4[0] - 15 * mm, 8 * mm, f"Page {d_.page}")

    doc("level3_multipage_sales_report.pdf").build(
        [Paragraph("Annual Sales Report 2026", ss["Title"]), t],
        onFirstPage=footer, onLaterPages=footer)


def level4():
    story = [Paragraph("Quarterly Financial Summary - FY 2026", ss["Title"]),
             Paragraph("This report summarises revenue, expenses and headcount for the "
                       "four quarters. Figures are in INR lakhs.", ss["Normal"]),
             Spacer(1, 6 * mm),
             Paragraph("Table 1: Revenue by Segment", ss["Heading3"])]
    segs = ["Retail", "Wholesale", "Online", "Exports"]
    rev = [["Segment", "Q1", "Q2", "Q3", "Q4", "Total"]]
    for s in segs:
        q = [random.randint(80, 400) for _ in range(4)]
        rev.append([s, *q, sum(q)])
    rev.append(["Total", *[sum(r[i] for r in rev[1:]) for i in range(1, 6)]])
    t1 = Table(rev); t1.setStyle(GRID)
    story += [t1, Spacer(1, 6 * mm),
              Paragraph("Table 2: Operating Expenses", ss["Heading3"])]
    exp = [["Expense Head", "Q1", "Q2", "Q3", "Q4"]]
    for e in ["Salaries", "Rent", "Marketing", "Logistics", "Utilities", "Misc"]:
        exp.append([e, *[random.randint(10, 150) for _ in range(4)]])
    t2 = Table(exp); t2.setStyle(GRID)
    story += [t2, Spacer(1, 6 * mm),
              Paragraph("Notes: Marketing spend increased in Q3 due to the festive "
                        "campaign. Logistics costs include one-time warehouse shifting.",
                        ss["Normal"]),
              Spacer(1, 6 * mm),
              Paragraph("Table 3: Headcount by Location", ss["Heading3"])]
    hc = [["Location", "Permanent", "Contract", "Interns"]]
    for loc in ["Mumbai HQ", "Delhi", "Bengaluru", "Chennai"]:
        hc.append([loc, random.randint(20, 200), random.randint(5, 60), random.randint(0, 15)])
    t3 = Table(hc); t3.setStyle(GRID)
    story.append(t3)
    doc("level4_multiple_tables_financial.pdf").build(story)


def level5():
    cell = ss["BodyText"]; cell.fontSize = 8; cell.leading = 10
    clients = [("Sunrise Hotels Pvt Ltd", "27AABCS1234F1Z5", "Andheri East, Mumbai 400069"),
               ("GreenLeaf Organics", "29AAGCG5678K1Z2", "Indiranagar, Bengaluru 560038"),
               ("Metro Logistics LLP", "07AAMFM9012L1Z9", "Okhla Phase II, New Delhi 110020")]
    items = [("Website redesign", "Responsive design, 8 pages, including CMS setup and training"),
             ("SEO package", "On-page SEO for 20 keywords\nMonthly report"),
             ("Logo design", "3 concepts, 2 revisions"),
             ("Hosting (12 months)", "Cloud VPS 4GB RAM, SSL included"),
             ("Data entry", "PDF to Excel conversion of 500 pages")]
    story = []
    for n, (cname, gst, addr) in enumerate(clients, 1):
        inv_date = date(2026, 10, 5 * n)
        story += [Paragraph("TAX INVOICE", ss["Title"]),
                  Table([["Invoice No:", f"INV/2026/{100 + n}", "Invoice Date:", inv_date.strftime("%d %b %Y")],
                         ["Bill To:", cname, "Due Date:", (inv_date + timedelta(days=15)).strftime("%d %b %Y")],
                         ["Address:", addr, "Client GSTIN:", gst]],
                        colWidths=[25 * mm, 70 * mm, 28 * mm, 50 * mm]),
                  Spacer(1, 6 * mm)]
        rows = [["#", "Item", "Description", "HSN/SAC", "Qty", "Rate", "Amount"]]
        sub = 0
        for i, (it, ds) in enumerate(random.sample(items, random.randint(3, 5)), 1):
            q = random.randint(1, 5); r = random.choice([1500, 5000, 12000, 25000])
            sub += q * r
            rows.append([i, Paragraph(it, cell), Paragraph(ds.replace("\n", "<br/>"), cell),
                         "998314", q, f"{r:,}", f"{q * r:,}"])
        gst_amt = round(sub * 0.18)
        k = len(rows)
        rows += [["", "", "", "", "", "Subtotal", f"{sub:,}"],
                 ["", "", "", "", "", "GST 18%", f"{gst_amt:,}"],
                 ["Amount in words: (see total)", "", "", "", "", "Grand Total", f"{sub + gst_amt:,}"]]
        t = Table(rows, colWidths=[8 * mm, 32 * mm, 62 * mm, 18 * mm, 10 * mm, 20 * mm, 25 * mm])
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, k - 1), 0.5, colors.black),
            ("BOX", (5, k), (-1, -1), 0.5, colors.black),
            ("INNERGRID", (5, k), (-1, -1), 0.5, colors.black),
            ("SPAN", (0, k + 2), (4, k + 2)),  # merged cell
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTNAME", (5, -1), (-1, -1), "Helvetica-Bold"),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ]))
        story += [t, Spacer(1, 10 * mm),
                  Paragraph("Bank: Sample Bank | A/c: 001234567890 | IFSC: SMPL0001234", ss["Normal"]),
                  PageBreak()]
    doc("level5_messy_invoices.pdf").build(story[:-1])


def level6():
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    rows = [["Store", *months, "YoY %"]]
    for s in ["Store A", "Store B", "Store C", "Store D", "Store E", "Store F", "Store G"]:
        vals = []
        for _ in months:
            v = random.randint(-50000, 400000)
            if random.random() < 0.08:
                vals.append("-")
            elif v < 0:
                vals.append(f"({abs(v):,})")
            else:
                vals.append(f"{v:,}")
        rows.append([s, *vals, f"{random.uniform(-15, 30):.1f}%"])
    t = Table(rows); t.setStyle(GRID)
    t.setStyle(TableStyle([("FONTSIZE", (0, 0), (-1, -1), 7)]))
    doc("level6_wide_numbers_as_text.pdf", landscape(A4)).build(
        [Paragraph("Monthly Net Profit by Store (INR) - negatives in brackets", ss["Title"]), t])


for f in (level1, level2, level3, level4, level5, level6):
    f()
    print("made", f.__name__)
