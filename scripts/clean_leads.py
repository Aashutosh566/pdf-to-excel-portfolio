# Cleans a messy lead list and merges the duplicates (Day 1 + Day 2 in one run).
#   python clean_leads.py leads_messy.xlsx
#   python clean_leads.py leads_messy.xlsx day3\result.xlsx
import difflib
import os
import re
import sys
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

HEADERS = ["Business Name", "Website", "Email", "Phone", "City", "Category", "Source"]

# ---------- settings: change these for each client ----------
BLANKS = {"", "n/a", "na", "-", "none", "null", "nil", "not available"}
CITIES = {
    "Bengaluru": ["bangalore", "banglore", "blr"],
    "Mumbai": ["bombay"],
    "Delhi": ["new delhi", "dilli"],
    "Pune": ["poona"],
    "Hyderabad": ["hyd", "hyderbad"],
    "Chennai": ["madras"],
    "Gurugram": ["gurgaon"],
    "Kolkata": ["calcutta", "kolkatta"],
}
CATEGORIES = {
    "Dental Clinic": ["dentist", "dental", "teeth clinic"],
    "Gym": ["fitness", "fitness centre"],
    "CA Firm": ["ca", "chartered accountant", "accountant"],
    "Cafe": ["café", "coffee shop", "restaurant/cafe"],
    "Salon": ["beauty parlour", "beauty salon"],
    "Real Estate Agency": ["real estate", "real estate agent", "property dealer", "realtor"],
}
STD_CODES = ["124", "11", "20", "22", "33", "40", "44", "80"]


# ---------- Day 1: clean one cell. Each returns (clean value, doubt or None) ----------
def text(v):
    s = " ".join(str(v).split()) if v is not None else ""
    return "" if s.lower() in BLANKS else s


def clean_name(v):
    s = text(v)
    if s.isupper() or s.islower():
        s = " ".join(w.capitalize() for w in s.split())
    return s, None if s else "business name is missing"


def clean_website(v):
    s = text(v).lower()
    if not s:
        return "", None
    domain = re.split(r"[/?#]", re.sub(r"^(https?://)?(www\.)?", "", s))[0]
    if not re.fullmatch(r"[a-z0-9-]+(\.[a-z0-9-]+)+", domain):
        return s, "this doesn't look like a website"
    return f"https://{domain}", None


def clean_email(v):
    s = text(v).lower().replace("mailto:", "").replace("[at]", "@")
    if not s:
        return "", None
    first = re.split(r"[,;\s]+", s.strip())[0]
    if not re.fullmatch(r"[a-z0-9._%+-]+@[a-z0-9-]+(\.[a-z0-9-]+)+", first):
        return s, "this doesn't look like an email"
    return first, None


def clean_phone(v, city):
    s = text(v)
    if not s:
        return "", "phone is missing"
    d = re.sub(r"\D", "", s)
    if len(d) == 12 and d.startswith("91"):
        d = d[2:]
    elif len(d) == 11 and d.startswith("0"):
        d = d[1:]
    if len(d) != 10:
        return s, "wrong number of digits"

    mobile = f"+91 {d[:5]} {d[5:]}"
    std = next((c for c in STD_CODES if d.startswith(c)), None)
    landline = f"+91 {std} {d[len(std):-4]} {d[-4:]}" if std else None

    if d[0] in "12345":
        return (landline, None) if std else (s, "unknown landline code")
    if std == "80" and city == "Bengaluru":
        # 80... can be a Bengaluru landline or a mobile, so look at how it was written
        if re.match(r"^(\+91[\s-]?)?\(?0?80\)?[\s-]", s):
            return landline, None
        if re.match(r"^(\+91[\s-]?|0)?\d{5}[\s-]\d{5}$", s):
            return mobile, None
        return mobile, f"could be a mobile or the landline {landline}"
    return mobile, None


def clean_from_list(v, allowed, what):
    s = text(v)
    if not s:
        return "", f"{what} is missing"
    lookup = {name.lower(): name for name in allowed}
    for name, others in allowed.items():
        lookup.update({o: name for o in others})
    if s.lower() in lookup:
        return lookup[s.lower()], None
    close = difflib.get_close_matches(s.lower(), list(lookup), n=1, cutoff=0.8)
    if close:
        return lookup[close[0]], f"changed from '{s}', please confirm"
    return s, f"'{s}' is not in the client's {what} list"


def clean_row(raw):
    row, doubts = {}, {}
    row["Business Name"], doubts["Business Name"] = clean_name(raw["Business Name"])
    row["Website"], doubts["Website"] = clean_website(raw["Website"])
    row["Email"], doubts["Email"] = clean_email(raw["Email"])
    row["City"], doubts["City"] = clean_from_list(raw["City"], CITIES, "city")
    row["Category"], doubts["Category"] = clean_from_list(raw["Category"], CATEGORIES, "category")
    row["Phone"], doubts["Phone"] = clean_phone(raw["Phone"], row["City"])
    row["Source"] = text(raw["Source"])
    doubts["Source"] = None if row["Source"] else "source is missing"
    return row, {c: d for c, d in doubts.items() if d}


# ---------- Day 2: find and merge duplicates ----------
def plain(name):
    """Name with the spelling noise removed, only used for comparing."""
    s = re.sub(r"\b(pvt|private|ltd|limited|llp)\b\.?", "", name.lower().replace("&", " and "))
    return re.sub(r"[^a-z0-9]", "", s)


def similar(a, b):
    a, b = plain(a), plain(b)
    return a in b or b in a or difflib.SequenceMatcher(None, a, b).ratio() >= 0.85


AREA = re.compile(r"\b(sector|sec|phase|block|pocket|unit|branch)\b[\s.#-]*(?:no\.?\s*)?(\d+[a-z]?|[a-z])\b")
COMMON_PAGES = {"", "contact", "contact-us", "contactus", "about", "about-us", "home", "index.html", "index.php"}


def branch_page(website):
    """'https://brand.com/dwarka/' -> 'brand.com/dwarka'. Empty for a home or contact page."""
    s = re.sub(r"^(https?://)?(www\.)?", "", text(website).lower())
    domain, _, path = re.split(r"[?#]", s)[0].partition("/")
    path = path.strip("/")
    return "" if path in COMMON_PAGES else f"{domain}/{path}"


def areas(name):
    return {("sector" if word == "sec" else word): number for word, number in AREA.findall(name.lower())}


def place_words(a, b):
    """What is left of two names after the part they share: 'Golds Gym Saket' / 'Golds Gym Rohini'."""
    usual = {"and", "the", "pvt", "private", "ltd", "limited", "llp", "co"}
    for name, others in CATEGORIES.items():
        usual.update(w for phrase in [name] + others for w in phrase.lower().split())
    wa, wb = (re.findall(r"[a-z0-9]+", n.lower().replace("'", "")) for n in (a, b))
    k = 0
    while k < min(len(wa), len(wb)) and wa[k] == wb[k]:
        k += 1
    if k == 0:
        return "", ""
    return tuple("".join(w for w in words[k:] if w not in usual) for words in (wa, wb))


def different_branch(a, b, page_a, page_b):
    """'sure' or 'maybe' if two rows are branches of one chain, otherwise None."""
    area_a, area_b = areas(a["Business Name"]), areas(b["Business Name"])
    if any(area_a[w] != area_b[w] for w in area_a.keys() & area_b.keys()):
        return "sure"
    if not a["Phone"] or not b["Phone"] or a["Phone"] == b["Phone"]:
        return None
    if page_a and page_b and page_a != page_b:
        return "maybe"
    left_a, left_b = place_words(a["Business Name"], b["Business Name"])
    if left_a and left_b and difflib.SequenceMatcher(None, left_a, left_b).ratio() < 0.6:
        return "maybe"
    return None


def group_duplicates(rows, pages):
    """Rows belong together if they share a phone, website + city, or email + city,
    unless they are branches of one chain. Returns the groups and what to check."""
    parent = list(range(len(rows)))
    ask = {}

    def find(i):
        while parent[i] != i:
            i = parent[i]
        return i

    shared = defaultdict(list)
    for i, r in enumerate(rows):
        for col in ("Phone", "Website", "Email"):
            if r[col]:
                shared[col, r[col], r["City"]].append(i)

    for (col, _, _), same in shared.items():
        pairs = [(i, j) for n, i in enumerate(same) for j in same[n + 1:]]
        branch = {p: different_branch(rows[p[0]], rows[p[1]], pages[p[0]], pages[p[1]]) for p in pairs}
        chain = any(branch.values())
        for i, j in pairs:
            # in a chain a shared website proves nothing, so the name has to match too
            if not branch[i, j] and (not chain or col == "Phone"
                                     or plain(rows[i]["Business Name"]) == plain(rows[j]["Business Name"])):
                parent[find(j)] = find(i)
            elif branch[i, j] != "sure":
                for k in (i, j):
                    ask[k] = f"same {col.lower()} as another row but looks like a different branch, kept both"

    groups = defaultdict(list)
    for i in range(len(rows)):
        groups[find(i)].append(i)
    return sorted((sorted(g) for g in groups.values()), key=lambda g: g[0]), ask


def best_name(names):
    """Full name without Pvt Ltd: 'Apex Brew Bar' beats 'Apex Brew'."""
    short = [re.sub(r"\s+(pvt|private)?\.?\s*(ltd|limited|llp)\.?$", "", n, flags=re.I) for n in names]
    return max(short, key=lambda n: len(plain(n)))


def merge(copies, doubts):
    def from_own_site(r):
        return bool(r["Website"]) and r["Source"].startswith(r["Website"])

    order = sorted(range(len(copies)), reverse=True,
                   key=lambda i: (sum(bool(v) for v in copies[i].values()), from_own_site(copies[i])))
    main = order[0]
    row, notes = dict(copies[main]), dict(doubts[main])
    for i in order[1:]:
        for col in HEADERS:
            if not row[col] and copies[i][col]:
                row[col] = copies[i][col]
                notes.pop(col, None)
                if col in doubts[i]:
                    notes[col] = doubts[i][col]

    for col in ("Phone", "Email", "Website", "Category"):
        others = {c[col] for c in copies if c[col]} - {row[col]}
        if others:
            notes[col] = "another copy had: " + ", ".join(sorted(others))

    names = [copies[i]["Business Name"] for i in order if copies[i]["Business Name"]]
    if names:
        row["Business Name"] = best_name(names)
        if not all(similar(row["Business Name"], n) for n in names):
            notes["Business Name"] = "merged, but the names are very different: " + " / ".join(sorted(set(names)))
        elif any(plain(n) not in plain(row["Business Name"])
                 or ("&" in n) != ("&" in row["Business Name"]) and plain(n) == plain(row["Business Name"])
                 for n in names):
            notes["Business Name"] = "spelled differently in the copies: " + " / ".join(sorted(set(names)))
    return row, notes


def flag_lookalikes(rows, notes):
    """Looks related but not proven: never merge, ask a human."""
    by_phone = defaultdict(list)
    for i, r in enumerate(rows):
        if r["Phone"]:
            by_phone[r["Phone"]].append(i)
    for same in by_phone.values():
        for i in same if len(same) > 1 else []:
            others = ", ".join(str(j + 2) for j in same if j != i)
            notes[i]["Phone"] = f"same phone as row {others} but a different city, kept both"

    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            a, b = rows[i], rows[j]
            if a["City"] == b["City"] and a["Category"] == b["Category"] \
                    and a["Business Name"] and b["Business Name"] \
                    and similar(a["Business Name"], b["Business Name"]) \
                    and different_branch(a, b, "", "") != "sure":
                for me, other in ((i, j), (j, i)):
                    msg = f"similar to row {other + 2} ({rows[other]['Business Name']}), kept both"
                    old = notes[me].get("Business Name")
                    notes[me]["Business Name"] = f"{old}; {msg}" if old else msg


# ---------- write the Excel file ----------
def write(path, rows, notes, merged_log):
    bold, grey = Font(bold=True), PatternFill("solid", fgColor="D9D9D9")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    wb = Workbook()
    ws = wb.active
    ws.title = "Leads"
    ws.append(HEADERS)
    for r in rows:
        ws.append([r[h] or None for h in HEADERS])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    check = wb.create_sheet("Check These")
    check.append(["Row", "Business", "Column", "Value", "Why"])
    for n, (r, note) in enumerate(zip(rows, notes), start=2):
        for col, why in note.items():
            cell = ws.cell(row=n, column=HEADERS.index(col) + 1)
            cell.fill = yellow
            cell.comment = Comment(why, "clean_leads")
            check.append([n, r["Business Name"], col, r[col], why])

    log = wb.create_sheet("Merged")
    log.append(["Kept as row", "Original row"] + HEADERS)
    for line in merged_log:
        log.append(line)

    for sheet, widths in ((ws, (28, 34, 36, 18, 12, 20, 60)), (check, (6, 28, 16, 34, 70)),
                          (log, (12, 12, 28, 34, 36, 18, 12, 20, 60))):
        for c in sheet[1]:
            c.font, c.fill = bold, grey
        for k, w in enumerate(widths):
            sheet.column_dimensions[chr(65 + k)].width = w
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)


def main():
    if len(sys.argv) < 2:
        sys.exit("Usage: python clean_leads.py messy_file.xlsx [result.xlsx]")
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(src)[0] + "_cleaned.xlsx"
    if os.path.abspath(src) == os.path.abspath(out):
        sys.exit("The result can't overwrite the original file.")

    ws = load_workbook(src, data_only=True).worksheets[0]
    header = [c.value for c in ws[1]][:7]
    if header != HEADERS:
        sys.exit(f"Header row should be {HEADERS}\nFound {header}")

    cleaned, doubts, source_row, pages = [], [], [], []
    cells_changed = 0
    for n, values in enumerate(ws.iter_rows(min_row=2, max_col=7, values_only=True), start=2):
        if not any(text(v) for v in values):
            continue
        row, d = clean_row(dict(zip(HEADERS, values)))
        cells_changed += sum(("" if v is None else v) != row[h] for h, v in zip(HEADERS, values))
        cleaned.append(row)
        doubts.append(d)
        source_row.append(n)
        pages.append(branch_page(values[1]))

    rows, notes, log = [], [], []
    groups, ask = group_duplicates(cleaned, pages)
    sites = defaultdict(set)
    for i, page in enumerate(pages):
        sites[cleaned[i]["Website"]].add(page)
    for g in groups:
        row, note = merge([cleaned[i] for i in g], [doubts[i] for i in g])
        # a chain has one page per branch, so keep that page instead of the home page
        page = next((pages[i] for i in g if pages[i]), "")
        if page and len(sites[row["Website"]] - {""}) > 1:
            row["Website"] = "https://" + page
        for i in g:
            if i in ask:
                note.setdefault("Business Name", ask[i])
        rows.append(row)
        notes.append(note)
        if len(g) > 1:
            for i in g:
                log.append([len(rows) + 1, source_row[i]] + [cleaned[i][h] for h in HEADERS])
    flag_lookalikes(rows, notes)

    write(out, rows, notes, log)
    print(f"Rows in:            {len(cleaned)}")
    print(f"Cells fixed:        {cells_changed}")
    print(f"Duplicates merged:  {len(cleaned) - len(rows)}")
    print(f"Businesses out:     {len(rows)}")
    print(f"Yellow cells:       {sum(len(n) for n in notes)}  (see the 'Check These' sheet)")
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
