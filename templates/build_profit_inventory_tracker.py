#!/usr/bin/env python3
"""Build the Reseller Profit & Inventory Tracker workbook (xlsx).

For Vinted / eBay / Depop sellers — one row per item, auto profit/ROI/days-to-sell,
a dashboard, a mileage & expenses log and a tax summary. Google-Sheets-ready.
Run with: python3.13 templates/build_profit_inventory_tracker.py  (needs openpyxl)
"""
import os
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                   "Reseller_Profit_Inventory_Tracker.xlsx")
NROWS = 300  # data rows on the Inventory sheet (2 .. NROWS+1)

# ---- palette ----
DARK = "1F2937"; ACCENT = "B85C38"; LIGHT = "F5F3EE"; CALC = "EFE9E1"
GREEN_F = "C6EFCE"; GREEN_T = "006100"
AMBER_F = "FFEB9C"; AMBER_T = "9C6500"
GREY_F = "D9D9D9"; GREY_T = "3F3F3F"
RED_F = "FFC7CE"; RED_T = "9C0006"

hdr_font = Font(bold=True, color="FFFFFF", size=11)
hdr_fill = PatternFill("solid", fgColor=DARK)
calc_fill = PatternFill("solid", fgColor=CALC)
title_font = Font(bold=True, size=16, color=DARK)
sub_font = Font(italic=True, size=10, color="6B6B6B")
bold = Font(bold=True)
thin = Side(style="thin", color="D0CcC4")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
GBP = u'£#,##0.00'; PCT = '0.0%'; DATE = 'dd/mm/yyyy'

wb = openpyxl.Workbook()

# =====================================================================  SETTINGS
ws_set = wb.active
ws_set.title = "Settings"
ws_set["A1"] = "Settings — edit these to match YOUR business"
ws_set["A1"].font = title_font
ws_set["A2"] = ("Set your current platform fees below. Many UK platforms now charge private "
                "sellers 0% (Vinted, eBay private sales, Depop) — check today's rates and adjust.")
ws_set["A2"].font = sub_font

ws_set["B4"] = "Platform"; ws_set["C4"] = "Fee %"; ws_set["D4"] = "Fixed fee £"
for c in ("B4", "C4", "D4"):
    ws_set[c].font = hdr_font; ws_set[c].fill = hdr_fill
fees = [("Vinted", 0.0, 0.0), ("eBay", 0.0, 0.0), ("Depop", 0.0, 0.0),
        ("Facebook Marketplace", 0.0, 0.0), ("Etsy", 0.065, 0.0), ("Other", 0.0, 0.0)]
for i, (p, pct, fix) in enumerate(fees):
    r = 5 + i
    ws_set[f"B{r}"] = p
    ws_set[f"C{r}"] = pct; ws_set[f"C{r}"].number_format = PCT
    ws_set[f"D{r}"] = fix; ws_set[f"D{r}"].number_format = GBP
# fee table range = B5:D10

ws_set["F4"] = "Status list"; ws_set["G4"] = "Category list"; ws_set["H4"] = "Bought-from list"
for c in ("F4", "G4", "H4"):
    ws_set[c].font = hdr_font; ws_set[c].fill = hdr_fill
status = ["In stock", "Listed", "Sold", "Returned"]
cats = ["Womenswear", "Menswear", "Kidswear", "Shoes", "Bags & accessories",
        "Homeware", "Books & media", "Toys & games", "Electronics", "Jewellery", "Other"]
sources = ["Charity shop", "Car boot sale", "Wholesale / bulk lot", "Retail clearance",
           "Online marketplace", "Own wardrobe", "Other"]
for i, v in enumerate(status):  ws_set[f"F{5+i}"] = v
for i, v in enumerate(cats):    ws_set[f"G{5+i}"] = v
for i, v in enumerate(sources): ws_set[f"H{5+i}"] = v

for col, w in {"A": 42, "B": 22, "C": 10, "D": 12, "E": 3,
               "F": 16, "G": 20, "H": 22}.items():
    ws_set.column_dimensions[col].width = w

# =====================================================================  INVENTORY & SALES
ws = wb.create_sheet("Inventory & Sales")
headers = ["Item ID", "Item / description", "Category", "Brand", "Bought from",
           "Date bought", "Cost price £", "Platform", "Date listed", "Listed price £",
           "Status", "Date sold", "Sale price £", "Shipping income £", "Platform fee £",
           "Postage cost £", "Packaging £", "Other costs £", "Net profit £", "ROI %",
           "Days to sell", "Sale month"]
calc_cols = {"A", "O", "S", "T", "U", "V"}
for i, h in enumerate(headers):
    col = get_column_letter(i + 1)
    cell = ws[f"{col}1"]
    cell.value = h
    cell.font = hdr_font
    cell.fill = PatternFill("solid", fgColor=(ACCENT if col in calc_cols else DARK))
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
ws.row_dimensions[1].height = 30
ws.freeze_panes = "C2"

widths = {"A": 7, "B": 30, "C": 16, "D": 14, "E": 18, "F": 12, "G": 11, "H": 16,
          "I": 12, "J": 12, "K": 11, "L": 11, "M": 11, "N": 13, "O": 12, "P": 12,
          "Q": 11, "R": 11, "S": 12, "T": 9, "U": 11, "V": 12}
for col, w in widths.items():
    ws.column_dimensions[col].width = w

def fill_row(r):
    ws[f"A{r}"] = f'=IF(B{r}="","",ROW()-1)'
    ws[f"O{r}"] = (f'=IF(K{r}="Sold",IFERROR(ROUND(M{r}*VLOOKUP(H{r},Settings!$B$5:$D$10,2,FALSE)'
                   f'+VLOOKUP(H{r},Settings!$B$5:$D$10,3,FALSE),2),0),0)')
    ws[f"S{r}"] = f'=IF(K{r}="Sold",(M{r}+N{r})-(G{r}+O{r}+P{r}+Q{r}+R{r}),"")'
    ws[f"T{r}"] = f'=IF(AND(K{r}="Sold",G{r}>0),S{r}/G{r},"")'
    ws[f"U{r}"] = f'=IF(AND(K{r}="Sold",F{r}<>"",L{r}<>""),L{r}-F{r},"")'
    ws[f"V{r}"] = f'=IF(L{r}<>"",TEXT(L{r},"mmm yyyy"),"")'

examples = [
    ("Zara wool-blend coat", "Womenswear", "Zara", "Charity shop", "2026-09-05", 6,
     "Vinted", "2026-09-06", 45, "Sold", "2026-09-20", 38, 0, 0, 0.50, 0),
    ("Nike tech fleece hoodie", "Menswear", "Nike", "Car boot sale", "2026-09-10", 3,
     "eBay", "2026-09-11", 28, "Sold", "2026-09-18", 24, 3.49, 3.09, 0.40, 0),
]
def d(s): return datetime.date.fromisoformat(s)
for i, ex in enumerate(examples):
    r = 2 + i
    (desc, cat, brand, src, dbuy, cost, plat, dlist, listp, stat, dsold, sale,
     shipinc, postc, pack, other) = ex
    ws[f"B{r}"] = desc; ws[f"C{r}"] = cat; ws[f"D{r}"] = brand; ws[f"E{r}"] = src
    ws[f"F{r}"] = d(dbuy); ws[f"G{r}"] = cost; ws[f"H{r}"] = plat
    ws[f"I{r}"] = d(dlist); ws[f"J{r}"] = listp; ws[f"K{r}"] = stat
    ws[f"L{r}"] = d(dsold); ws[f"M{r}"] = sale; ws[f"N{r}"] = shipinc
    ws[f"P{r}"] = postc; ws[f"Q{r}"] = pack; ws[f"R{r}"] = other
    fill_row(r)
for r in range(2 + len(examples), NROWS + 2):
    fill_row(r)

for r in range(2, NROWS + 2):
    for col in ("G", "J", "M", "N", "O", "P", "Q", "R", "S"):
        ws[f"{col}{r}"].number_format = GBP
    for col in ("F", "I", "L"):
        ws[f"{col}{r}"].number_format = DATE
    ws[f"T{r}"].number_format = PCT
    ws[f"U{r}"].number_format = "0"
    for col in ("A", "O", "S", "T", "U", "V"):
        ws[f"{col}{r}"].fill = calc_fill

dvs = [
    ("Settings!$G$5:$G$15", f"C2:C{NROWS+1}"),
    ("Settings!$H$5:$H$11", f"E2:E{NROWS+1}"),
    ("Settings!$B$5:$B$10", f"H2:H{NROWS+1}"),
    ("Settings!$F$5:$F$8",  f"K2:K{NROWS+1}"),
]
for f1, rng in dvs:
    dv = DataValidation(type="list", formula1=f1, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)

cf_rng = f"K2:K{NROWS+1}"
ws.conditional_formatting.add(cf_rng, FormulaRule(formula=['$K2="Sold"'],
    fill=PatternFill("solid", fgColor=GREEN_F), font=Font(color=GREEN_T)))
ws.conditional_formatting.add(cf_rng, FormulaRule(formula=['$K2="Listed"'],
    fill=PatternFill("solid", fgColor=AMBER_F), font=Font(color=AMBER_T)))
ws.conditional_formatting.add(cf_rng, FormulaRule(formula=['$K2="In stock"'],
    fill=PatternFill("solid", fgColor=GREY_F), font=Font(color=GREY_T)))
ws.conditional_formatting.add(cf_rng, FormulaRule(formula=['$K2="Returned"'],
    fill=PatternFill("solid", fgColor=RED_F), font=Font(color=RED_T)))
ws.conditional_formatting.add(f"T2:T{NROWS+1}",
    CellIsRule(operator="lessThan", formula=["0"],
               fill=PatternFill("solid", fgColor=RED_F), font=Font(color=RED_T)))

INV = "'Inventory & Sales'"

# =====================================================================  DASHBOARD
wd = wb.create_sheet("Dashboard")
wd["A1"] = "Dashboard"; wd["A1"].font = title_font
wd["A2"] = "Everything here updates automatically from the Inventory & Sales tab."
wd["A2"].font = sub_font
kpis = [
    ("Total NET PROFIT £", f"=SUM({INV}!S:S)", GBP),
    ("Total sales income £", f'=SUMIFS({INV}!M:M,{INV}!K:K,"Sold")+SUMIFS({INV}!N:N,{INV}!K:K,"Sold")', GBP),
    ("Cost of goods sold £", f'=SUMIFS({INV}!G:G,{INV}!K:K,"Sold")', GBP),
    ("Total fees paid £", f'=SUMIFS({INV}!O:O,{INV}!K:K,"Sold")', GBP),
    ("Postage + packaging £", f'=SUMIFS({INV}!P:P,{INV}!K:K,"Sold")+SUMIFS({INV}!Q:Q,{INV}!K:K,"Sold")', GBP),
    ("Items sold", f'=COUNTIF({INV}!K:K,"Sold")', "0"),
    ("Items in stock / listed", f'=COUNTIF({INV}!K:K,"In stock")+COUNTIF({INV}!K:K,"Listed")', "0"),
    ("Stock value at cost £", f'=SUMIFS({INV}!G:G,{INV}!K:K,"In stock")+SUMIFS({INV}!G:G,{INV}!K:K,"Listed")', GBP),
    ("Avg £ profit per sale", f'=IFERROR(SUM({INV}!S:S)/COUNTIF({INV}!K:K,"Sold"),0)', GBP),
    ("Avg days to sell", f"=IFERROR(AVERAGE({INV}!U:U),0)", "0.0"),
]
wd["A4"] = "KEY NUMBERS"; wd["A4"].font = hdr_font; wd["A4"].fill = hdr_fill
wd["B4"].fill = hdr_fill
for i, (label, formula, fmt) in enumerate(kpis):
    r = 5 + i
    wd[f"A{r}"] = label
    wd[f"B{r}"] = formula; wd[f"B{r}"].number_format = fmt; wd[f"B{r}"].font = bold
    wd[f"A{r}"].border = border; wd[f"B{r}"].border = border

wd["D4"] = "PROFIT BY CATEGORY"; wd["E4"] = "£"; wd["F4"] = "sold"
for c in ("D4", "E4", "F4"):
    wd[c].font = hdr_font; wd[c].fill = hdr_fill
for i, cat in enumerate(cats):
    r = 5 + i
    wd[f"D{r}"] = cat
    wd[f"E{r}"] = f'=SUMIF({INV}!C:C,D{r},{INV}!S:S)'; wd[f"E{r}"].number_format = GBP
    wd[f"F{r}"] = f'=COUNTIFS({INV}!C:C,D{r},{INV}!K:K,"Sold")'

wd["H4"] = "PROFIT BY MONTH"; wd["I4"] = "£"
for c in ("H4", "I4"):
    wd[c].font = hdr_font; wd[c].fill = hdr_fill
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
yr = datetime.date.today().year
for i, m in enumerate(months):
    r = 5 + i
    wd[f"H{r}"] = f"{m} {yr}"
    wd[f"I{r}"] = f'=SUMIF({INV}!V:V,H{r},{INV}!S:S)'; wd[f"I{r}"].number_format = GBP

for col, w in {"A": 24, "B": 14, "C": 3, "D": 20, "E": 12, "F": 7,
               "G": 3, "H": 12, "I": 12}.items():
    wd.column_dimensions[col].width = w

# =====================================================================  MILEAGE & EXPENSES
wm = wb.create_sheet("Mileage & Expenses")
wm["A1"] = "Mileage & Expenses (UK tax helper)"; wm["A1"].font = title_font
wm["A2"] = ("Sourcing trips and running costs are usually allowable expenses. HMRC simplified "
            "mileage = 45p/mile for the first 10,000 business miles. Keep this honest and complete.")
wm["A2"].font = sub_font
wm["A4"] = "MILEAGE LOG"; wm["A4"].font = hdr_font; wm["A4"].fill = hdr_fill
mh = ["Date", "Journey (from → to)", "Purpose", "Miles", "Rate £/mile", "Amount £"]
for i, h in enumerate(mh):
    c = wm[f"{get_column_letter(1+i)}5"]; c.value = h; c.font = hdr_font; c.fill = hdr_fill
for r in range(6, 56):
    wm[f"D{r}"].number_format = "0.0"
    wm[f"E{r}"] = 0.45; wm[f"E{r}"].number_format = GBP
    wm[f"F{r}"] = f'=IF(D{r}="","",ROUND(D{r}*E{r},2))'; wm[f"F{r}"].number_format = GBP
    wm[f"A{r}"].number_format = DATE
wm["E56"] = "Mileage total £"; wm["E56"].font = bold
wm["F56"] = "=SUM(F6:F55)"; wm["F56"].number_format = GBP; wm["F56"].font = bold
wm["A59"] = "OTHER EXPENSES"; wm["A59"].font = hdr_font; wm["A59"].fill = hdr_fill
eh = ["Date", "Expense", "Category", "Amount £"]
for i, h in enumerate(eh):
    c = wm[f"{get_column_letter(1+i)}60"]; c.value = h; c.font = hdr_font; c.fill = hdr_fill
for r in range(61, 91):
    wm[f"A{r}"].number_format = DATE
    wm[f"D{r}"].number_format = GBP
wm["C91"] = "Expenses total £"; wm["C91"].font = bold
wm["D91"] = "=SUM(D61:D90)"; wm["D91"].number_format = GBP; wm["D91"].font = bold
for col, w in {"A": 13, "B": 30, "C": 18, "D": 12, "E": 13, "F": 12}.items():
    wm.column_dimensions[col].width = w

MIL = "'Mileage & Expenses'"
DASH = "Dashboard"

# =====================================================================  TAX SUMMARY
wt = wb.create_sheet("Tax Summary")
wt["A1"] = "Tax Summary"; wt["A1"].font = title_font
wt["A2"] = ("A rough picture for Self-Assessment. The first £1,000 of sales income is covered by "
            "HMRC's trading allowance. This is general guidance, not tax advice.")
wt["A2"].font = sub_font
rows = [
    ("Total sales income £", f"={DASH}!B6"),
    ("Net profit from sales £", f"={DASH}!B5"),
    ("Mileage claim £", f"={MIL}!F56"),
    ("Other expenses £", f"={MIL}!D91"),
    ("Estimated taxable profit £", "=B6-B7-B8"),
]
wt["A4"] = "FIGURE"; wt["B4"] = "£"
for c in ("A4", "B4"):
    wt[c].font = hdr_font; wt[c].fill = hdr_fill
for i, (label, formula) in enumerate(rows):
    r = 5 + i
    wt[f"A{r}"] = label; wt[f"B{r}"] = formula
    wt[f"B{r}"].number_format = GBP; wt[f"B{r}"].font = bold
    wt[f"A{r}"].border = border; wt[f"B{r}"].border = border
wt["A11"] = "Over £1,000 sales income? → register for Self-Assessment at gov.uk."
wt["A11"].font = sub_font
for col, w in {"A": 30, "B": 14}.items():
    wt.column_dimensions[col].width = w

# =====================================================================  START HERE
wsh = wb.create_sheet("Start Here", 0)
wsh["A1"] = "Reseller Profit & Inventory Tracker"; wsh["A1"].font = Font(bold=True, size=20, color=ACCENT)
wsh["A2"] = "For Vinted, eBay & Depop sellers — know your real profit on every item."
wsh["A2"].font = sub_font
steps = [
    "HOW TO USE IT",
    "1.  Open the 'Settings' tab and set your current platform fees (many UK platforms are now 0% for private sellers).",
    "2.  On 'Inventory & Sales', add a row each time you BUY an item to resell (white cells only).",
    "3.  When it sells, fill in the Status (choose 'Sold'), the date sold and the sale price.",
    "4.  The shaded columns (profit, ROI, days to sell) calculate themselves — don't type in them.",
    "5.  Watch the 'Dashboard' tab for your totals, best categories and monthly profit.",
    "6.  Log sourcing trips on 'Mileage & Expenses' — it feeds the 'Tax Summary' tab.",
    "",
    "GOOD TO KNOW",
    "•  Rows 2 and 3 on 'Inventory & Sales' are worked examples — delete them before you start.",
    "•  Only type in the white cells. The shaded (calculated) cells update automatically.",
    "•  UK tax: your first £1,000 of sales income is tax-free (trading allowance). Above that, register for Self-Assessment.",
    "•  This workbook is general guidance, not tax or financial advice.",
]
for i, line in enumerate(steps):
    r = 4 + i
    wsh[f"A{r}"] = line
    if line in ("HOW TO USE IT", "GOOD TO KNOW"):
        wsh[f"A{r}"].font = Font(bold=True, size=12, color=DARK)
wsh.column_dimensions["A"].width = 110

wb.save(OUT)
print("saved", OUT)
wb2 = openpyxl.load_workbook(OUT)
print("sheets:", wb2.sheetnames)
print("S20:", wb2["Inventory & Sales"]["S20"].value)
print("Dashboard B5:", wb2["Dashboard"]["B5"].value)
