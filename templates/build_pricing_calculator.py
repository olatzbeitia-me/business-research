#!/usr/bin/env python3
"""Build the Reseller Pricing Calculator workbook (xlsx).

Companion to the Reseller Profit & Inventory Tracker. Works out what to list an
item at to hit a target profit after platform fees, postage and packaging — and,
in reverse, the profit/margin/ROI you'd get from any given price.

Google-Sheets-ready: open the .xlsx in Google Sheets (File -> Save as Google
Sheets) and every formula, dropdown and colour carries over.
"""
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                   "Reseller_Pricing_Calculator.xlsx")

# palette (matches the tracker)
DARK = "1F2937"; ACCENT = "B85C38"; LIGHT = "F5F3EE"; CALC = "EFE9E1"
INPUT_F = "FFFFFF"; RED_F = "FFC7CE"; RED_T = "9C0006"; GREEN_F = "C6EFCE"; GREEN_T = "006100"

title_font = Font(bold=True, size=16, color=DARK)
big = Font(bold=True, size=20, color=ACCENT)
sub = Font(italic=True, size=10, color="6B6B6B")
hdr_font = Font(bold=True, color="FFFFFF", size=11)
hdr_fill = PatternFill("solid", fgColor=DARK)
accent_fill = PatternFill("solid", fgColor=ACCENT)
calc_fill = PatternFill("solid", fgColor=CALC)
input_fill = PatternFill("solid", fgColor=INPUT_F)
bold = Font(bold=True)
thin = Side(style="thin", color="D0CcC4")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
GBP = u'£#,##0.00'; PCT = '0.0%'

wb = openpyxl.Workbook()

# ============================================================ SETTINGS (first, so lookups resolve)
ws_set = wb.active
ws_set.title = "Settings"
ws_set["A1"] = "Settings — set your current platform fees"; ws_set["A1"].font = title_font
ws_set["A2"] = ("Many UK platforms now charge private sellers 0% (Vinted, eBay private sales, "
                "Depop). Check today's rates and change the numbers below — the calculator uses them.")
ws_set["A2"].font = sub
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
for col, w in {"A": 46, "B": 22, "C": 10, "D": 12}.items():
    ws_set.column_dimensions[col].width = w

# ============================================================ PRICING CALCULATOR
ws = wb.create_sheet("Pricing Calculator")
ws.sheet_view.showGridLines = False
ws["A1"] = "Reseller Pricing Calculator"; ws["A1"].font = big
ws["A2"] = "Type in the white cells. The shaded cells calculate automatically."; ws["A2"].font = sub

def label(cell, text, fmt=None, bold_=False):
    ws[cell] = text
    if bold_:
        ws[cell].font = bold

def input_cell(cell, value, fmt=GBP):
    ws[cell] = value
    ws[cell].fill = input_fill
    ws[cell].border = box
    ws[cell].number_format = fmt

def calc_cell(cell, formula, fmt=GBP, strong=False):
    ws[cell] = formula
    ws[cell].fill = calc_fill
    ws[cell].border = box
    ws[cell].number_format = fmt
    if strong:
        ws[cell].font = bold

FEE = "Settings!$B$5:$D$10"

# ---- shared item costs ----
ws["A4"] = "YOUR COSTS FOR THIS ITEM"; ws["A4"].font = hdr_font; ws["A4"].fill = hdr_fill
ws["B4"].fill = hdr_fill
label("A5", "Item cost (what you paid) £")
input_cell("B5", 5)
label("A6", "Postage you pay £ (0 if the buyer pays)")
input_cell("B6", 0)
label("A7", "Packaging £")
input_cell("B7", 0.50)
label("A8", "Platform")
ws["B8"] = "Vinted"; ws["B8"].fill = input_fill; ws["B8"].border = box
dv = DataValidation(type="list", formula1="Settings!$B$5:$B$10", allow_blank=False)
ws.add_data_validation(dv); dv.add("B8")
label("A9", "→ Fee % for that platform")
calc_cell("B9", f"=IFERROR(VLOOKUP(B8,{FEE},2,FALSE),0)", PCT)
label("A10", "→ Fixed fee £")
calc_cell("B10", f"=IFERROR(VLOOKUP(B8,{FEE},3,FALSE),0)", GBP)

# ---- Section A: target profit -> price ----
ws["A12"] = 'A.  "I WANT TO MAKE £X ON THIS"'; ws["A12"].font = hdr_font; ws["A12"].fill = accent_fill
ws["B12"].fill = accent_fill
label("A13", "Target profit £")
input_cell("B13", 10)
label("A14", "RECOMMENDED LISTING PRICE £", bold_=True)
# L = (T + fixed + cost + pack + postage) / (1 - fee%)
calc_cell("B14", "=IFERROR((B13+B10+B5+B6+B7)/(1-B9),0)", GBP, strong=True)
ws["B14"].font = Font(bold=True, size=12, color=ACCENT)
label("A15", "Suggested tidy price (…​.99) £")
calc_cell("B15", "=IFERROR(ROUNDUP(B14,0)-0.01,0)", GBP)
label("A16", "Platform fee at that price £")
calc_cell("B16", "=ROUND(B14*B9+B10,2)")
label("A17", "Your profit £ (check = target)")
calc_cell("B17", "=ROUND(B14-B16-B5-B6-B7,2)")
label("A18", "Margin % (profit ÷ price)")
calc_cell("B18", "=IFERROR(B17/B14,0)", PCT)
label("A19", "ROI % (profit ÷ your outlay)")
calc_cell("B19", "=IFERROR(B17/(B5+B6+B7),0)", PCT)

# ---- Section B: price -> profit ----
ws["A21"] = 'B.  "IF I LIST AT THIS PRICE…"'; ws["A21"].font = hdr_font; ws["A21"].fill = accent_fill
ws["B21"].fill = accent_fill
label("A22", "Listing price £")
input_cell("B22", 30)
label("A23", "Platform fee £")
calc_cell("B23", "=ROUND(B22*B9+B10,2)")
label("A24", "Your profit £", bold_=True)
calc_cell("B24", "=ROUND(B22-B23-B5-B6-B7,2)", GBP, strong=True)
label("A25", "Margin %")
calc_cell("B25", "=IFERROR(B24/B22,0)", PCT)
label("A26", "ROI %")
calc_cell("B26", "=IFERROR(B24/(B5+B6+B7),0)", PCT)
# red if the price loses money
ws.conditional_formatting.add("B24", CellIsRule(operator="lessThan", formula=["0"],
    fill=PatternFill("solid", fgColor=RED_F), font=Font(bold=True, color=RED_T)))
ws.conditional_formatting.add("B24", CellIsRule(operator="greaterThanOrEqual", formula=["0"],
    fill=PatternFill("solid", fgColor=GREEN_F), font=Font(bold=True, color=GREEN_T)))

# ---- quick reference table ----
ws["D4"] = "QUICK REFERENCE — price to hit each profit"; ws["D4"].font = hdr_font; ws["D4"].fill = hdr_fill
for c in ("E4", "F4"):
    ws[c].fill = hdr_fill
ws["D5"] = "Target profit £"; ws["E5"] = "List at £"; ws["F5"] = "Tidy £"
for c in ("D5", "E5", "F5"):
    ws[c].font = bold; ws[c].border = box
for i, t in enumerate([5, 10, 15, 20, 25, 30, 40, 50]):
    r = 6 + i
    ws[f"D{r}"] = t; ws[f"D{r}"].number_format = GBP; ws[f"D{r}"].border = box
    ws[f"E{r}"] = f"=IFERROR((D{r}+$B$10+$B$5+$B$6+$B$7)/(1-$B$9),0)"
    ws[f"E{r}"].number_format = GBP; ws[f"E{r}"].border = box; ws[f"E{r}"].fill = calc_fill
    ws[f"F{r}"] = f"=IFERROR(ROUNDUP(E{r},0)-0.01,0)"
    ws[f"F{r}"].number_format = GBP; ws[f"F{r}"].border = box; ws[f"F{r}"].fill = calc_fill
ws["D15"] = "Uses the costs + platform you set on the left."; ws["D15"].font = sub

for col, w in {"A": 34, "B": 14, "C": 3, "D": 16, "E": 12, "F": 12}.items():
    ws.column_dimensions[col].width = w

# ============================================================ START HERE
wsh = wb.create_sheet("Start Here", 0)
wsh.sheet_view.showGridLines = False
wsh["A1"] = "Reseller Pricing Calculator"; wsh["A1"].font = big
wsh["A2"] = "Know your real profit before you list — the companion to your Profit & Inventory Tracker."
wsh["A2"].font = sub
lines = [
    "HOW TO USE IT",
    "1.  Open 'Settings' and set your current platform fees (many UK platforms are 0% for private sellers).",
    "2.  On 'Pricing Calculator', fill in the white cells: item cost, postage you pay, packaging, and the platform.",
    "3.  Section A: type the profit you want to make → it tells you the price to list at (and a tidy .99 price).",
    "4.  Section B: type any price → it shows the profit, margin and ROI you'd actually get (green = profit, red = loss).",
    "5.  The quick-reference table shows the price for several profit targets at once.",
    "",
    "GOOD TO KNOW",
    "•  Only type in the white cells; the shaded cells calculate themselves.",
    "•  'Postage you pay' is usually £0 on Vinted (the buyer pays) — set it to what it actually costs you.",
    "•  Pair this with the Reseller Profit & Inventory Tracker for the full picture.",
    "•  General guidance, not financial advice.",
]
for i, t in enumerate(lines):
    r = 4 + i
    wsh[f"A{r}"] = t
    if t in ("HOW TO USE IT", "GOOD TO KNOW"):
        wsh[f"A{r}"].font = Font(bold=True, size=12, color=DARK)
wsh.column_dimensions["A"].width = 108

wb.save(OUT)
print("saved", OUT)
wb2 = openpyxl.load_workbook(OUT)
print("sheets:", wb2.sheetnames)
print("B14 (recommended price formula):", wb2["Pricing Calculator"]["B14"].value)
