"""Builds Personal_Expense_Tracker.xlsx: sample data, formulas, validation,
conditional formatting and dashboard charts. Run: python scripts/build_tracker.py"""
import random, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.chart import PieChart, BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment

random.seed(7)
F = "Arial"
HDR = PatternFill("solid", fgColor="1F3864")
INPUT = PatternFill("solid", fgColor="FFF2CC")
KPI = PatternFill("solid", fgColor="DDEBF7")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
RS = '"₹"#,##0'

def hdr(ws, row, cols):
    for c, t in enumerate(cols, 1):
        x = ws.cell(row=row, column=c, value=t)
        x.font = Font(name=F, bold=True, color="FFFFFF"); x.fill = HDR
        x.alignment = Alignment(horizontal="center", vertical="center"); x.border = box

wb = Workbook()

# ---------------- Expenses sheet ----------------
ex = wb.active; ex.title = "Expenses"
cats = ["Food", "Travel", "Shopping", "Bills", "Education", "Entertainment", "Others"]
modes = ["UPI", "Cash", "Card"]
items = {
    "Food": [("Hostel mess extra", 120, 250), ("Canteen lunch", 80, 180), ("Swiggy order", 200, 450), ("Groceries", 300, 700), ("Tea & snacks", 40, 100)],
    "Travel": [("Bus pass", 300, 300), ("Auto fare", 60, 150), ("Train to home", 250, 450), ("Petrol", 200, 400)],
    "Shopping": [("T-shirt", 400, 800), ("Shoes", 900, 1500), ("Stationery", 100, 250), ("Amazon order", 300, 900)],
    "Bills": [("Mobile recharge", 299, 299), ("Internet data pack", 199, 199), ("Laundry", 150, 300)],
    "Education": [("Online course", 499, 799), ("Books", 250, 600), ("Printouts", 50, 120)],
    "Entertainment": [("Movie ticket", 180, 300), ("OTT subscription", 149, 149), ("Outing with friends", 250, 600)],
    "Others": [("Gift for friend", 200, 500), ("Medicine", 80, 250), ("Haircut", 100, 150)],
}
weights = {"Food": 10, "Travel": 3, "Shopping": 1, "Bills": 1, "Education": 1, "Entertainment": 2, "Others": 1}
rows = []
for m in (9, 10, 11):
    rows += [(dt.date(2026, m, 1), "Bus pass", "Travel", "UPI", 300),
             (dt.date(2026, m, 3), "Mobile recharge", "Bills", "UPI", 299),
             (dt.date(2026, m, 5), "OTT subscription", "Entertainment", "Card", 149)]
    pool = [c for c in cats for _ in range(weights[c])]
    for _ in range(16):
        c = random.choice(pool)
        it, lo, hi = random.choice(items[c])
        amt = lo if lo == hi else random.randrange(lo, hi + 1, 10)
        rows.append((dt.date(2026, m, random.randint(1, 28)), it, c, random.choice(modes), amt))
    if m == 11:
        rows.append((dt.date(2026, 11, 14), "Shoes", "Shopping", "Card", 1450))
        rows.append((dt.date(2026, 11, 22), "T-shirt", "Shopping", "UPI", 650))
rows.sort(key=lambda r: r[0])

hdr(ex, 1, ["Date", "Month", "Item", "Category", "Payment Mode", "Amount (₹)"])
for i, (d, it, c, md, a) in enumerate(rows, start=2):
    ex.cell(i, 1, d).number_format = "dd-mmm-yyyy"
    ex.cell(i, 2, f'=IF(A{i}="","",TEXT(A{i},"mmm-yyyy"))')
    ex.cell(i, 3, it); ex.cell(i, 4, c); ex.cell(i, 5, md)
    ex.cell(i, 6, a).number_format = RS
    for col in range(1, 7):
        ex.cell(i, col).font = Font(name=F); ex.cell(i, col).border = box
last = len(rows) + 1
tab = Table(displayName="tblExpenses", ref=f"A1:F{last}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ex.add_table(tab)
for col, w in zip("ABCDEF", [14, 12, 24, 16, 15, 14]):
    ex.column_dimensions[col].width = w
ex.freeze_panes = "A2"
dv_cat = DataValidation(type="list", formula1='=Lists!$A$2:$A$8', allow_blank=True,
                        error="Pick a category from the list", errorTitle="Invalid category")
dv_mode = DataValidation(type="list", formula1='"UPI,Cash,Card"', allow_blank=True)
dv_amt = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                        error="Amount must be more than 0", errorTitle="Invalid amount")
for dv in (dv_cat, dv_mode, dv_amt): ex.add_data_validation(dv)
dv_cat.add("D2:D500"); dv_mode.add("E2:E500"); dv_amt.add("F2:F500")
# highlight big single expenses (> ₹800)
ex.conditional_formatting.add(f"F2:F500", CellIsRule(operator="greaterThan", formula=["800"],
    fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(name=F, bold=True, color="9C0006")))
ex["H1"] = "Note: Add new expenses below the last row. Month fills automatically. Amounts above ₹800 are highlighted."
ex["H1"].font = Font(name=F, italic=True, color="595959")

# ---------------- Lists sheet ----------------
ls = wb.create_sheet("Lists")
hdr(ls, 1, ["Category", "Months"])
for i, c in enumerate(cats, 2): ls.cell(i, 1, c).font = Font(name=F)
for i, m in enumerate(["Sep-2026", "Oct-2026", "Nov-2026"], 2): ls.cell(i, 2, m).font = Font(name=F)
ls.column_dimensions["A"].width = 16; ls.column_dimensions["B"].width = 12

# ---------------- Budget sheet ----------------
bd = wb.create_sheet("Budget")
budgets = {"Food": 3000, "Travel": 1200, "Shopping": 1500, "Bills": 700, "Education": 800, "Entertainment": 700, "Others": 400}
bd["A1"] = "Budget vs Actual — for month selected on Dashboard:"; bd["A1"].font = Font(name=F, bold=True, size=12)
bd["E1"] = "=Dashboard!$C$4"; bd["E1"].font = Font(name=F, bold=True, size=12, color="1F3864")
hdr(bd, 3, ["Category", "Monthly Budget (₹)", "Actual Spent (₹)", "Difference (₹)", "% of Budget Used", "Status", "No. of Expenses"])
for i, c in enumerate(cats, 4):
    bd.cell(i, 1, c)
    b = bd.cell(i, 2, budgets[c]); b.fill = INPUT; b.number_format = RS
    bd.cell(i, 3, f'=SUMIFS(Expenses!$F:$F,Expenses!$D:$D,A{i},Expenses!$B:$B,Dashboard!$C$4)').number_format = RS
    bd.cell(i, 4, f"=B{i}-C{i}").number_format = '"₹"#,##0;[Red]-"₹"#,##0'
    bd.cell(i, 5, f"=IFERROR(C{i}/B{i},0)").number_format = "0%"
    bd.cell(i, 6, f'=IF(C{i}>B{i},"Over Budget",IF(C{i}>=0.8*B{i},"Near Limit","Within Budget"))')
    bd.cell(i, 7, f'=COUNTIFS(Expenses!$D:$D,A{i},Expenses!$B:$B,Dashboard!$C$4)')
    for col in range(1, 8):
        bd.cell(i, col).font = Font(name=F); bd.cell(i, col).border = box
t = 4 + len(cats)
bd.cell(t, 1, "TOTAL")
for col, f in ((2, f"=SUM(B4:B{t-1})"), (3, f"=SUM(C4:C{t-1})"), (4, f"=B{t}-C{t}"), (5, f"=IFERROR(C{t}/B{t},0)"), (7, f"=SUM(G4:G{t-1})")):
    bd.cell(t, col, f)
bd.cell(t, 2).number_format = RS; bd.cell(t, 3).number_format = RS
bd.cell(t, 4).number_format = '"₹"#,##0;[Red]-"₹"#,##0'; bd.cell(t, 5).number_format = "0%"
for col in range(1, 8):
    x = bd.cell(t, col); x.font = Font(name=F, bold=True); x.border = box; x.fill = KPI
bd.conditional_formatting.add(f"F4:F{t-1}", FormulaRule(formula=[f'$F4="Over Budget"'],
    fill=PatternFill("solid", fgColor="FFC7CE"), font=Font(name=F, bold=True, color="9C0006")))
bd.conditional_formatting.add(f"F4:F{t-1}", FormulaRule(formula=[f'$F4="Near Limit"'],
    fill=PatternFill("solid", fgColor="FFEB9C"), font=Font(name=F, color="9C5700")))
bd.conditional_formatting.add(f"F4:F{t-1}", FormulaRule(formula=[f'$F4="Within Budget"'],
    fill=PatternFill("solid", fgColor="C6EFCE"), font=Font(name=F, color="006100")))
bd.conditional_formatting.add(f"E4:E{t-1}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1.5, color="5B9BD5"))
bd["A14"] = "Yellow cells = your budget (edit them). Everything else is calculated by formulas."
bd["A14"].font = Font(name=F, italic=True, color="595959")
bd["B4"].comment = Comment("Budget amounts entered by you — change any time.", "Tracker")
for col, w in zip("ABCDEFG", [16, 19, 17, 16, 17, 15, 15]):
    bd.column_dimensions[col].width = w

# ---------------- Dashboard ----------------
db = wb.create_sheet("Dashboard", 0)
db.sheet_view.showGridLines = False
db["B2"] = "PERSONAL EXPENSE TRACKER — DASHBOARD"; db["B2"].font = Font(name=F, bold=True, size=16, color="1F3864")
db["B4"] = "Select Month ▶"; db["B4"].font = Font(name=F, bold=True)
db["C4"] = "Nov-2026"; db["C4"].fill = INPUT; db["C4"].font = Font(name=F, bold=True, size=12); db["C4"].border = box
dv_m = DataValidation(type="list", formula1="=Lists!$B$2:$B$4", allow_blank=False); db.add_data_validation(dv_m); dv_m.add("C4")
db["D4"] = "(change this dropdown — the whole dashboard updates)"; db["D4"].font = Font(name=F, italic=True, color="595959")

kpis = [
    ("Total Spent", "=Budget!C11", RS),
    ("Total Budget", "=Budget!B11", RS),
    ("Remaining", "=Budget!D11", '"₹"#,##0;[Red]-"₹"#,##0'),
    ("Budget Used", "=Budget!E11", "0%"),
    ("Top Category", "=INDEX(Budget!A4:A10,MATCH(MAX(Budget!C4:C10),Budget!C4:C10,0))", "@"),
    ("Biggest Expense", '=_xlfn.MAXIFS(Expenses!F:F,Expenses!B:B,C4)', RS),
    ("No. of Expenses", "=Budget!G11", "0"),
    ("Avg per Expense", "=IFERROR(C7/C13,0)", RS),
    ("Categories Over Budget", '=COUNTIF(Budget!F4:F10,"Over Budget")', "0"),
]
db["B6"] = "Key Numbers"; db["B6"].font = Font(name=F, bold=True, size=12)
for r, (lab, f, nf) in enumerate(kpis, 7):
    a = db.cell(r, 2, lab); a.font = Font(name=F, bold=True); a.fill = KPI; a.border = box
    v = db.cell(r, 3, f); v.number_format = nf; v.font = Font(name=F, bold=True, size=12); v.border = box
    v.alignment = Alignment(horizontal="right")
db.conditional_formatting.add("C9", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, bold=True, color="C00000")))
db.conditional_formatting.add("C15", CellIsRule(operator="greaterThan", formula=["0"],
    fill=PatternFill("solid", fgColor="FFC7CE"), font=Font(name=F, bold=True, color="9C0006")))

# Monthly trend helper
db["B18"] = "Monthly Trend"; db["B18"].font = Font(name=F, bold=True, size=12)
for c, t_ in zip((2, 3), ("Month", "Total Spent (₹)")):
    x = db.cell(19, c, t_); x.font = Font(name=F, bold=True, color="FFFFFF"); x.fill = HDR; x.border = box
for r, m in enumerate(["Sep-2026", "Oct-2026", "Nov-2026"], 20):
    db.cell(r, 2, f"=Lists!B{r-18}").border = box
    v = db.cell(r, 3, f"=SUMIFS(Expenses!F:F,Expenses!B:B,B{r})"); v.number_format = RS; v.border = box
    db.cell(r, 2).font = Font(name=F); v.font = Font(name=F)

# Payment mode helper
db["B24"] = "Payment Mode (selected month)"; db["B24"].font = Font(name=F, bold=True, size=12)
for c, t_ in zip((2, 3), ("Mode", "Amount (₹)")):
    x = db.cell(25, c, t_); x.font = Font(name=F, bold=True, color="FFFFFF"); x.fill = HDR; x.border = box
for r, m in enumerate(modes, 26):
    db.cell(r, 2, m).font = Font(name=F); db.cell(r, 2).border = box
    v = db.cell(r, 3, f"=SUMIFS(Expenses!F:F,Expenses!E:E,B{r},Expenses!B:B,$C$4)"); v.number_format = RS; v.border = box; v.font = Font(name=F)
db.column_dimensions["A"].width = 2; db.column_dimensions["B"].width = 26; db.column_dimensions["C"].width = 16

def tidy(ch):
    ch.roundedCorners = False
    if ch.legend is not None: ch.legend.overlay = False

pie = PieChart(); pie.title = "Spending by Category"
pie.add_data(Reference(bd, min_col=3, min_row=3, max_row=10), titles_from_data=True)
pie.set_categories(Reference(bd, min_col=1, min_row=4, max_row=10))
pie.dataLabels = DataLabelList(); pie.dataLabels.showPercent = True
pie.dataLabels.showVal = False; pie.dataLabels.showSerName = False; pie.dataLabels.showCatName = False; pie.dataLabels.showLegendKey = False
pie.height, pie.width = 8, 12; tidy(pie); db.add_chart(pie, "E6")

bar = BarChart(); bar.type = "col"; bar.title = "Budget vs Actual"
bar.add_data(Reference(bd, min_col=2, max_col=3, min_row=3, max_row=10), titles_from_data=True)
bar.set_categories(Reference(bd, min_col=1, min_row=4, max_row=10))
bar.x_axis.delete = False; bar.y_axis.delete = False; bar.y_axis.numFmt = '"₹"#,##0'
bar.height, bar.width = 8, 16; tidy(bar); db.add_chart(bar, "L6")

line = LineChart(); line.title = "Monthly Spending Trend"
line.add_data(Reference(db, min_col=3, min_row=19, max_row=22), titles_from_data=True)
line.set_categories(Reference(db, min_col=2, min_row=20, max_row=22))
line.x_axis.delete = False; line.y_axis.delete = False; line.legend = None
line.height, line.width = 8, 12; tidy(line); db.add_chart(line, "E23")

pbar = BarChart(); pbar.type = "bar"; pbar.title = "Payment Mode Split"
pbar.add_data(Reference(db, min_col=3, min_row=25, max_row=28), titles_from_data=True)
pbar.set_categories(Reference(db, min_col=2, min_row=26, max_row=28))
pbar.x_axis.delete = False; pbar.y_axis.delete = False; pbar.legend = None
pbar.height, pbar.width = 8, 16; tidy(pbar); db.add_chart(pbar, "L23")

for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.font and c.font.name != F:
                c.font = Font(name=F, bold=c.font.bold, italic=c.font.italic, size=c.font.size, color=c.font.color)

wb.save("Personal_Expense_Tracker.xlsx")
print(len(rows), "rows")
