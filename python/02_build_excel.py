"""
Step 2 - Build the Excel analysis workbook (excel/Retail_Sales_Analysis.xlsx).

Every summary number is a live formula (SUMIFS / COUNTIFS / INDEX-MATCH) on the cleaned
data, so changing the discount cap on the Discount_Analysis sheet updates the result.

Run from the project root (after step 1):  python python/02_build_excel.py
"""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
CLEAN = ROOT / "data" / "clean"
OUT = ROOT / "excel" / "Retail_Sales_Analysis.xlsx"

orders = pd.read_csv(CLEAN / "orders_clean.csv", parse_dates=["Order Date", "Ship Date"],
                     dtype={"Postal Code": str})
returns = pd.read_csv(CLEAN / "returns.csv")
people = pd.read_csv(CLEAN / "people.csv")
log = pd.read_csv(CLEAN / "cleaning_log.csv")

FONT = "Arial"
H_FILL = PatternFill("solid", fgColor="1F3864")
H_FONT = Font(name=FONT, bold=True, color="FFFFFF")
B_FONT = Font(name=FONT)
BOLD = Font(name=FONT, bold=True)
TITLE = Font(name=FONT, bold=True, size=14)
NOTE = Font(name=FONT, italic=True, color="666666", size=9)
INPUT = PatternFill("solid", fgColor="FFFF00")
BLUE_TXT = Font(name=FONT, color="0000FF", bold=True)
THIN = Border(bottom=Side(style="thin", color="BFBFBF"))
USD, PCT, INT = '$#,##0;($#,##0);"-"', '0.0%;-0.0%;"-"', '#,##0'

wb = Workbook()

# ---------------------------------------------------------------- Orders_Clean ----
ws = wb.active
ws.title = "Orders_Clean"
base_cols = ["Row ID", "Order ID", "Order Date", "Ship Date", "Ship Mode", "Customer ID", "Customer Name",
             "Segment", "Country", "City", "State", "Postal Code", "Region", "Product ID", "Category",
             "Sub-Category", "Product Name", "Sales", "Quantity", "Discount", "Profit"]
calc_cols = ["Margin", "Discount Band", "Returned", "Order Year", "Regional Manager"]
ws.append(base_cols + calc_cols)
N = len(orders)
LAST = N + 1
for i, row in enumerate(orders[base_cols].itertuples(index=False), start=2):
    ws.append(list(row) + [
        f"=IF(R{i}=0,0,U{i}/R{i})",
        f'=IF(T{i}>Discount_Analysis!$C$4,"Above cap","At or below cap")',
        f'=IF(ISNUMBER(MATCH(B{i},Returns!$B:$B,0)),"Yes","No")',
        f"=YEAR(C{i})",
        f"=INDEX(People!$A:$A,MATCH(M{i},People!$B:$B,0))",
    ])
for c in range(1, ws.max_column + 1):
    ws.cell(1, c).font = H_FONT
    ws.cell(1, c).fill = H_FILL
widths = {"A": 8, "B": 16, "C": 12, "D": 12, "E": 14, "F": 11, "G": 20, "H": 12, "I": 13, "J": 16,
          "K": 14, "L": 11, "M": 9, "N": 17, "O": 15, "P": 13, "Q": 40, "R": 11, "S": 9, "T": 9,
          "U": 11, "V": 9, "W": 16, "X": 9, "Y": 10, "Z": 18}
for col, w in widths.items():
    ws.column_dimensions[col].width = w
for row in ws.iter_rows(min_row=2, max_row=LAST):
    for cell in row:
        cell.font = B_FONT
    row[2].number_format = row[3].number_format = "yyyy-mm-dd"
    row[11].number_format = "@"
    row[17].number_format = row[20].number_format = '#,##0.00'
    row[19].number_format = row[21].number_format = "0%"
tbl = Table(displayName="tblOrders", ref=f"A1:Z{LAST}")
tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
ws.add_table(tbl)
ws.freeze_panes = "C2"

R = lambda col: f"Orders_Clean!${col}$2:${col}${LAST}"   # absolute range on the data sheet
SALES, PROFIT, DISC, REGION, CAT, SUB, SEG, YEAR, LINES = (R("R"), R("U"), R("T"), R("M"), R("O"),
                                                           R("P"), R("H"), R("Y"), R("A"))

# ---------------------------------------------------------------- Returns / People -
for name, df in [("Returns", returns), ("People", people)]:
    s = wb.create_sheet(name)
    s.append(list(df.columns))
    for r in df.itertuples(index=False):
        s.append(list(r))
    for c in s[1]:
        c.font, c.fill = H_FONT, H_FILL
    for col in range(1, s.max_column + 1):
        s.column_dimensions[get_column_letter(col)].width = 20

# ---------------------------------------------------------------- helpers ---------
def header(s, r, c, labels):
    for j, lab in enumerate(labels):
        cell = s.cell(r, c + j, lab)
        cell.font, cell.fill = H_FONT, H_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)


def pivot_block(s, top, title, key_range, keys, label):
    """Pivot-style summary: Sales, Profit, Margin, Lines, Share of sales for each key."""
    s.cell(top, 2, title).font = BOLD
    header(s, top + 1, 2, [label, "Sales", "Profit", "Margin", "Order lines", "% of sales"])
    first = top + 2
    for i, k in enumerate(keys):
        r = first + i
        s.cell(r, 2, k).font = B_FONT
        s.cell(r, 3, f"=SUMIFS({SALES},{key_range},$B{r})").number_format = USD
        s.cell(r, 4, f"=SUMIFS({PROFIT},{key_range},$B{r})").number_format = USD
        s.cell(r, 5, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = PCT
        s.cell(r, 6, f"=COUNTIFS({key_range},$B{r})").number_format = INT
        s.cell(r, 7, f"=C{r}/SUM($C${first}:$C${first + len(keys) - 1})").number_format = PCT
    t = first + len(keys)
    s.cell(t, 2, "Total").font = BOLD
    for col, fmt in [(3, USD), (4, USD), (6, INT)]:
        L = get_column_letter(col)
        c = s.cell(t, col, f"=SUM({L}{first}:{L}{t - 1})")
        c.number_format, c.font = fmt, BOLD
    c = s.cell(t, 5, f"=IF(C{t}=0,0,D{t}/C{t})")
    c.number_format, c.font = PCT, BOLD
    for col in range(2, 8):
        s.cell(t, col).border = Border(top=Side(style="thin"))
    s.conditional_formatting.add(f"D{first}:E{t - 1}",
                                 CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))
    return t + 2


# ---------------------------------------------------------------- Summary ----------
sm = wb.create_sheet("Summary", 0)
sm["B2"] = "Retail Sales Performance - Pivot Summaries"
sm["B2"].font = TITLE
sm["B3"] = "Sample - Superstore (Tableau), US retail order lines 2014-2017. All figures are formulas on Orders_Clean."
sm["B3"].font = NOTE
sm.column_dimensions["A"].width = 2
sm.column_dimensions["B"].width = 22
for col in "CDEFG":
    sm.column_dimensions[col].width = 14

# headline KPIs
header(sm, 5, 2, ["KPI", "Value"])
kpis = [("Total sales", f"=SUM({SALES})", USD), ("Total profit", f"=SUM({PROFIT})", USD),
        ("Profit margin", "=C7/C6", PCT), ("Order lines", f"=COUNT({LINES})", INT),
        ("Orders", f"=SUMPRODUCT(1/COUNTIF({R('B')},{R('B')}))", INT),
        ("Avg discount", f"=AVERAGE({DISC})", PCT)]
for i, (lab, f, fmt) in enumerate(kpis):
    sm.cell(6 + i, 2, lab).font = B_FONT
    c = sm.cell(6 + i, 3, f)
    c.number_format, c.font = fmt, BOLD

row = 14
row = pivot_block(sm, row, "By region", REGION, ["Central", "East", "South", "West"], "Region")
row = pivot_block(sm, row, "By category", CAT, ["Furniture", "Office Supplies", "Technology"], "Category")
row = pivot_block(sm, row, "By segment", SEG, ["Consumer", "Corporate", "Home Office"], "Segment")

# By year with YoY growth and running total
sm.cell(row, 2, "By year (YoY growth and running total)").font = BOLD
header(sm, row + 1, 2, ["Year", "Sales", "Profit", "Margin", "Sales YoY", "Running sales"])
years = sorted(orders["Order Year"].unique())
y0 = row + 2
for i, y in enumerate(years):
    r = y0 + i
    sm.cell(r, 2, int(y)).number_format = "0"
    sm.cell(r, 3, f"=SUMIFS({SALES},{YEAR},$B{r})").number_format = USD
    sm.cell(r, 4, f"=SUMIFS({PROFIT},{YEAR},$B{r})").number_format = USD
    sm.cell(r, 5, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = PCT
    sm.cell(r, 6, "" if i == 0 else f"=C{r}/C{r - 1}-1").number_format = PCT
    sm.cell(r, 7, f"=SUM($C${y0}:C{r})").number_format = USD
for r in sm.iter_rows(min_row=5, max_row=sm.max_row, min_col=2, max_col=7):
    for c in r:
        if c.font != BOLD and not c.fill.fgColor.rgb == H_FILL.fgColor.rgb:
            c.font = B_FONT

# ---------------------------------------------------------------- Discount_Analysis -
da = wb.create_sheet("Discount_Analysis", 1)
da.column_dimensions["A"].width = 2
da.column_dimensions["B"].width = 26
for col in "CDEFGHI":
    da.column_dimensions[col].width = 15
da["B2"] = "Discount Analysis - where the losses come from"
da["B2"].font = TITLE
da["B4"] = "Discount cap (input)"
da["B4"].font = BOLD
da["C4"] = 0.2
da["C4"].number_format, da["C4"].fill, da["C4"].font = "0%", INPUT, BLUE_TXT
da["D4"] = "Yellow cell = input. Change it and every table below recalculates."
da["D4"].font = NOTE

# A. Above vs at/below the cap
da["B6"] = "A. Order lines above vs at/below the cap"
da["B6"].font = BOLD
header(da, 7, 2, ["Discount band", "Sales", "Profit", "Margin", "Order lines", "Losses (negative-profit lines)", "% of all losses"])
for r, (lab, op) in zip((8, 9), [("At or below cap", '"<="'), ("Above cap", '">"')]):
    da.cell(r, 2, lab).font = B_FONT
    da.cell(r, 3, f"=SUMIFS({SALES},{DISC},{op}&$C$4)").number_format = USD
    da.cell(r, 4, f"=SUMIFS({PROFIT},{DISC},{op}&$C$4)").number_format = USD
    da.cell(r, 5, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = PCT
    da.cell(r, 6, f"=COUNTIFS({DISC},{op}&$C$4)").number_format = INT
    da.cell(r, 7, f'=SUMIFS({PROFIT},{DISC},{op}&$C$4,{PROFIT},"<0")').number_format = USD
    da.cell(r, 8, f"=IF(SUM($G$8:$G$9)=0,0,G{r}/SUM($G$8:$G$9))").number_format = PCT
da["B10"] = "Total"
da["B10"].font = BOLD
for col, fmt in [("C", USD), ("D", USD), ("F", INT), ("G", USD)]:
    da[f"{col}10"] = f"=SUM({col}8:{col}9)"
    da[f"{col}10"].number_format, da[f"{col}10"].font = fmt, BOLD
da["E10"] = "=IF(C10=0,0,D10/C10)"
da["E10"].number_format, da["E10"].font = PCT, BOLD

# B. Margin by discount level
da["B13"] = "B. Margin by discount level"
da["B13"].font = BOLD
header(da, 14, 2, ["Discount", "Sales", "Profit", "Margin", "Order lines"])
levels = sorted(orders.Discount.unique())
b0 = 15
for i, d in enumerate(levels):
    r = b0 + i
    da.cell(r, 2, float(d)).number_format = "0%"
    da.cell(r, 3, f"=SUMIFS({SALES},{DISC},$B{r})").number_format = USD
    da.cell(r, 4, f"=SUMIFS({PROFIT},{DISC},$B{r})").number_format = USD
    da.cell(r, 5, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = PCT
    da.cell(r, 6, f"=COUNTIFS({DISC},$B{r})").number_format = INT
b_end = b0 + len(levels) - 1
da.conditional_formatting.add(f"D{b0}:E{b_end}", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))

# C. Sub-category: where the cap matters
c_top = b_end + 3
da.cell(c_top, 2, "C. Sub-categories: total profit and profit on lines above the cap").font = BOLD
header(da, c_top + 1, 2, ["Sub-category", "Sales", "Profit", "Margin", "Profit on lines above cap", "Loss-making?"])
subs = (orders.groupby("Sub-Category").Profit.sum().sort_values().index.tolist())
c0 = c_top + 2
for i, s_ in enumerate(subs):
    r = c0 + i
    da.cell(r, 2, s_).font = B_FONT
    da.cell(r, 3, f"=SUMIFS({SALES},{SUB},$B{r})").number_format = USD
    da.cell(r, 4, f"=SUMIFS({PROFIT},{SUB},$B{r})").number_format = USD
    da.cell(r, 5, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = PCT
    da.cell(r, 6, f'=SUMIFS({PROFIT},{SUB},$B{r},{DISC},">"&$C$4)').number_format = USD
    da.cell(r, 7, f'=IF(D{r}<0,"Yes","No")')
c_end = c0 + len(subs) - 1
da.conditional_formatting.add(f"D{c0}:F{c_end}", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))
da.conditional_formatting.add(f"G{c0}:G{c_end}", CellIsRule(operator="equal", formula=['"Yes"'],
                              fill=PatternFill("solid", fgColor="FCE4D6"), font=Font(color="C00000", bold=True)))

# D. Recommendation what-if
w = c_end + 3
da.cell(w, 2, "D. What-if: cap discounts on the loss-making sub-categories").font = BOLD
rows = [
    ("Loss-making sub-categories", f'=COUNTIF(G{c0}:G{c_end},"Yes")', "0"),
    ("Profit lost on their lines above the cap", f'=SUMIFS(F{c0}:F{c_end},G{c0}:G{c_end},"Yes")', USD),
    ("Estimated profit gain from the cap", f"=-C{w + 2}", USD),
    ("Current total profit", "=Summary!C7", USD),
    ("Gain as % of current profit", f"=IF(C{w + 4}=0,0,C{w + 3}/C{w + 4})", PCT),
]
for i, (lab, f, fmt) in enumerate(rows):
    da.cell(w + 1 + i, 2, lab).font = B_FONT
    c = da.cell(w + 1 + i, 3, f)
    c.number_format, c.font = fmt, BOLD
da.cell(w + 6, 2, "Assumption: with the cap, those order lines at least break even (profit 0 instead of a loss). "
                  "Lost volume from customers who wanted the deeper discount is not modelled.").font = NOTE

# Charts
ch = BarChart()
ch.type, ch.title, ch.style = "col", "Margin by discount level", 10
ch.y_axis.title, ch.x_axis.title = "Margin", "Discount"
ch.y_axis.numFmt = "0%"
ch.add_data(Reference(da, min_col=5, min_row=14, max_row=b_end), titles_from_data=True)
ch.set_categories(Reference(da, min_col=2, min_row=b0, max_row=b_end))
ch.legend = None
ch2 = BarChart()
ch2.type, ch2.title, ch2.style = "bar", "Profit by sub-category", 10
ch2.x_axis.title = None
ch2.add_data(Reference(da, min_col=4, min_row=c_top + 1, max_row=c_end), titles_from_data=True)
ch2.set_categories(Reference(da, min_col=2, min_row=c0, max_row=c_end))
ch2.legend = None
for c in (ch, ch2):
    c.roundedCorners = False
    c.x_axis.delete = False
    c.y_axis.delete = False
    c.title.overlay = False
    c.width, c.height = 16, 8
ch2.height = 11
da.add_chart(ch, "J6")
da.add_chart(ch2, f"J{c_top}")
da.freeze_panes = "A5"

# ---------------------------------------------------------------- Cleaning_Log + README
cl = wb.create_sheet("Cleaning_Log")
cl.column_dimensions["B"].width = 55
cl.column_dimensions["C"].width = 10
cl["B2"] = "Data cleaning log"
cl["B2"].font = TITLE
header(cl, 4, 2, ["Check", "Rows"])
for i, r in enumerate(log.itertuples(index=False)):
    cl.cell(5 + i, 2, r.Check).font = B_FONT
    cl.cell(5 + i, 3, int(r.Rows)).number_format = INT
notes = ["Combined 3 sheets: Orders + Returns (flag on every line of a returned order) + People (regional manager).",
         "Postal codes were stored as numbers, so New England / New Jersey codes lost their leading zero (6824 -> 06824).",
         "Duplicate = identical on every column except the Row ID counter (Row IDs 3406 and 3407).",
         "Product IDs with 2 names: kept the most frequent name so Product ID is a unique key."]
for i, n in enumerate(notes):
    cl.cell(13 + i, 2, n).font = NOTE

rd = wb.create_sheet("README", 0)
rd.column_dimensions["B"].width = 110
lines = [("Retail Sales Performance Analysis", TITLE),
         ("Data: Sample - Superstore (Tableau sample dataset), 9,994 US order lines, 2014-2017.", B_FONT),
         ("", B_FONT),
         ("Sheets", BOLD),
         ("Summary - KPIs and pivot summaries by region, category, segment and year (SUMIFS formulas).", B_FONT),
         ("Discount_Analysis - margin by discount, share of losses, sub-category losses, and the discount-cap what-if.", B_FONT),
         ("Orders_Clean - cleaned order lines (Excel table tblOrders) with formula columns: Margin, Discount Band, Returned, Order Year, Regional Manager.", B_FONT),
         ("Returns, People - lookup sheets. Cleaning_Log - what was fixed and how many rows.", B_FONT),
         ("", B_FONT),
         ("How to use", BOLD),
         ("Change the yellow discount-cap cell on Discount_Analysis (C4). All tables and the what-if update.", B_FONT),
         ("To add a real PivotTable: click any cell in Orders_Clean > Insert > PivotTable > New sheet.", B_FONT)]
for i, (t, f) in enumerate(lines):
    rd.cell(2 + i, 2, t).font = f

wb.active = 0
OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print("Saved", OUT)
