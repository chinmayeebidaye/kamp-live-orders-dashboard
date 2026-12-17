"""
Script and Dashboard by Chinmayee Bidaye
Kamp live stream: clean the orders CSV, then build an Excel dashboard.
GMV = qty × price − discount (sales after discounts)

Usage:   python clean_and_build.py orders.csv [output_folder] [--csv]
Needs:   pip install pandas openpyxl

Output:  ONE workbook, kamp_dashboard.xlsx, with these sheets:
  Dashboard           KPIs, GMV by product, top 3, GMV by 10-min block (net / before / lost), charts
  Cancellation_Review which products get cancelled most (orders, rate, value), chart
  Discount Review     discounted orders and discount $ by product, level and 10-min block, charts
  GMV_by_10min        net GMV, orders, lost to cancel / refund per 10-min block
  GMV_by_Product      net GMV, units, lost, discount and share per product
  Discounted_Orders   every order that got a discount, with amount, % and status
  Data                clean completed orders, with date, time, time_hhmm, hour, block_10min, gmv
  Cancelled_Refunded  the cancelled + refunded orders, kept separate
  Removed_Other       test / duplicate / null rows, each with the reason
Add --csv if you also want the same tables as separate CSV files.
"""
import sys, os
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import DataBarRule
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties

WRITE_CSV = "--csv" in sys.argv
args = [a for a in sys.argv[1:] if not a.startswith("--")]
src = args[0] if len(args) > 0 else "kamp-live-orders-sample.csv"
out = args[1] if len(args) > 1 else "."
os.makedirs(out, exist_ok=True)
TZ = "America/New_York"

# 1. LOAD + TIDY FORMATS
df = pd.read_csv(src, dtype=str)
df.columns = df.columns.str.strip()
for c in df.columns:                                   # blank strings -> real nulls
    df[c] = df[c].str.strip().replace("", pd.NA)

df["status"] = df["status"].str.lower()                # " Completed " -> "completed" making everything consistent
df["unit_price"] = pd.to_numeric(df["unit_price"].str.replace(r"[$,]", "", regex=True)) # removing $ and commas, then convert to float
df["qty"] = pd.to_numeric(df["qty"])
df["discount"] = pd.to_numeric(df["discount"])

# timestamps: ISO with offset, plus the odd "MM/DD/YYYY hh:mm AM" row (assumed Eastern)
iso = pd.to_datetime(df["timestamp"], errors="coerce", utc=True, format="ISO8601")
odd = iso.isna() & df["timestamp"].notna()
fixed = pd.to_datetime(df.loc[odd, "timestamp"], format="%m/%d/%Y %I:%M %p", errors="coerce")
iso.loc[odd] = fixed.dt.tz_localize(TZ).dt.tz_convert("UTC")
df["ts"] = iso.dt.tz_convert(TZ).dt.tz_localize(None)  # clock time as shown to the stream

# 2. REMOVE ROWS (with reasons)
df["exclude_reason"] = pd.NA

def flag(mask, reason):
    m = mask & df["exclude_reason"].isna()
    df.loc[m, "exclude_reason"] = reason

flag(df["product_name"].str.contains("test order", case=False, na=False)
     | df["order_id"].str.contains("TEST", case=False, na=False), "test order")
flag(df.duplicated("order_id", keep="first") & df["order_id"].notna(), "duplicate order_id")
key = ["order_id", "ts", "buyer_id", "product_id", "product_name", "qty", "unit_price", "discount", "status"]
flag(df[key].isna().any(axis=1), "null value")
flag(df["status"].isin(["cancelled", "refunded"]), "cancelled/refunded")

drop_cols = ["ts", "exclude_reason"]
cr = df[df.exclude_reason == "cancelled/refunded"]
if WRITE_CSV: cr.drop(columns=drop_cols).to_csv(f"{out}/excluded_cancelled_refunded.csv", index=False)
other = df[df.exclude_reason.notna() & (df.exclude_reason != "cancelled/refunded")]
if WRITE_CSV: other.drop(columns=["ts"]).to_csv(f"{out}/excluded_other.csv", index=False)

clean = df[df.exclude_reason.isna()].drop(columns=["exclude_reason"]).copy()

# 3. DATE / TIME COLUMNS (transformation for GMV)
clean["date"] = clean["ts"].dt.date
clean["time"] = clean["ts"].dt.strftime("%H:%M:%S")
clean["time_hhmm"] = clean["ts"].dt.strftime("%H:%M")            # minute time point e.g. 19:12
clean["hour"] = clean["ts"].dt.hour
clean["block_10min"] = clean["ts"].dt.floor("10min").dt.strftime("%H:%M")   # 19:10 = 19:10-19:19
clean["gmv"] = (clean["qty"] * clean["unit_price"] - clean["discount"]).round(2)

cols = ["order_id", "date", "time", "time_hhmm", "hour", "block_10min", "buyer_id",
        "product_id", "product_name", "qty", "unit_price", "discount", "gmv", "status"]
clean = clean[cols].sort_values(["date", "time"]).reset_index(drop=True)
clean["qty"] = clean["qty"].astype(int)
if WRITE_CSV: clean.to_csv(f"{out}/clean_orders.csv", index=False)

# cancelled/refunded rows get the same date/time columns, so Excel can total what was lost
ex = cr.drop(columns=["exclude_reason"]).copy()
ex["date"] = ex["ts"].dt.date
ex["time"] = ex["ts"].dt.strftime("%H:%M:%S")
ex["time_hhmm"] = ex["ts"].dt.strftime("%H:%M")
ex["hour"] = ex["ts"].dt.hour
ex["block_10min"] = ex["ts"].dt.floor("10min").dt.strftime("%H:%M")
ex["value_lost"] = (ex["qty"] * ex["unit_price"] - ex["discount"]).round(2)
ex_cols = [("value_lost" if c == "gmv" else c) for c in cols]
ex = ex[ex_cols].sort_values(["date", "time"]).reset_index(drop=True)
ex["qty"] = ex["qty"].astype(int)

# per-block table (CSV)
bl = sorted(clean["block_10min"].unique())
all_blocks = pd.date_range(bl[0], bl[-1], freq="10min").strftime("%H:%M").tolist()
def per_block(s): return s.reindex(all_blocks, fill_value=0)
net = per_block(clean.groupby("block_10min")["gmv"].sum())
lost_c = per_block(ex[ex.status == "cancelled"].groupby("block_10min")["value_lost"].sum())
lost_r = per_block(ex[ex.status == "refunded"].groupby("block_10min")["value_lost"].sum())
blocks_df = pd.DataFrame({
    "block": all_blocks,
    "gmv_net": net.round(2).values,
    "orders_completed": per_block(clean.groupby("block_10min").size()).values,
    "gmv_before_cancel_refund": (net + lost_c + lost_r).round(2).values,
    "lost_to_cancel": lost_c.round(2).values,
    "lost_to_refund": lost_r.round(2).values})
if WRITE_CSV: blocks_df.to_csv(f"{out}/gmv_by_10min.csv", index=False)

# 4. EXCEL WORKBOOK (styled)
NAVY, INDIGO, ORANGE, SOFT, LINE, ORANGESOFT, AMBER = "1F2A5C", "2F3E8F", "E8710A", "F3F5FB", "DDE1F0", "FFF0E0", "A3A9C2"
def font(size=10, bold=False, color="222222", italic=False):
    return Font(name="Arial", size=size, bold=bold, color=color, italic=italic)
def fill(c): return PatternFill("solid", fgColor=c)
thin = Side(style="thin", color=LINE)
def style_range(ws, rng, f=None, fill_=None, border=None, align=None):
    for row in ws[rng]:
        for c in row:
            if f: c.font = f
            if fill_: c.fill = fill_
            if border: c.border = border
            if align: c.alignment = align
center = Alignment(horizontal="center", vertical="center")
left = Alignment(horizontal="left", vertical="center", indent=1)
right = Alignment(horizontal="right", vertical="center", indent=1)

def data_sheet(ws, frame, names, table_name, tab_color, style):
    ws.sheet_properties.tabColor = tab_color
    ws.append(names)
    for r in frame.itertuples(index=False):
        ws.append(list(r))
    last = len(frame) + 1
    for row in ws.iter_rows(min_row=1, max_row=last):
        for c in row:
            c.font = font(10, bold=(c.row == 1), color="FFFFFF" if c.row == 1 else "222222")
            if c.row > 1 and c.column in (2, 3, 4, 5, 6, 10): c.alignment = center
    for row in ws.iter_rows(min_row=2, max_row=last, min_col=2, max_col=2): row[0].number_format = "yyyy-mm-dd"
    for row in ws.iter_rows(min_row=2, max_row=last, min_col=11, max_col=13):
        for c in row: c.number_format = "$#,##0.00"
    for i, w in enumerate([11, 12, 10, 10, 7, 13, 10, 10, 28, 6, 11, 10, 11, 12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 22
    for c in ws[1]: c.alignment = center
    ws.freeze_panes = "A2"
    t = Table(displayName=table_name, ref=f"A1:{get_column_letter(len(names))}{last}")
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    return last

wb = Workbook()
ws = wb.active; ws.title = "Data"
n = data_sheet(ws, clean, cols, "Orders", INDIGO, "TableStyleMedium2")
wx = wb.create_sheet("Cancelled_Refunded")
m = data_sheet(wx, ex, ex_cols, "CancelledRefunded", "999999", "TableStyleMedium3")

wo = wb.create_sheet("Removed_Other"); wo.sheet_properties.tabColor = "999999"
oc = ["reason", "order_id", "timestamp_as_given", "buyer_id", "product_id", "product_name", "qty", "unit_price", "discount", "status"]
wo.append(oc)
for r in other.itertuples():
    vals = [r.exclude_reason, r.order_id, r.timestamp, r.buyer_id, r.product_id, r.product_name, r.qty, r.unit_price, r.discount, r.status]
    wo.append([None if pd.isna(v) else (float(v) if hasattr(v, "dtype") else v) for v in vals])
if wo.max_row == 1: wo.append(["none"])
for row in wo.iter_rows():
    for c in row:
        c.font = font(10, bold=(c.row == 1), color="FFFFFF" if c.row == 1 else "222222")
        if c.row == 1: c.fill = fill(INDIGO); c.alignment = center
for i, w in enumerate([20, 11, 24, 10, 10, 28, 6, 11, 10, 12], 1):
    wo.column_dimensions[get_column_letter(i)].width = w
wo.freeze_panes = "A2"; wo.auto_filter.ref = f"A1:J{wo.max_row}"
col = {c: get_column_letter(i + 1) for i, c in enumerate(cols)}

# Dashboard
d = wb.create_sheet("Dashboard", 0); d.sheet_properties.tabColor = ORANGE
d.sheet_view.showGridLines = False
G = f"Data!${col['gmv']}$2:${col['gmv']}${n}"
B = f"Data!${col['block_10min']}$2:${col['block_10min']}${n}"
P = f"Data!${col['product_name']}$2:${col['product_name']}${n}"
Q = f"Data!${col['qty']}$2:${col['qty']}${n}"
XV = f"Cancelled_Refunded!${col['gmv']}$2:${col['gmv']}${m}"          # value_lost
XB = f"Cancelled_Refunded!${col['block_10min']}$2:${col['block_10min']}${m}"
XS = f"Cancelled_Refunded!${col['status']}$2:${col['status']}${m}"
for letter, w in {"A": 4, "B": 28, "C": 13, "D": 10, "E": 10, "F": 3, "G": 12, "H": 13, "I": 10,
                  "J": 14, "K": 13, "L": 13, "M": 3}.items():
    d.column_dimensions[letter].width = w

# banner
style_range(d, "A1:M2", fill_=fill(NAVY))
d.merge_cells("B1:L1"); d["B1"] = "Kamp live stream dashboard"
d["B1"].font = font(22, True, "FFFFFF"); d["B1"].alignment = Alignment(vertical="center")
d.merge_cells("B2:L2"); d["B2"] = "GMV = qty × price − discount · net GMV counts completed orders only · all numbers are formulas off the Data and Cancelled_Refunded sheets"
d["B2"].font = font(10, False, "C9D0F5", True); d["B2"].alignment = Alignment(vertical="top")
d.row_dimensions[1].height = 40; d.row_dimensions[2].height = 22; d.row_dimensions[3].height = 10

# product + block row positions
last_p = 8 + clean["product_name"].nunique()
last_b = 8 + len(all_blocks)

# KPI cards
cards = [("B", "B", "Net GMV", f"=SUM({G})", "$#,##0"),
         ("C", "D", "Orders", f"=COUNTA(Data!$A$2:$A${n})", "#,##0"),
         ("E", "G", "Avg order value", "=IFERROR(B5/C5,0)", "$#,##0.00"),
         ("H", "I", "Best 10-min block", None, "@"),
         ("J", "L", "Lost to cancel + refund", f"=SUM(K9:K{last_b})+SUM(L9:L{last_b})", "$#,##0")]
for a_, b_, lab, f, fmt in cards:
    for r in (4, 5):
        if a_ != b_: d.merge_cells(f"{a_}{r}:{b_}{r}")
    style_range(d, f"{a_}4:{b_}4", font(9, False, "5D6585"), fill(SOFT), Border(top=Side(style="medium", color=ORANGE)), center)
    style_range(d, f"{a_}5:{b_}5", font(20, True, NAVY), fill(SOFT), None, center)
    d[f"{a_}4"] = lab
    if f: d[f"{a_}5"] = f
    d[f"{a_}5"].number_format = fmt
d["J5"].font = font(20, True, "B23A48")
d.row_dimensions[4].height = 20; d.row_dimensions[5].height = 38; d.row_dimensions[6].height = 14

d["B7"] = "GMV by product";           d["B7"].font = font(13, True, NAVY)
d["G7"] = "GMV by 10-minute block";   d["G7"].font = font(13, True, NAVY)
d.row_dimensions[7].height = 22; d.row_dimensions[8].height = 34

wrap_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
def header(rng, labels_left=()):
    style_range(d, rng, font(10, True, "FFFFFF"), fill(INDIGO), None, wrap_center)
    for c in d[rng][0]:
        if c.value in labels_left: c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

# product table
for j, h in enumerate(["Product", "GMV", "Units", "Share"]): d.cell(row=8, column=2 + j, value=h)
header("B8:E8", ("Product",))
prods = clean.groupby("product_name")["gmv"].sum().sort_values(ascending=False).index.tolist()
for i, p in enumerate(prods):
    r = 9 + i
    d.cell(row=r, column=2, value=p)
    d.cell(row=r, column=3, value=f"=SUMIFS({G},{P},B{r})").number_format = "$#,##0"
    d.cell(row=r, column=4, value=f"=SUMIFS({Q},{P},B{r})").number_format = "#,##0"
    d.cell(row=r, column=5, value=f"=IFERROR(C{r}/$B$5,0)").number_format = "0.0%"
    style_range(d, f"B{r}:E{r}", font(10), fill(SOFT if i % 2 else "FFFFFF"), Border(bottom=thin))
    d[f"B{r}"].alignment = left
    for c in "CDE": d[f"{c}{r}"].alignment = right
d.conditional_formatting.add(f"C9:C{last_p}", DataBarRule(start_type="num", start_value=0, end_type="max", color="F29BBB"))

# top 3
t_h = last_p + 2
d[f"B{t_h}"] = "Top 3 products"; d[f"B{t_h}"].font = font(13, True, NAVY)
for col_, h in zip("ABC", ["#", "Product", "GMV"]): d[f"{col_}{t_h+1}"] = h
header(f"A{t_h+1}:C{t_h+1}", ("Product",))
for k in range(1, 4):
    r = t_h + 1 + k
    d[f"A{r}"] = k
    d[f"C{r}"] = f"=LARGE($C$9:$C${last_p},A{r})"; d[f"C{r}"].number_format = "$#,##0"
    d[f"B{r}"] = f"=INDEX($B$9:$B${last_p},MATCH(C{r},$C$9:$C${last_p},0))"
    style_range(d, f"A{r}:C{r}", font(10, True, NAVY), fill(ORANGESOFT), Border(bottom=thin))
    d[f"A{r}"].alignment = center; d[f"A{r}"].font = font(11, True, ORANGE)
    d[f"B{r}"].alignment = left; d[f"C{r}"].alignment = right
top_end = t_h + 4

# block table: net, orders, before cancel/refund, lost to cancel, lost to refund
heads = ["Block start", "GMV (net)", "Orders", "Before cancel / refund", "Lost to cancel", "Lost to refund"]
for j, h in enumerate(heads): d.cell(row=8, column=7 + j, value=h)
header("G8:L8")
for i, b in enumerate(all_blocks):
    r = 9 + i
    d.cell(row=r, column=7, value=b).number_format = "@"
    d.cell(row=r, column=8, value=f"=SUMIFS({G},{B},G{r})").number_format = "$#,##0"
    d.cell(row=r, column=9, value=f"=COUNTIFS({B},G{r})").number_format = "#,##0"
    d.cell(row=r, column=10, value=f"=H{r}+K{r}+L{r}").number_format = "$#,##0"
    d.cell(row=r, column=11, value=f'=SUMIFS({XV},{XB},G{r},{XS},"cancelled")').number_format = "$#,##0"
    d.cell(row=r, column=12, value=f'=SUMIFS({XV},{XB},G{r},{XS},"refunded")').number_format = "$#,##0"
    style_range(d, f"G{r}:L{r}", font(10), fill(SOFT if i % 2 else "FFFFFF"), Border(bottom=thin))
    d[f"G{r}"].alignment = center
    for c in "HIJKL": d[f"{c}{r}"].alignment = right
    for c in "KL": d[f"{c}{r}"].font = font(10, False, "B23A48")
# totals row
tr = last_b + 1
d[f"G{tr}"] = "Total"
for c, fmt in zip("HIJKL", ["$#,##0", "#,##0", "$#,##0", "$#,##0", "$#,##0"]):
    d[f"{c}{tr}"] = f"=SUM({c}9:{c}{last_b})"; d[f"{c}{tr}"].number_format = fmt
style_range(d, f"G{tr}:L{tr}", font(10, True, NAVY), fill(ORANGESOFT), Border(top=Side(style="medium", color=INDIGO)))
d[f"G{tr}"].alignment = center
for c in "HIJKL": d[f"{c}{tr}"].alignment = right
d["H5"] = f"=INDEX(G9:G{last_b},MATCH(MAX(H9:H{last_b}),H9:H{last_b},0))"
d.conditional_formatting.add(f"H9:H{last_b}", DataBarRule(start_type="num", start_value=0, end_type="max", color="9AA8F5"))
d.conditional_formatting.add(f"G9:J{last_b}", FormulaRule(formula=[f"$H9=MAX($H$9:$H${last_b})"],
                             font=Font(name="Arial", bold=True, color=ORANGE)))

# charts
def tidy(ch, title):
    ch.title = title; ch.roundedCorners = False
    ch.title.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=LINE))
    ch.gapWidth = 40

c1 = BarChart(); c1.type = "col"; c1.grouping = "stacked"; c1.overlap = 100
for colno in (8, 11, 12):                                    # net, lost to cancel, lost to refund
    c1.add_data(Reference(d, min_col=colno, min_row=8, max_row=last_b), titles_from_data=True)
c1.set_categories(Reference(d, min_col=7, min_row=9, max_row=last_b))
tidy(c1, "GMV by 10-minute block: net kept vs lost")
c1.y_axis.numFmt = "$#,##0"; c1.x_axis.tickLblPos = "low"
for s_, color in zip(c1.series, (INDIGO, AMBER, ORANGE)):
    s_.graphicalProperties.solidFill = color; s_.graphicalProperties.line.solidFill = color
c1.legend.position = "b"; c1.legend.overlay = False
c1.height, c1.width = 9, 15.5
d.add_chart(c1, f"G{tr + 2}")

c2 = BarChart(); c2.type = "bar"; c2.legend = None
c2.add_data(Reference(d, min_col=3, min_row=8, max_row=last_p), titles_from_data=True)
c2.set_categories(Reference(d, min_col=2, min_row=9, max_row=last_p))
tidy(c2, "GMV by product"); c2.y_axis.numFmt = '$#,##0,"k"'; c2.x_axis.scaling.orientation = "maxMin"
c2.series[0].graphicalProperties.solidFill = ORANGE; c2.series[0].graphicalProperties.line.solidFill = ORANGE
c2.height, c2.width = 8, 11.3
d.add_chart(c2, f"B{top_end + 2}")

# cancelled / refunded by product (sorted by $ lost) + top-lost callout
lost_order = ex.groupby("product_name")["value_lost"].sum().reindex(prods, fill_value=0).sort_values(ascending=False).index.tolist()
XP = f"Cancelled_Refunded!${col['product_name']}$2:${col['product_name']}${m}"
l0 = top_end + 19
f1, fN = l0 + 3, l0 + 2 + len(lost_order)
d[f"B{l0}"] = "Cancelled / refunded by product"; d[f"B{l0}"].font = font(13, True, NAVY)
d.merge_cells(f"B{l0+1}:E{l0+1}")
d[f"B{l0+1}"] = (f'="Top lost product: "&INDEX(B{f1}:B{fN},MATCH(MAX(E{f1}:E{fN}),E{f1}:E{fN},0))'
                 f'&" · "&TEXT(MAX(E{f1}:E{fN}),"$#,##0")&" lost across "'
                 f'&COUNTIFS({XP},INDEX(B{f1}:B{fN},MATCH(MAX(E{f1}:E{fN}),E{f1}:E{fN},0)))&" orders"')
style_range(d, f"B{l0+1}:E{l0+1}", font(10, True, "B23A48"), fill(ORANGESOFT), Border(top=Side(style="medium", color=ORANGE)), left)
d.row_dimensions[l0 + 1].height = 24
for j, h in enumerate(["Product", "Cancelled", "Refunded", "Total lost"]): d.cell(row=l0 + 2, column=2 + j, value=h)
header(f"B{l0+2}:E{l0+2}", ("Product",))
for i, p in enumerate(lost_order):
    r = f1 + i
    d.cell(row=r, column=2, value=p)
    d.cell(row=r, column=3, value=f'=SUMIFS({XV},{XP},B{r},{XS},"cancelled")').number_format = "$#,##0"
    d.cell(row=r, column=4, value=f'=SUMIFS({XV},{XP},B{r},{XS},"refunded")').number_format = "$#,##0"
    d.cell(row=r, column=5, value=f"=C{r}+D{r}").number_format = "$#,##0"
    style_range(d, f"B{r}:E{r}", font(10), fill(SOFT if i % 2 else "FFFFFF"), Border(bottom=thin))
    d[f"B{r}"].alignment = left
    for c in "CDE": d[f"{c}{r}"].alignment = right
d.conditional_formatting.add(f"E{f1}:E{fN}", DataBarRule(start_type="num", start_value=0, end_type="max", color="F2A5A5"))
d.conditional_formatting.add(f"B{f1}:E{fN}", FormulaRule(formula=[f"$E{f1}=MAX($E${f1}:$E${fN})"],
                             font=Font(name="Arial", bold=True, color="B23A48")))
lost_end = fN

# notes
nr = max(tr + 2 + 19, lost_end + 2)
notes = ["Notes",
         f"Net GMV counts completed orders only. Lost to cancel / refund comes from the Cancelled_Refunded sheet ({len(cr)} orders). Before cancel / refund = net + both lost columns.",
         f"Also removed: {len(other)} test/duplicate/null rows (see the Removed_Other sheet). Blocks are labelled by start time: 19:10 covers 19:10–19:19. Times are US Eastern."]
for i, t in enumerate(notes):
    c = d[f"B{nr + i}"]; c.value = t
    c.font = font(11, True, NAVY) if i == 0 else font(9, False, "5D6585", True)

d.page_setup.orientation = "landscape"; d.page_setup.fitToWidth = 1; d.page_setup.fitToHeight = 0
d.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
# 5. EXTRA SHEETS
SRC_D, SRC_X = "Data", "Cancelled_Refunded"
def rng(sheet, name, last): return f"{sheet}!${col[name]}$2:${col[name]}${last}"
XP = rng(SRC_X, "product_name", m)
XQ = rng(SRC_X, "qty", m)
L = rng(SRC_D, "discount", n)
MONEY, COUNT, PCT = "$#,##0.00", "#,##0", "0.0%"

def table_sheet(title, heads, rows, fmts, widths, table_name, total=True, tab=INDIGO):
    """Plain table sheet: header row, one row per record, optional Total row."""
    s = wb.create_sheet(title); s.sheet_properties.tabColor = tab
    s.append(heads)
    for i, row in enumerate(rows):
        r = i + 2
        for j, v in enumerate(row, 1):
            c = s.cell(row=r, column=j, value=v(r) if callable(v) else v)
            c.number_format = fmts[j - 1]; c.font = font(10)
            c.alignment = left if fmts[j - 1] == "@" else right
    last = len(rows) + 1
    for i, w in enumerate(widths, 1):
        s.column_dimensions[get_column_letter(i)].width = w
    for c in s[1]:
        c.font = font(10, True, "FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    s.row_dimensions[1].height = 34; s.freeze_panes = "A2"
    t = Table(displayName=table_name, ref=f"A1:{get_column_letter(len(heads))}{max(last, 2)}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    s.add_table(t)
    return s, last

def total_row(s, last, sums):
    """Total row under a table; sums maps column number -> formula (or None for a plain SUM)."""
    tr_ = last + 2
    for j in range(1, s.max_column + 1):
        c = s.cell(row=tr_, column=j)
        L_ = get_column_letter(j)
        if j == 1: c.value = "Total"
        elif j in sums:
            c.value = sums[j] or f"=SUM({L_}2:{L_}{last})"
            c.number_format = s.cell(row=2, column=j).number_format
        c.font = font(10, True, NAVY); c.fill = fill(ORANGESOFT)
        c.border = Border(top=Side(style="medium", color=INDIGO))
        c.alignment = left if j == 1 else right
    return tr_

# GMV by 10-minute block
s, last = table_sheet(
    "GMV_by_10min",
    ["Block start", "GMV (net)", "Orders completed", "GMV before cancel / refund", "Lost to cancel", "Lost to refund"],
    [[b,
      lambda r: f"=SUMIFS({G},{B},A{r})",
      lambda r: f"=COUNTIFS({B},A{r})",
      lambda r: f"=B{r}+E{r}+F{r}",
      lambda r: f'=SUMIFS({XV},{XB},A{r},{XS},"cancelled")',
      lambda r: f'=SUMIFS({XV},{XB},A{r},{XS},"refunded")'] for b in all_blocks],
    ["@", MONEY, COUNT, MONEY, MONEY, MONEY], [13, 14, 14, 18, 14, 14], "GmvByBlock")
total_row(s, last, {j: None for j in range(2, 7)})

# GMV by product
s, last = table_sheet(
    "GMV_by_Product",
    ["Product", "GMV (net)", "Units sold", "GMV before cancel / refund", "Lost to cancel",
     "Lost to refund", "Discount given", "Share of net GMV"],
    [[p,
      lambda r: f"=SUMIFS({G},{P},A{r})",
      lambda r: f"=SUMIFS({Q},{P},A{r})",
      lambda r: f"=B{r}+E{r}+F{r}",
      lambda r: f'=SUMIFS({XV},{XP},A{r},{XS},"cancelled")',
      lambda r: f'=SUMIFS({XV},{XP},A{r},{XS},"refunded")',
      lambda r: f"=SUMIFS({L},{P},A{r})",
      lambda r: f"=IFERROR(B{r}/SUM({G}),0)"] for p in prods],
    ["@", MONEY, COUNT, MONEY, MONEY, MONEY, MONEY, PCT], [28, 14, 11, 18, 14, 14, 14, 12], "GmvByProduct")
total_row(s, last, {j: None for j in range(2, 9)})

# Discounted orders: every valid order with a discount, completed or not
disc = pd.concat([clean, ex.rename(columns={"value_lost": "gmv"})])
disc = disc[disc["discount"] > 0].sort_values(["date", "time", "order_id"]).reset_index(drop=True)
s, last = table_sheet(
    "Discounted_Orders",
    ["Order ID", "Date", "Time", "10-min block", "Buyer ID", "Product ID", "Product", "Qty", "Unit price",
     "Price before discount", "Discount $", "Discount %", "Price after discount", "Status"],
    [[o.order_id, o.date, o.time, o.block_10min, o.buyer_id, o.product_id, o.product_name, int(o.qty),
      float(o.unit_price),
      lambda r: f"=H{r}*I{r}",
      float(o.discount),
      lambda r: f"=IFERROR(K{r}/J{r},0)",
      lambda r: f"=J{r}-K{r}",
      o.status] for o in disc.itertuples()],
    ["@", "yyyy-mm-dd", "@", "@", "@", "@", "@", COUNT, MONEY, MONEY, MONEY, PCT, MONEY, "@"],
    [12, 12, 10, 12, 10, 11, 28, 7, 11, 14, 12, 11, 14, 12], "DiscountedOrders", total=False, tab=ORANGE)
k = max(last, 2)
DC = {name: f"Discounted_Orders!${c_}$2:${c_}${k}" for name, c_ in
      {"block": "D", "product": "G", "qty": "H", "gross": "J", "disc": "K", "pct": "L", "status": "N"}.items()}

# ---- shaORANGE dashboard pieces
def new_dashboard(title, heading, subtitle, index, widths):
    s = wb.create_sheet(title, index); s.sheet_properties.tabColor = ORANGE
    s.sheet_view.showGridLines = False
    for i, w in enumerate(widths, 1):
        s.column_dimensions[get_column_letter(i)].width = w
    end = get_column_letter(len(widths))
    style_range(s, f"A1:{end}2", fill_=fill(NAVY))
    s.merge_cells(f"B1:{end}1"); s["B1"] = heading
    s["B1"].font = font(22, True, "FFFFFF"); s["B1"].alignment = Alignment(vertical="center")
    s.merge_cells(f"B2:{end}2"); s["B2"] = subtitle
    s["B2"].font = font(10, False, "C9D0F5", True); s["B2"].alignment = Alignment(vertical="top")
    for r, h in {1: 40, 2: 22, 3: 10, 4: 20, 5: 38, 6: 14}.items():
        s.row_dimensions[r].height = h
    s.page_setup.orientation = "landscape"; s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    return s

def card(s, first, end, label, formula, fmt, size=20):
    for r in (4, 5):
        if first != end: s.merge_cells(f"{first}{r}:{end}{r}")
    style_range(s, f"{first}4:{end}4", font(9, False, "5D6585"), fill(SOFT), Border(top=Side(style="medium", color=ORANGE)), center)
    style_range(s, f"{first}5:{end}5", font(size, True, NAVY), fill(SOFT), None, center)
    s[f"{first}4"] = label; s[f"{first}5"] = formula; s[f"{first}5"].number_format = fmt

def block_table(s, row, title, heads, rows, fmts, totals=None):
    """Titled table starting at column B; returns (first data row, last data row)."""
    s.cell(row=row, column=2, value=title).font = font(13, True, NAVY)
    s.row_dimensions[row].height = 22; s.row_dimensions[row + 1].height = 42
    for j, h in enumerate(heads):
        c = s.cell(row=row + 1, column=2 + j, value=h)
        c.font = font(10, True, "FFFFFF"); c.fill = fill(INDIGO)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    first = row + 2
    end = first + len(rows) - 1
    for i, vals in enumerate(rows):
        r = first + i
        for j, v in enumerate(vals):
            c = s.cell(row=r, column=2 + j, value=v(r) if callable(v) else v)
            c.number_format = fmts[j]; c.font = font(10); c.fill = fill(SOFT if i % 2 else "FFFFFF")
            c.border = Border(bottom=thin); c.alignment = left if j == 0 else right
    if totals:
        r = end + 1
        for j in range(len(heads)):
            v = "Total" if j == 0 else totals.get(j)
            c = s.cell(row=r, column=2 + j)
            if v == "sum":
                L_ = get_column_letter(2 + j); v = f"=SUM({L_}{first}:{L_}{end})"
            c.value = v(r) if callable(v) else v
            c.number_format = fmts[j]; c.font = font(10, True, NAVY); c.fill = fill(ORANGESOFT)
            c.border = Border(top=Side(style="medium", color=INDIGO)); c.alignment = left if j == 0 else right
    return first, end

def bar_chart(s, anchor, title, value_col, cat_col, first, end, color, horizontal, fmt, height, width):
    ch = BarChart(); ch.type = "bar" if horizontal else "col"; ch.legend = None
    ch.add_data(Reference(s, min_col=value_col, min_row=first - 1, max_row=end), titles_from_data=True)
    ch.set_categories(Reference(s, min_col=cat_col, min_row=first, max_row=end))
    tidy(ch, title); ch.y_axis.numFmt = fmt
    if horizontal: ch.x_axis.scaling.orientation = "maxMin"
    ch.series[0].graphicalProperties.solidFill = color; ch.series[0].graphicalProperties.line.solidFill = color
    ch.height, ch.width = height, width
    s.add_chart(ch, anchor)

# Cancellation dashboard (cancelled orders only, refunds shown for context)
canc = ex[ex.status == "cancelled"]
stats = canc.groupby("product_name").agg(orders=("order_id", "size"), value=("value_lost", "sum"))
stats = stats.reindex(prods, fill_value=0).sort_values(["orders", "value"], ascending=False)
cprods = stats.index.tolist()

cd = new_dashboard("Cancellation_Review", "Cancellation review",
                   "Which products get cancelled most · ranked by number of cancelled orders · cancel rate = cancelled ÷ all valid orders for that product",
                   1, [4, 30, 13, 13, 12, 12, 14, 13, 3])
first, end = block_table(
    cd, 7, "Cancelled orders by product",
    ["Product", "Cancelled orders", "All orders", "Cancel rate", "Units cancelled", "Value cancelled", "Refunded orders"],
    [[p,
      lambda r: f'=COUNTIFS({XP},B{r},{XS},"cancelled")',
      lambda r: f"=COUNTIFS({P},B{r})+COUNTIFS({XP},B{r})",
      lambda r: f"=IFERROR(C{r}/D{r},0)",
      lambda r: f'=SUMIFS({XQ},{XP},B{r},{XS},"cancelled")',
      lambda r: f'=SUMIFS({XV},{XP},B{r},{XS},"cancelled")',
      lambda r: f'=COUNTIFS({XP},B{r},{XS},"refunded")'] for p in cprods],
    ["@", COUNT, COUNT, PCT, COUNT, MONEY, COUNT],
    {1: "sum", 2: "sum", 3: lambda r: f"=IFERROR(C{r}/D{r},0)", 4: "sum", 5: "sum", 6: "sum"})
tot = end + 1

def leader(value_col):
    v = f"{value_col}{first}:{value_col}{end}"
    return f"INDEX(B{first}:B{end},MATCH(MAX({v}),{v},0))"

card(cd, "B", "B", "Most cancelled product", f"={leader('C')}", "@", 13)
card(cd, "C", "D", "Cancelled orders", f"=C{tot}", COUNT)
card(cd, "E", "F", "Cancel rate", f"=E{tot}", PCT)
card(cd, "G", "H", "Value cancelled", f"=G{tot}", "$#,##0")
for i, (label, c_, fmt) in enumerate([("Most orders cancelled", "C", '0" orders"'),
                                      ("Highest cancel rate", "E", PCT),
                                      ("Most value cancelled", "G", "$#,##0")]):
    r = tot + 2 + i
    cd[f"B{r}"] = label; cd.merge_cells(f"C{r}:E{r}")
    cd[f"C{r}"] = f"={leader(c_)}"
    cd[f"F{r}"] = f"=MAX({c_}{first}:{c_}{end})"; cd[f"F{r}"].number_format = fmt
    style_range(cd, f"B{r}:F{r}", font(10, True, NAVY), fill(ORANGESOFT), Border(bottom=thin))
    cd[f"B{r}"].alignment = left; cd[f"C{r}"].alignment = left; cd[f"F{r}"].alignment = right
cd.conditional_formatting.add(f"C{first}:C{end}", DataBarRule(start_type="num", start_value=0, end_type="max", color="F2A5A5"))
bar_chart(cd, f"B{tot + 6}", "Cancelled orders by product", 3, 2, first, end, ORANGE, True, "#,##0", 8, 16)

# ---- Discount Review dashboard
dprods = (disc[disc.status == "completed"].groupby("product_name")["discount"].sum()
          .reindex(prods, fill_value=0).sort_values(ascending=False).index.tolist())
rates = sorted((disc["discount"] / (disc["qty"] * disc["unit_price"])).round(4).unique())
DONE = f'{DC["status"]},"completed"'

dr = new_dashboard("Discount Review", "Discount review",
                   "Completed orders only, unless a column says otherwise · every discounted order is listed on the Discounted_Orders sheet",
                   2, [4, 30, 13, 13, 14, 13, 13, 14, 15, 3])
card(dr, "B", "B", "Orders with a discount", f"=COUNTIFS({DONE})", COUNT)
card(dr, "C", "D", "% of completed orders", f"=IFERROR(B5/COUNTA(Data!$A$2:$A${n}),0)", PCT)
card(dr, "E", "F", "Total discount given", f'=SUMIFS({DC["disc"]},{DONE})', MONEY)
card(dr, "G", "H", "Avg discount per order", "=IFERROR(E5/B5,0)", MONEY)
card(dr, "I", "I", "Cancelled / refunded", f"=COUNTA(Discounted_Orders!$A$2:$A${k})-B5", COUNT)

first, end = block_table(
    dr, 7, "Discount by product",
    ["Product", "Discounted orders", "Units", "Price before discount", "Discount $",
     "Discount % of price", "Share of all discount", "% of product orders discounted"],
    [[p,
      lambda r: f'=COUNTIFS({DC["product"]},B{r},{DONE})',
      lambda r: f'=SUMIFS({DC["qty"]},{DC["product"]},B{r},{DONE})',
      lambda r: f'=SUMIFS({DC["gross"]},{DC["product"]},B{r},{DONE})',
      lambda r: f'=SUMIFS({DC["disc"]},{DC["product"]},B{r},{DONE})',
      lambda r: f"=IFERROR(F{r}/E{r},0)",
      lambda r: f"=IFERROR(F{r}/$E$5,0)",
      lambda r: f"=IFERROR(C{r}/COUNTIFS({P},B{r}),0)"] for p in dprods],
    ["@", COUNT, COUNT, MONEY, MONEY, PCT, PCT, PCT],
    {1: "sum", 2: "sum", 3: "sum", 4: "sum", 5: lambda r: f"=IFERROR(F{r}/E{r},0)", 6: "sum",
     7: lambda r: f"=IFERROR(C{r}/COUNTA(Data!$A$2:$A${n}),0)"})
dr.conditional_formatting.add(f"F{first}:F{end}", DataBarRule(start_type="num", start_value=0, end_type="max", color="F29BBB"))
prod_first, prod_end = first, end

r_first, r_end = block_table(
    dr, end + 3, "Discount by level",
    ["Discount level", "Orders", "Units", "Price before discount", "Discount $"],
    [[float(v),
      lambda r: f'=COUNTIFS({DC["pct"]},">="&(B{r}-0.0005),{DC["pct"]},"<="&(B{r}+0.0005),{DONE})',
      lambda r: f'=SUMIFS({DC["qty"]},{DC["pct"]},">="&(B{r}-0.0005),{DC["pct"]},"<="&(B{r}+0.0005),{DONE})',
      lambda r: f'=SUMIFS({DC["gross"]},{DC["pct"]},">="&(B{r}-0.0005),{DC["pct"]},"<="&(B{r}+0.0005),{DONE})',
      lambda r: f'=SUMIFS({DC["disc"]},{DC["pct"]},">="&(B{r}-0.0005),{DC["pct"]},"<="&(B{r}+0.0005),{DONE})']
     for v in rates],
    [PCT, COUNT, COUNT, MONEY, MONEY], {1: "sum", 2: "sum", 3: "sum", 4: "sum"})

b_first, b_end = block_table(
    dr, r_end + 3, "Discount by 10-minute block",
    ["Block start", "Discounted orders", "Discount $"],
    [[b,
      lambda r: f'=COUNTIFS({DC["block"]},B{r},{DONE})',
      lambda r: f'=SUMIFS({DC["disc"]},{DC["block"]},B{r},{DONE})'] for b in all_blocks],
    ["@", COUNT, MONEY], {1: "sum", 2: "sum"})

bar_chart(dr, f"B{b_end + 3}", "Discount $ by product", 6, 2, prod_first, prod_end, ORANGE, True, "$#,##0", 8, 16)
bar_chart(dr, f"B{b_end + 20}", "Discount $ by 10-minute block", 4, 2, b_first, b_end, INDIGO, False, "$#,##0", 8, 16)

# tab order: dashboards first, then summaries, then row-level sheets
order = ["Dashboard", "Cancellation_Review", "Discount Review", "GMV_by_10min", "GMV_by_Product",
         "Discounted_Orders", "Data", "Cancelled_Refunded", "Removed_Other"]
wb._sheets = [wb[t_] for t_ in order]
wb.active = 0

wb.save(f"{out}/kamp_dashboard.xlsx")

# 6. REPORT
print(f"rows in: {len(df)}  |  clean: {len(clean)}  |  cancelled/refunded: {len(cr)}  |  other removed: {len(other)}")
print(other.exclude_reason.value_counts().to_string())
print(f"total GMV: ${clean.gmv.sum():,.2f}")
print(clean.groupby('block_10min').gmv.sum().round(2).to_string())
print(clean.groupby('product_name').gmv.sum().sort_values(ascending=False).head(3).round(2).to_string())
