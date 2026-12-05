"""Step 4: build the workbook. Usage: python python/build_wb.py WORKDIR OUTFILE
Then recalculate (open in Excel, or LibreOffice headless) so formula values are cached."""
import sys, os, re, zipfile, shutil, datetime as dt
from xml.sax.saxutils import escape
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.workbook.properties import CalcProperties

W, OUT = sys.argv[1], sys.argv[2]
REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
lines = pd.read_pickle(f"{W}/lines.pkl")
lk = pd.read_pickle(f"{W}/lookup.pkl")
S = {t: pd.read_csv(f"{REPO}/sql/output/{t}.csv", dtype={"ProductKey": str, "InvoiceNo": str, "CustomerID": str})
     for t in ["rpt_audit", "rpt_join_check", "rpt_month", "rpt_product_rank", "rpt_product_exceptions",
               "rpt_top_credit_invoices"]}
N = len(lines); LAST = N + 1  # last data row on Lines

# ---------- styles ----------
F = "Arial"
f_base = Font(name=F, size=10); f_b = Font(name=F, size=10, bold=True)
f_h1 = Font(name=F, size=16, bold=True, color="1F3864"); f_h2 = Font(name=F, size=12, bold=True, color="1F3864")
f_note = Font(name=F, size=9, italic=True, color="595959"); f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
f_in = Font(name=F, size=11, bold=True, color="0000FF"); f_link = Font(name=F, size=10, color="008000")
f_kpi = Font(name=F, size=18, bold=True, color="1F3864"); f_kpil = Font(name=F, size=9, bold=True, color="595959")
fill_hdr = PatternFill("solid", fgColor="1F3864"); fill_in = PatternFill("solid", fgColor="FFFF00")
fill_kpi = PatternFill("solid", fgColor="EEF2F8"); fill_sec = PatternFill("solid", fgColor="D9E1F2")
thin = Side(style="thin", color="BFBFBF"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
GBP = '"£"#,##0.00;("£"#,##0.00);"-"'
GBP0 = '"£"#,##0;("£"#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
INT = '#,##0;(#,##0);"-"'
INT0 = '#,##0;(#,##0);0'

wb = Workbook()
wb.calculation = CalcProperties(fullCalcOnLoad=True)

def hdr(ws, row, col, labels, widths=None):
    for i, l in enumerate(labels):
        c = ws.cell(row, col + i, l); c.font = f_hdr; c.fill = fill_hdr
        c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = box
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[ws.cell(1, col + i).column_letter].width = w

def put(ws, r, c, v, fmt=None, font=None, fill=None, b=True):
    cell = ws.cell(r, c, v); cell.font = font or f_base
    if fmt: cell.number_format = fmt
    if fill: cell.fill = fill
    if b: cell.border = box
    return cell

def title(ws, t, sub):
    ws["A1"] = t; ws["A1"].font = f_h1
    ws["A2"] = sub; ws["A2"].font = f_note
    ws.sheet_view.showGridLines = False

L = "Lines!"
col = {n: f"Lines!${c}:${c}" for n, c in zip(
    ["SourceRow", "InvoiceNo", "StockCode", "ProductKey", "Description", "Quantity", "InvoiceDate", "UnitPrice",
     "CustomerID", "Country", "InvoiceMonth", "IsCInvoice", "LineAmount", "Status", "ExclusionReason", "LineClass",
     "GrossAmt", "CreditAmt", "NetAmt"], "ABCDEFGHIJKLMNOPQRS")}
months = sorted(lines.InvoiceMonth.unique())
countries = lines[lines.Status.eq("Included")].groupby("Country").GrossAmt.sum().sort_values(ascending=False).index.tolist()
countries_az = sorted(lines.Country.unique())

# =====================================================================================
ws_d = wb.active; ws_d.title = "Dashboard"
ws_m = wb.create_sheet("Monthly Pivot"); ws_p = wb.create_sheet("Product Review")
ws_c = wb.create_sheet("Checks"); ws_e = wb.create_sheet("Exceptions")
ws_r = wb.create_sheet("Reconciliation"); ws_s = wb.create_sheet("Recon Sample")
ws_lk = wb.create_sheet("ProductLookup"); ws_l = wb.create_sheet("Lines")
ws_q = wb.create_sheet("SQL_Output"); ws_qp = wb.create_sheet("SQL_ProductRank")
ws_n = wb.create_sheet("Notes"); ws_pq = wb.create_sheet("PowerQuery_M"); ws_li = wb.create_sheet("Lists")

# ---------- Lists (dropdown sources) ----------
ws_li["A1"] = "Months"; ws_li["B1"] = "Countries"
for i, v in enumerate(["All"] + months): ws_li.cell(i + 2, 1, v)
for i, v in enumerate(["All"] + countries_az): ws_li.cell(i + 2, 2, v)
ws_li.sheet_state = "hidden"

# ---------- ProductLookup ----------
hdr(ws_lk, 1, 1, ["ProductKey", "ProductLabel", "Category", "SourceDescVariants"], [14, 44, 18, 12])
for i, r in enumerate(lk.itertuples(index=False), start=2):
    ws_lk.cell(i, 1, r.ProductKey).number_format = "@"
    ws_lk.cell(i, 2, r.ProductLabel); ws_lk.cell(i, 3, r.Category); ws_lk.cell(i, 4, int(r.SourceDescVariants))
ws_lk.freeze_panes = "A2"; ws_lk.auto_filter.ref = f"A1:D{len(lk)+1}"
LKN = len(lk) + 1

# ---------- Lines placeholder (rows streamed in later) ----------
lines_cols = ["SourceRow", "InvoiceNo", "StockCode", "ProductKey", "Description", "Quantity", "InvoiceDate",
              "UnitPrice", "CustomerID", "Country", "InvoiceMonth", "IsCInvoice", "LineAmount", "Status",
              "ExclusionReason", "LineClass", "GrossAmt", "CreditAmt", "NetAmt"]
hdr(ws_l, 1, 1, lines_cols, [9, 10, 11, 11, 36, 9, 16, 9, 10, 16, 10, 8, 11, 9, 34, 22, 11, 11, 11])
fmts = [None, "@", "@", "@", "@", "#,##0", "yyyy-mm-dd hh:mm", "0.00###", "@", "@", "@", "@", "#,##0.00##",
        "@", "@", "@", "#,##0.00##", "#,##0.00##", "#,##0.00##"]
for j, fm in enumerate(fmts, start=1):
    c = ws_l.cell(2, j, "x" if fm == "@" else 1); c.font = f_base
    if fm: c.number_format = fm
ws_l.freeze_panes = "B2"; ws_l.auto_filter.ref = f"A1:S{LAST}"

# =====================================================================================
# Monthly Pivot
title(ws_m, "Monthly Pivot: gross vs credits vs net by invoice month and country",
      "Each cell is a SUMIFS/COUNTIFS over the Lines sheet (included lines only carry Gross/Credit values). "
      "December 2011 covers 1-9 Dec only and is excluded from month-over-month comparisons.")
mh = ["Invoice month", "Month status", "Sale lines", "Credit lines", "Gross sales (GBP)",
      "Credits - C cancellations (GBP)", "Credits - non-C negatives (GBP)", "Credits total (GBP)", "Net sales (GBP)",
      "Credit value ratio", "MoM net change (GBP)", "MoM net change %"]
hdr(ws_m, 4, 1, mh, [13, 16, 11, 11, 16, 16, 16, 15, 16, 11, 15, 11])
M0 = 5
for i, m in enumerate(months):
    r = M0 + i
    put(ws_m, r, 1, m, "@", f_b)
    put(ws_m, r, 2, "Partial (1-9 Dec)" if m == "2011-12" else "Complete")
    put(ws_m, r, 3, f'=COUNTIFS({col["InvoiceMonth"]},$A{r},{col["LineClass"]},"Sale")', INT)
    put(ws_m, r, 4, f'=COUNTIFS({col["InvoiceMonth"]},$A{r},{col["LineClass"]},"Credit*")', INT)
    put(ws_m, r, 5, f'=SUMIFS({col["GrossAmt"]},{col["InvoiceMonth"]},$A{r})', GBP)
    put(ws_m, r, 6, f'=SUMIFS({col["CreditAmt"]},{col["InvoiceMonth"]},$A{r},{col["LineClass"]},"Credit - C cancellation")', GBP)
    put(ws_m, r, 7, f'=SUMIFS({col["CreditAmt"]},{col["InvoiceMonth"]},$A{r},{col["LineClass"]},"Credit - non-C negative")', GBP)
    put(ws_m, r, 8, f"=F{r}+G{r}", GBP)
    put(ws_m, r, 9, f"=E{r}-H{r}", GBP)
    put(ws_m, r, 10, f'=IF(E{r}=0,0,H{r}/E{r})', PCT)
    if i == 0 or m == "2011-12":
        put(ws_m, r, 11, "n/a"); put(ws_m, r, 12, "n/a")
    else:
        put(ws_m, r, 11, f"=I{r}-I{r-1}", GBP); put(ws_m, r, 12, f"=IF(I{r-1}=0,0,I{r}/I{r-1}-1)", PCT)
MT = M0 + len(months)
put(ws_m, MT, 1, "Full period", font=f_b, fill=fill_sec); put(ws_m, MT, 2, "1 Dec 2010-9 Dec 2011", fill=fill_sec)
for cidx in range(3, 10):
    L_ = ws_m.cell(1, cidx).column_letter
    put(ws_m, MT, cidx, f"=SUM({L_}{M0}:{L_}{MT-1})", INT if cidx < 5 else GBP, f_b, fill_sec)
put(ws_m, MT, 10, f"=IF(E{MT}=0,0,H{MT}/E{MT})", PCT, f_b, fill_sec)
put(ws_m, MT, 11, "", fill=fill_sec); put(ws_m, MT, 12, "", fill=fill_sec)
put(ws_m, MT + 1, 1, "Complete months", font=f_b); put(ws_m, MT + 1, 2, "Dec 2010-Nov 2011")
for cidx in range(3, 10):
    L_ = ws_m.cell(1, cidx).column_letter
    put(ws_m, MT + 1, cidx, f'=SUMIFS({L_}{M0}:{L_}{MT-1},$B{M0}:$B{MT-1},"Complete")', INT if cidx < 5 else GBP, f_b)
put(ws_m, MT + 1, 10, f"=IF(E{MT+1}=0,0,H{MT+1}/E{MT+1})", PCT, f_b)

C0 = MT + 5
ws_m.cell(C0 - 1, 1, "By country (full period, sorted by gross sales)").font = f_h2
hdr(ws_m, C0, 1, ["Country", "Sale lines", "Credit lines", "Gross sales (GBP)", "Credits total (GBP)",
                  "Net sales (GBP)", "Credit value ratio", "Share of net"])
for i, c in enumerate(countries):
    r = C0 + 1 + i
    put(ws_m, r, 1, c, font=f_b)
    put(ws_m, r, 2, f'=COUNTIFS({col["Country"]},$A{r},{col["LineClass"]},"Sale")', INT)
    put(ws_m, r, 3, f'=COUNTIFS({col["Country"]},$A{r},{col["LineClass"]},"Credit*")', INT)
    put(ws_m, r, 4, f'=SUMIFS({col["GrossAmt"]},{col["Country"]},$A{r})', GBP)
    put(ws_m, r, 5, f'=SUMIFS({col["CreditAmt"]},{col["Country"]},$A{r})', GBP)
    put(ws_m, r, 6, f"=D{r}-E{r}", GBP)
    put(ws_m, r, 7, f"=IF(D{r}=0,0,E{r}/D{r})", PCT)
    put(ws_m, r, 8, f"=IF($I${MT}=0,0,F{r}/$I${MT})", PCT)
CT = C0 + 1 + len(countries)
put(ws_m, CT, 1, "Total", font=f_b, fill=fill_sec)
for cidx, fm in zip(range(2, 7), [INT, INT, GBP, GBP, GBP]):
    L_ = ws_m.cell(1, cidx).column_letter
    put(ws_m, CT, cidx, f"=SUM({L_}{C0+1}:{L_}{CT-1})", fm, f_b, fill_sec)
put(ws_m, CT, 7, f"=IF(D{CT}=0,0,E{CT}/D{CT})", PCT, f_b, fill_sec); put(ws_m, CT, 8, f"=SUM(H{C0+1}:H{CT-1})", PCT, f_b, fill_sec)
ws_m.freeze_panes = "B5"

def chart_month(ws_src, anchor_ws, anchor, rows, cat_col, series, ttl, kind="bar", ylab="GBP"):
    ch = BarChart() if kind == "bar" else LineChart()
    if kind == "bar": ch.type = "col"; ch.grouping = "clustered"; ch.overlap = -10
    ch.title = ttl; ch.y_axis.title = ylab; ch.height = 8; ch.width = 17
    for sc in series:
        ch.add_data(Reference(ws_src, min_col=sc, min_row=rows[0] - 1, max_row=rows[1]), titles_from_data=True)
    ch.set_categories(Reference(ws_src, min_col=cat_col, min_row=rows[0], max_row=rows[1]))
    ch.roundedCorners = False; ch.legend.position = "b"; ch.legend.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.numFmt = '"£"#,##0'
    ch.y_axis.majorGridlines = None if kind != "bar" else ch.y_axis.majorGridlines
    anchor_ws.add_chart(ch, anchor)
    return ch

chart_month(ws_m, ws_m, "N4", (M0, MT - 1), 1, [5, 9], "Gross vs net sales by month (all countries)")
chart_month(ws_m, ws_m, "N21", (M0, MT - 1), 1, [8], "Credit value by month (all countries)")

# =====================================================================================
# Dashboard
title(ws_d, "Retail sales reconciliation dashboard (UCI Online Retail, GBP)",
      "Source: UCI Online Retail (UK online retailer), invoice lines 1 Dec 2010-9 Dec 2011. "
      "Pick a month and a country in the yellow cells. All figures recalculate from the Lines sheet.")
ws_d.column_dimensions["A"].width = 3
for cl, w in zip("BCDEFGHIJKLM", [22, 18, 3, 22, 18, 3, 22, 18, 3, 22, 18, 3]): ws_d.column_dimensions[cl].width = w
put(ws_d, 4, 2, "Invoice month", font=f_b); put(ws_d, 4, 3, "All", font=f_in, fill=fill_in)
put(ws_d, 5, 2, "Country", font=f_b); put(ws_d, 5, 3, "All", font=f_in, fill=fill_in)
dv1 = DataValidation(type="list", formula1=f"=Lists!$A$2:$A${len(months)+2}", allow_blank=False)
dv2 = DataValidation(type="list", formula1=f"=Lists!$B$2:$B${len(countries_az)+2}", allow_blank=False)
ws_d.add_data_validation(dv1); ws_d.add_data_validation(dv2); dv1.add("C4"); dv2.add("C5")
ws_d["E4"] = '=IF($C$4="2011-12","Partial month: 1-9 Dec 2011 only. Do not compare with full months.",IF($C$4="All","Full period 1 Dec 2010-9 Dec 2011 (Dec 2011 partial).","Complete month."))'
ws_d["E4"].font = f_note
ws_d["E5"] = "Filter cells: blue text on yellow = input. 'All' = no filter."; ws_d["E5"].font = f_note
# hidden criteria cells
ws_d["O4"] = '=IF($C$4="All","*",$C$4)'; ws_d["O5"] = '=IF($C$5="All","*",$C$5)'
ws_d["N4"] = "month crit"; ws_d["N5"] = "country crit"
for a in ("N4", "N5", "O4", "O5"): ws_d[a].font = Font(name=F, size=8, color="A6A6A6")
crit = f'{col["InvoiceMonth"]},$O$4,{col["Country"]},$O$5'
kpis = [("GROSS SALES", f"=SUMIFS({col['GrossAmt']},{crit})", GBP, 2, 7),
        ("CREDITS & NEGATIVE ADJ.", f"=SUMIFS({col['CreditAmt']},{crit})", GBP, 5, 7),
        ("NET SALES", "=C8-F8", GBP, 8, 7),
        ("CREDIT VALUE RATIO", "=IF(C8=0,0,F8/C8)", PCT, 11, 7)]
# KPI tiles: label row 7, value row 8
for lab, fml, fm, c, r in kpis:
    put(ws_d, r, c, lab, font=f_kpil, fill=fill_kpi, b=False); ws_d.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 1)
    v = put(ws_d, r + 1, c, fml, fm, f_kpi, fill_kpi, b=False); ws_d.merge_cells(start_row=r + 1, start_column=c, end_row=r + 1, end_column=c + 1)
    v.alignment = Alignment(horizontal="left")
ws_d.row_dimensions[8].height = 30
# fix references: tiles anchored B8 (gross), E8 (credits), H8 (net), K8 (ratio)
ws_d["H8"] = "=B8-E8"; ws_d["K8"] = "=IF(B8=0,0,E8/B8)"
put(ws_d, 9, 2, "Value of included sale lines (qty x price)", font=f_note, b=False)
put(ws_d, 9, 5, "Absolute value of included negative lines", font=f_note, b=False)
put(ws_d, 9, 8, "Gross minus credits", font=f_note, b=False)
put(ws_d, 9, 11, "Credits / gross (value ratio, not a return rate)", font=f_note, b=False)

ws_d["B11"] = "Breakdown and trace"; ws_d["B11"].font = f_h2
rows_bd = [
    ("Credits: C-prefixed cancellations", f'=SUMIFS({col["CreditAmt"]},{crit},{col["LineClass"]},"Credit - C cancellation")', GBP),
    ("Credits: negative non-C lines", f'=SUMIFS({col["CreditAmt"]},{crit},{col["LineClass"]},"Credit - non-C negative")', GBP),
    ("Included sale lines", f'=COUNTIFS({crit},{col["LineClass"]},"Sale")', INT0),
    ("Included credit lines", f'=COUNTIFS({crit},{col["LineClass"]},"Credit*")', INT0),
    ("Excluded lines in this selection", f'=COUNTIFS({crit},{col["Status"]},"Excluded")', INT0),
    ("Source lines in this selection", f'=COUNTIFS({crit},{col["SourceRow"]},">0")', INT0),
]
for i, (lab, fml, fm) in enumerate(rows_bd):
    put(ws_d, 12 + i, 2, lab, font=f_b); put(ws_d, 12 + i, 3, fml, fm)
ws_d["E12"] = ("How to trace a figure: on the Lines sheet filter InvoiceMonth and Country to the selection above, "
               "then Status = Included. The sum of GrossAmt equals Gross sales and the sum of CreditAmt equals Credits. "
               "SourceRow equals the row number in both the Lines sheet and the original Online Retail.xlsx.")
ws_d["E12"].font = f_note; ws_d["E12"].alignment = Alignment(wrap_text=True, vertical="top")
ws_d.merge_cells("E12:K16")
# chart helper (follows the country filter)
ws_d["N20"] = "Chart data (country filter applied)"; ws_d["N20"].font = f_b
hdr(ws_d, 21, 14, ["Month", "Gross", "Credits", "Net"])
for i, m in enumerate(months):
    r = 22 + i
    ws_d.cell(r, 14, m).font = f_base
    ws_d.cell(r, 15, f'=SUMIFS({col["GrossAmt"]},{col["InvoiceMonth"]},$N{r},{col["Country"]},$O$5)').number_format = GBP0
    ws_d.cell(r, 16, f'=SUMIFS({col["CreditAmt"]},{col["InvoiceMonth"]},$N{r},{col["Country"]},$O$5)').number_format = GBP0
    ws_d.cell(r, 17, f"=O{r}-P{r}").number_format = GBP0
for cl in "NOPQ": ws_d.column_dimensions[cl].width = 12
DR = (22, 21 + len(months))
chart_month(ws_d, ws_d, "B19", DR, 14, [15, 17], "Gross vs net sales by month (country filter)")
chart_month(ws_d, ws_d, "G19", DR, 14, [16], "Credit value by month (country filter)")
ws_d["B36"] = "Dec 2011 holds only 1-9 Dec. Its credit spike is one same-day reversal: invoice 581483 / C581484, 80,995 x PAPER CRAFT, LITTLE BIRDIE (GBP 168,469.60)."
ws_d["B36"].font = f_note

# =====================================================================================
# Product Review
title(ws_p, "Product Review: rank by gross vs rank by net (full period, merchandise only)",
      "Gross and Credits come from qryProductSummary (included lines grouped by product). Ranks are ROW_NUMBER-style "
      "(ties broken by ProductKey) and are checked against the SQL ranks. RankChange = GrossRank - NetRank; negative = falls after credits.")
ps = lines[lines.Status.eq("Included")].groupby("ProductKey").agg(Gross=("GrossAmt", "sum"), Credits=("CreditAmt", "sum")).reset_index()
ps["Gross"] = ps.Gross.round(2); ps["Credits"] = ps.Credits.round(2)
ps = ps.sort_values(["Gross", "ProductKey"], ascending=[False, True]).reset_index(drop=True)
order = {k: i + 1 for i, k in enumerate(sorted(ps.ProductKey))}
ph = ["ProductKey", "Standard product label (XLOOKUP)", "Gross sales (GBP)", "Credits (GBP)", "Net sales (GBP)",
      "Credit value ratio", "Gross rank", "Net rank", "Rank change", "SQL gross rank", "SQL net rank",
      "Ranks match SQL", "Key sort order"]
hdr(ws_p, 4, 1, ph, [12, 40, 15, 13, 15, 10, 9, 9, 9, 9, 9, 10, 9])
P0 = 5; PN = P0 + len(ps) - 1
rng = lambda c: f"${c}${P0}:${c}${PN}"
for i, r_ in enumerate(ps.itertuples(index=False)):
    r = P0 + i
    ws_p.cell(r, 1, r_.ProductKey).number_format = "@"
    ws_p.cell(r, 2, f'=_xlfn.XLOOKUP(A{r},ProductLookup!$A$2:$A${LKN},ProductLookup!$B$2:$B${LKN},"NOT IN LOOKUP")')
    ws_p.cell(r, 3, float(r_.Gross)).number_format = GBP
    ws_p.cell(r, 4, float(r_.Credits)).number_format = GBP
    ws_p.cell(r, 5, f"=ROUND(C{r}-D{r},2)").number_format = GBP
    ws_p.cell(r, 6, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = PCT
    ws_p.cell(r, 7, f'=COUNTIF({rng("C")},">"&C{r})+COUNTIFS({rng("C")},C{r},{rng("M")},"<"&M{r})+1')
    ws_p.cell(r, 8, f'=COUNTIF({rng("E")},">"&E{r})+COUNTIFS({rng("E")},E{r},{rng("M")},"<"&M{r})+1')
    ws_p.cell(r, 9, f"=G{r}-H{r}").number_format = '+#,##0;-#,##0;0'
    ws_p.cell(r, 10, f"=INDEX(SQL_ProductRank!$I:$I,MATCH(A{r},SQL_ProductRank!$A:$A,0))")
    ws_p.cell(r, 11, f"=INDEX(SQL_ProductRank!$J:$J,MATCH(A{r},SQL_ProductRank!$A:$A,0))")
    ws_p.cell(r, 12, f'=IF(AND(G{r}=J{r},H{r}=K{r}),"Yes","NO")')
    ws_p.cell(r, 13, order[r_.ProductKey])
    for cc in range(1, 14): ws_p.cell(r, cc).font = f_base
ws_p.freeze_panes = "C5"; ws_p.auto_filter.ref = f"A4:M{PN}"
ws_p.conditional_formatting.add(f"I{P0}:I{PN}", CellIsRule(operator="lessThanOrEqual", formula=["-10"], font=Font(name=F, color="C00000", bold=True)))
ws_p.conditional_formatting.add(f"L{P0}:L{PN}", CellIsRule(operator="equal", formula=['"NO"'], fill=PatternFill("solid", fgColor="FFC7CE")))
ws_p["O4"] = "How to read a rank move"; ws_p["O4"].font = f_h2
ws_p["O5"] = ("Example: 21108 FAIRY CAKE FLANNEL ranks 104 on gross but 181 on net. Customer 15749's January invoice 540815 "
              "was credited in full in April (C550456) and re-issued the same day as 550461, so the GBP 6,539.40 line sits in gross twice "
              "and is removed once by the credit. Net is the economic figure; gross double counts the re-bill.")
ws_p["O5"].alignment = Alignment(wrap_text=True, vertical="top"); ws_p["O5"].font = f_base
ws_p.merge_cells("O5:V12"); ws_p.column_dimensions["O"].width = 12

# =====================================================================================
# SQL_Output (static results of sql/*.sql run in SQLite) + SQL_ProductRank
title(ws_q, "SQL_Output: results pasted from the independent SQL report (sql/02-06 run in SQLite 3.53)",
      "Static values. The SQL re-implements every rule from the raw source table, so agreement with the Excel formulas is an independent check.")
def dump(ws, df, r0, c0, label, fmt_map=None):
    ws.cell(r0 - 1, c0, label).font = f_h2
    hdr(ws, r0, c0, list(df.columns))
    for i, row in enumerate(df.itertuples(index=False)):
        for j, v in enumerate(row):
            if isinstance(v, float) and np.isnan(v): v = None
            elif isinstance(v, (np.integer,)): v = int(v)
            elif isinstance(v, (np.floating,)): v = float(v)
            c = ws.cell(r0 + 1 + i, c0 + j, v); c.font = f_base
            if fmt_map and df.columns[j] in fmt_map: c.number_format = fmt_map[df.columns[j]]
    return r0 + 1, r0 + len(df)
money = {k: GBP for k in ["SourceValue", "Gross", "CreditsC", "CreditsNonC", "Credits", "Net", "MoMGrossChange",
                          "MoMNetChange", "CreditValue"]}
money.update({"CreditValueRatio": PCT, "MoMNetPct": PCT})
qa = dump(ws_q, S["rpt_audit"], 5, 1, "rpt_audit: every source line by bucket", money)
qj = dump(ws_q, S["rpt_join_check"], qa[1] + 4, 1, "rpt_join_check: lookup join adds no rows")
qm = dump(ws_q, S["rpt_month"], qj[1] + 4, 1, "rpt_month: monthly totals with LAG month-over-month (Dec 2011 partial)", money)
qt = dump(ws_q, S["rpt_top_credit_invoices"], qm[1] + 4, 1, "rpt_top_credit_invoices: 25 largest credit invoices", money)
for cl, w in zip("ABCDEFGHIJKLMNO", [44, 12, 15, 15, 15, 15, 15, 15, 18, 12, 11, 15, 15, 11, 11]): ws_q.column_dimensions[cl].width = w
pr = S["rpt_product_rank"][["ProductKey", "ProductLabel", "Gross", "Credits", "Net", "CreditLines", "CreditInvoices",
                            "CreditValueRatio", "GrossRank", "NetRank", "RankChange"]]
hdr(ws_qp, 1, 1, list(pr.columns), [12, 40, 14, 13, 14, 9, 9, 9, 9, 9, 9])
for i, row in enumerate(pr.itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        v = None if isinstance(v, float) and np.isnan(v) else (v.item() if hasattr(v, "item") else v)
        c = ws_qp.cell(i, j, v)
        if j == 1: c.number_format = "@"
        if j in (3, 4, 5): c.number_format = GBP
        if j == 8: c.number_format = PCT
ws_qp.freeze_panes = "A2"
SQLM0 = qm[0]  # first data row of rpt_month on SQL_Output; columns: A month ... D Gross, G Credits, H Net
mcols = list(S["rpt_month"].columns)
qcol = lambda name: ws_q.cell(1, mcols.index(name) + 1).column_letter

# =====================================================================================
# Reconciliation
title(ws_r, "Reconciliation report: source lines and monthly totals, Excel vs SQL",
      "Excel = formulas over the Lines sheet (Power Query output). SQL = independent run of sql/*.sql over the raw source. Declared precision: GBP 0.01 (pass if |difference| < 0.005).")
ws_r["A4"] = "A. Line accounting"; ws_r["A4"].font = f_h2
hdr(ws_r, 5, 1, ["Bucket", "Excel lines", "SQL lines", "Difference", "Excel source value (GBP)", "SQL source value (GBP)", "Difference (GBP)"],
    [46, 13, 13, 11, 18, 18, 14])
buckets = [("Included - Sale", "LineClass", "Sale"),
           ("Included - Credit - C cancellation", "LineClass", "Credit - C cancellation"),
           ("Included - Credit - non-C negative", "LineClass", "Credit - non-C negative")] + \
          [(r, "ExclusionReason", r) for r in ["E1 Invalid field", "E2 Bad-debt adjustment (A invoice)",
           "E3 Non-merchandise code", "E4 Zero price, negative qty (stock adjustment)", "E5 Zero price, positive qty",
           "E6 Negative unit price", "E7 Exact repeat of earlier line"]]
aud_rng = f"SQL_Output!$A${qa[0]}:$A${qa[1]}"; audB = f"SQL_Output!$B${qa[0]}:$B${qa[1]}"; audC = f"SQL_Output!$C${qa[0]}:$C${qa[1]}"
for i, (b, cn, v) in enumerate(buckets):
    r = 6 + i
    put(ws_r, r, 1, b, font=f_b)
    put(ws_r, r, 2, f'=COUNTIFS({col[cn]},"{v}")', INT0)
    put(ws_r, r, 3, f'=SUMIFS({audB},{aud_rng},$A{r})', INT0, f_link)
    put(ws_r, r, 4, f"=B{r}-C{r}", INT0)
    put(ws_r, r, 5, f'=SUMIFS({col["LineAmount"]},{col[cn]},"{v}")', GBP)
    put(ws_r, r, 6, f'=SUMIFS({audC},{aud_rng},$A{r})', GBP, f_link)
    put(ws_r, r, 7, f"=ROUND(E{r}-F{r},2)", GBP)
RA1 = 6 + len(buckets)
put(ws_r, RA1, 1, "Total accounted for", font=f_b, fill=fill_sec)
for cidx, fm in zip(range(2, 8), [INT0, INT0, INT0, GBP, GBP, GBP]):
    L_ = ws_r.cell(1, cidx).column_letter
    put(ws_r, RA1, cidx, f"=SUM({L_}6:{L_}{RA1-1})", fm, f_b, fill_sec)
put(ws_r, RA1 + 1, 1, "Source lines in Online Retail.xlsx", font=f_b)
put(ws_r, RA1 + 1, 2, f"=COUNT({col['SourceRow']})", INT0)
put(ws_r, RA1 + 1, 3, f"=INDEX(SQL_Output!$A:$A,{qj[0]})", INT0, f_link)
put(ws_r, RA1 + 1, 4, f"=B{RA1+1}-C{RA1+1}", INT0)
put(ws_r, RA1 + 1, 5, f"=SUM({col['LineAmount']})", GBP)
put(ws_r, RA1 + 2, 1, "Unaccounted lines (source - accounted)", font=f_b)
put(ws_r, RA1 + 2, 2, f"=B{RA1+1}-B{RA1}", INT0, f_b); put(ws_r, RA1 + 2, 3, f"=C{RA1+1}-C{RA1}", INT0, f_b)
put(ws_r, RA1 + 2, 5, f"=ROUND(E{RA1+1}-E{RA1},2)", GBP, f_b)
put(ws_r, RA1 + 3, 1, "Included lines / Excluded lines", font=f_b)
put(ws_r, RA1 + 3, 2, f'=COUNTIFS({col["Status"]},"Included")', INT0); put(ws_r, RA1 + 3, 3, f'=COUNTIFS({col["Status"]},"Excluded")', INT0)
put(ws_r, RA1 + 3, 4, "<- included | excluded (Excel)", font=f_note, b=False)

RB = RA1 + 6
ws_r.cell(RB, 1, "B. Monthly totals: Excel vs SQL").font = f_h2
hdr(ws_r, RB + 1, 1, ["Invoice month", "Excel gross", "SQL gross", "Diff gross", "Excel credits", "SQL credits",
                      "Diff credits", "Excel net", "SQL net", "Diff net", "Pass (all |diff| < 0.005)", "Month status"])
for cl, w in zip("HIJKL", [16, 16, 11, 14, 16]): ws_r.column_dimensions[cl].width = w
for i, m in enumerate(months):
    r = RB + 2 + i; mr = M0 + i; sr = SQLM0 + i
    put(ws_r, r, 1, m, "@", f_b)
    put(ws_r, r, 2, f"='Monthly Pivot'!E{mr}", GBP, f_link)
    put(ws_r, r, 3, f"=SQL_Output!{qcol('Gross')}{sr}", GBP, f_link)
    put(ws_r, r, 4, f"=ROUND(B{r}-C{r},2)", GBP)
    put(ws_r, r, 5, f"='Monthly Pivot'!H{mr}", GBP, f_link)
    put(ws_r, r, 6, f"=SQL_Output!{qcol('Credits')}{sr}", GBP, f_link)
    put(ws_r, r, 7, f"=ROUND(E{r}-F{r},2)", GBP)
    put(ws_r, r, 8, f"='Monthly Pivot'!I{mr}", GBP, f_link)
    put(ws_r, r, 9, f"=SQL_Output!{qcol('Net')}{sr}", GBP, f_link)
    put(ws_r, r, 10, f"=ROUND(H{r}-I{r},2)", GBP)
    put(ws_r, r, 11, f'=IF(AND(ABS(D{r})<0.005,ABS(G{r})<0.005,ABS(J{r})<0.005),"PASS","FAIL")', font=f_b)
    put(ws_r, r, 12, f"='Monthly Pivot'!B{mr}", font=f_link)
    # guard: month labels align
    ws_r.cell(r, 13, f'=IF(SQL_Output!A{sr}=A{r},"","MONTH MISMATCH")').font = Font(name=F, color="C00000")
RBT = RB + 2 + len(months)
put(ws_r, RBT, 1, "Full period", font=f_b, fill=fill_sec)
for cidx in range(2, 11):
    L_ = ws_r.cell(1, cidx).column_letter
    put(ws_r, RBT, cidx, f"=SUM({L_}{RB+2}:{L_}{RBT-1})" if cidx not in (4, 7, 10) else
        f"=ROUND({ws_r.cell(1,cidx-2).column_letter}{RBT}-{ws_r.cell(1,cidx-1).column_letter}{RBT},2)", GBP, f_b, fill_sec)
put(ws_r, RBT, 11, f'=IF(AND(ABS(D{RBT})<0.005,ABS(G{RBT})<0.005,ABS(J{RBT})<0.005),"PASS","FAIL")', font=f_b, fill=fill_sec)
for rr in (f"K{RB+2}:K{RBT}",):
    ws_r.conditional_formatting.add(rr, CellIsRule(operator="equal", formula=['"PASS"'], fill=PatternFill("solid", fgColor="C6EFCE")))
    ws_r.conditional_formatting.add(rr, CellIsRule(operator="equal", formula=['"FAIL"'], fill=PatternFill("solid", fgColor="FFC7CE")))
RC = RBT + 3
ws_r.cell(RC, 1, "C. Value bridge: source value to net sales").font = f_h2
hdr(ws_r, RC + 1, 1, ["Step", "GBP"])
bridge = [("Sum of qty x price, all source lines", f"=E{RA1+1}"),
          ("less: E2 bad-debt adjustments", f"=-E{6+4}"),
          ("less: E3 non-merchandise (postage, manual, fees, discounts, vouchers)", f"=-E{6+5}"),
          ("less: E4/E5 zero-price lines", f"=-(E{6+6}+E{6+7})"),
          ("less: E6 negative unit price", f"=-E{6+8}"),
          ("less: E7 exact repeats", f"=-E{6+9}"),
          ("less: E1 invalid", f"=-E{6+3}"),
          ("Net sales (included lines)", f"=SUM(B{RC+2}:B{RC+8})"),
          ("Net sales per Monthly Pivot", f"='Monthly Pivot'!I{MT}"),
          ("Difference", f"=ROUND(B{RC+9}-B{RC+10},2)")]
for i, (lab, fml) in enumerate(bridge):
    put(ws_r, RC + 2 + i, 1, lab, font=f_b if lab.startswith(("Net sales (inc", "Diff")) else f_base); put(ws_r, RC + 2 + i, 2, fml, GBP)
ws_r.column_dimensions["B"].width = 16
ws_r.freeze_panes = "B6"

# =====================================================================================
# Checks
title(ws_c, "Checks: every test a finance reviewer needs before using the numbers",
      "Each row recalculates. Status is PASS when the actual value meets the expectation. Info rows report facts the reviewer should know.")
hdr(ws_c, 4, 1, ["#", "Check", "Actual", "Expected", "Status", "Where to look"], [4, 62, 16, 16, 10, 46])
nrows_r = f"Reconciliation!$B${RA1+2}"
checks = [
    ("Every source line accounted for (unaccounted lines, Excel)", f"=Reconciliation!B{RA1+2}", 0, "eq", "Reconciliation section A"),
    ("Every source line accounted for (unaccounted lines, SQL)", f"=Reconciliation!C{RA1+2}", 0, "eq", "Reconciliation section A"),
    ("Line counts per bucket: Excel minus SQL (sum of |diff|)", f"=SUMPRODUCT(ABS(Reconciliation!D6:D{RA1-1}))", 0, "eq", "Reconciliation section A"),
    ("Source lines in Lines sheet", f"=Reconciliation!B{RA1+1}", N, "eq", "Lines (SourceRow 2 to " + str(LAST) + ")"),
    ("Included + excluded = source lines", f"=Reconciliation!B{RA1+3}+Reconciliation!C{RA1+3}", N, "eq", "Lines!N:N"),
    ("Product lookup: duplicate keys", f"=SUMPRODUCT(--(COUNTIF(ProductLookup!$A$2:$A${LKN},ProductLookup!$A$2:$A${LKN})>1))", 0, "eq", "ProductLookup"),
    ("Lookup join: lines after join minus source lines (SQL LEFT JOIN)", f"=SQL_Output!C{qj[0]}-SQL_Output!A{qj[0]}", 0, "eq", "SQL_Output rpt_join_check"),
    ("Lookup join: lines with no lookup match (SQL)", f"=SQL_Output!D{qj[0]}", 0, "eq", "SQL_Output rpt_join_check"),
    ("Monthly Excel vs SQL: months failing", f'=COUNTIF(Reconciliation!K{RB+2}:K{RBT-1},"FAIL")', 0, "eq", "Reconciliation section B"),
    ("Full-period gross: Excel minus SQL (GBP)", f"=Reconciliation!D{RBT}", 0, "abs", "Reconciliation section B"),
    ("Full-period credits: Excel minus SQL (GBP)", f"=Reconciliation!G{RBT}", 0, "abs", "Reconciliation section B"),
    ("Full-period net: Excel minus SQL (GBP)", f"=Reconciliation!J{RBT}", 0, "abs", "Reconciliation section B"),
    ("Value bridge difference (GBP)", f"=Reconciliation!B{RC+11}", 0, "abs", "Reconciliation section C"),
    ("Dashboard (All/All) gross equals Monthly Pivot gross", f"=IF(AND(Dashboard!C4=\"All\",Dashboard!C5=\"All\"),ROUND(Dashboard!B8-'Monthly Pivot'!E{MT},2),0)", 0, "abs", "Dashboard, Monthly Pivot (set both filters to All)"),
    ("Country table total equals month table total (net)", f"=ROUND('Monthly Pivot'!F{CT}-'Monthly Pivot'!I{MT},2)", 0, "abs", "Monthly Pivot"),
    ("Product Review gross equals Lines gross", f"=ROUND(SUM('Product Review'!C{P0}:C{PN})-'Monthly Pivot'!E{MT},2)", 0, "abs", "Product Review col C"),
    ("Product Review credits equal Lines credits", f"=ROUND(SUM('Product Review'!D{P0}:D{PN})-'Monthly Pivot'!H{MT},2)", 0, "abs", "Product Review col D"),
    ("Product ranks that differ from SQL ROW_NUMBER ranks", f'=COUNTIF(\'Product Review\'!L{P0}:L{PN},"NO")', 0, "eq", "Product Review col L"),
    ("C-prefixed lines with positive quantity", f'=COUNTIFS({col["IsCInvoice"]},"Y",{col["Quantity"]},">0")', 0, "eq", "Lines"),
    ("Included lines with zero or negative unit price", f'=COUNTIFS({col["Status"]},"Included",{col["UnitPrice"]},"<=0")', 0, "eq", "Lines"),
    ("Lines with zero quantity", f'=COUNTIFS({col["Quantity"]},0)', 0, "eq", "Lines"),
    ("Earliest invoice date", f"=MIN({col['InvoiceDate']})", "2010-12-01", "date_lo", "Lines!G:G"),
    ("Latest invoice date", f"=MAX({col['InvoiceDate']})", "2011-12-09", "date_hi", "Lines!G:G"),
    ("Included lines with a blank description (kept; label from lookup)", f'=COUNTIFS({col["Status"]},"Included",{col["Description"]},"")', "info", "info", "Lines!E:E"),
    ("Included lines with no CustomerID (kept, not excluded)", f'=COUNTIFS({col["Status"]},"Included",{col["CustomerID"]},"")', "info", "info", "Lines!I:I"),
    ("Included negative lines that are NOT C-prefixed (reported separately)", f'=COUNTIFS({col["LineClass"]},"Credit - non-C negative")', "info", "info", "Exceptions section 1"),
    ("Source negative non-C lines (all zero price, excluded as E4)", f'=COUNTIFS({col["IsCInvoice"]},"N",{col["Quantity"]},"<0")', "info", "info", "Exceptions section 1"),
    ("Credit value ratio, full period", f"='Monthly Pivot'!J{MT}", "info", "info", "Monthly Pivot"),
    ("Credit value ratio, complete months only", f"='Monthly Pivot'!J{MT+1}", "info", "info", "Monthly Pivot"),
]
for i, (lab, fml, exp, kind, where) in enumerate(checks):
    r = 5 + i
    put(ws_c, r, 1, i + 1); put(ws_c, r, 2, lab)
    fm = INT0
    if "(GBP)" in lab or "equals" in lab or "equal " in lab: fm = '#,##0.00;-#,##0.00;0.00'
    if "date" in lab: fm = "yyyy-mm-dd hh:mm"
    if "ratio" in lab: fm = PCT
    put(ws_c, r, 3, fml, fm)
    if kind == "eq": put(ws_c, r, 4, exp, INT0); st = f'=IF(C{r}=D{r},"PASS","FAIL")'
    elif kind == "abs": put(ws_c, r, 4, "< 0.005"); st = f'=IF(ABS(C{r})<0.005,"PASS","FAIL")'
    elif kind == "date_lo": put(ws_c, r, 4, ">= " + exp); st = f'=IF(C{r}>=DATE(2010,12,1),"PASS","FAIL")'
    elif kind == "date_hi": put(ws_c, r, 4, "< 2011-12-10"); st = f'=IF(C{r}<DATE(2011,12,10),"PASS","FAIL")'
    else: put(ws_c, r, 4, "(info)"); st = "INFO"
    put(ws_c, r, 5, st, font=f_b); put(ws_c, r, 6, where, font=f_note)
CE = 5 + len(checks) - 1
ws_c.conditional_formatting.add(f"E5:E{CE}", CellIsRule(operator="equal", formula=['"PASS"'], fill=PatternFill("solid", fgColor="C6EFCE")))
ws_c.conditional_formatting.add(f"E5:E{CE}", CellIsRule(operator="equal", formula=['"FAIL"'], fill=PatternFill("solid", fgColor="FFC7CE")))
put(ws_c, CE + 2, 2, "Overall", font=f_b)
put(ws_c, CE + 2, 5, f'=IF(COUNTIF(E5:E{CE},"FAIL")=0,"ALL PASS",COUNTIF(E5:E{CE},"FAIL")&" FAIL")', font=f_b)
ws_c.freeze_panes = "A5"

# =====================================================================================
# Exceptions
title(ws_e, "Exceptions: what was left out, and products whose ranking changes after credits",
      "Section 1 counts every excluded line by reason. Section 2 is the product exception list (SQL output, cross-checked to Lines). Section 3 lists the largest credit invoices.")
ws_e["A4"] = "1. Excluded and special lines"; ws_e["A4"].font = f_h2
hdr(ws_e, 5, 1, ["Reason", "Handling rule", "Lines", "Source value (GBP)", "Example source rows"], [44, 70, 11, 16, 30])
rules = {
    "E1 Invalid field": "Missing key, zero quantity, missing price or date outside 1 Dec 2010-9 Dec 2011. None found.",
    "E2 Bad-debt adjustment (A invoice)": "Invoices A563185-7, stock code B 'Adjust bad debt'. Accounting entries, not sales; one carries a negative price.",
    "E3 Non-merchandise code": "POST, DOT (postage), M (manual), C2 (carriage), D (discount), S (samples), BANK CHARGES, AMAZONFEE, CRUK, gift vouchers. Reported here, not in merchandise sales.",
    "E4 Zero price, negative qty (stock adjustment)": "All 1,336 negative non-C lines in the source are zero-price stock write-offs (damaged, lost, etc.). Value GBP 0, so no credit value.",
    "E5 Zero price, positive qty": "Free or placeholder lines with no value. Blank descriptions fall here: all 1,454 blank-description lines have zero price.",
    "E6 Negative unit price": "Only on the bad-debt lines, which E2 catches first.",
    "E7 Exact repeat of earlier line": "All 8 source fields identical to an earlier row (same invoice, item, qty, price, time, customer). First occurrence kept; repeats excluded.",
}
for i, (k, v) in enumerate(rules.items()):
    r = 6 + i
    ex = lines[lines.ExclusionReason.eq(k)].SourceRow.head(3).tolist()
    put(ws_e, r, 1, k, font=f_b); c = put(ws_e, r, 2, v); c.alignment = Alignment(wrap_text=True, vertical="top")
    put(ws_e, r, 3, f'=COUNTIFS({col["ExclusionReason"]},$A{r})', INT0)
    put(ws_e, r, 4, f'=SUMIFS({col["LineAmount"]},{col["ExclusionReason"]},$A{r})', GBP)
    put(ws_e, r, 5, ", ".join(map(str, ex)) if ex else "none")
    ws_e.row_dimensions[r].height = 38
put(ws_e, 13, 1, "Total excluded", font=f_b, fill=fill_sec); put(ws_e, 13, 2, "", fill=fill_sec)
put(ws_e, 13, 3, "=SUM(C6:C12)", INT0, f_b, fill_sec); put(ws_e, 13, 4, "=SUM(D6:D12)", GBP, f_b, fill_sec); put(ws_e, 13, 5, "", fill=fill_sec)
ws_e["A14"] = ("Missing CustomerID is never an exclusion reason on its own. Repeats can be genuine double scans; their value is shown so finance can choose otherwise.")
ws_e["A14"].font = f_note

E2r = 17
ws_e.cell(E2r - 1, 1, "2. Product exception list: product x country where credits change the ranking materially").font = f_h2
ws_e.cell(E2r, 1, "Rule: credit value >= GBP 250 AND credit value ratio >= 10% AND rank inside the country moves >= 10 places. "
                  "Amount and ratio are both required so a tiny sales base does not dominate. Ratio > 100% = credits for goods invoiced to that country before or outside the period.").font = f_note
eh = ["Country", "ProductKey", "Product (XLOOKUP)", "Gross sales (GBP)", "Credit value (GBP)", "Net sales (GBP)",
      "Credit value ratio", "Gross rank in country", "Net rank in country", "Rank change", "Products in country",
      "Credit lines", "Credit invoices", "Excel gross check", "Excel credit check", "Diff"]
hdr(ws_e, E2r + 1, 1, eh)
for cl, w in zip("FGHIJKLMNOP", [15, 10, 10, 10, 9, 10, 8, 30, 14, 14, 9]): ws_e.column_dimensions[cl].width = w
ex_df = S["rpt_product_exceptions"]
for i, r_ in enumerate(ex_df.itertuples(index=False)):
    r = E2r + 2 + i
    vals = [r_.Country, r_.ProductKey, None, float(r_.Gross), float(r_.Credits), float(r_.Net), float(r_.CreditValueRatio),
            int(r_.GrossRankInCountry), int(r_.NetRankInCountry), int(r_.RankChange), int(r_.ProductsInCountry),
            int(r_.CreditLines), r_.CreditInvoiceList]
    for j, v in enumerate(vals, start=1):
        c = put(ws_e, r, j, v);
        if j in (4, 5, 6): c.number_format = GBP
        if j == 7: c.number_format = PCT
        if j == 10: c.number_format = '+#,##0;-#,##0;0'
        if j == 2: c.number_format = "@"
    ws_e.cell(r, 3, f'=_xlfn.XLOOKUP(B{r},ProductLookup!$A$2:$A${LKN},ProductLookup!$B$2:$B${LKN},"NOT IN LOOKUP")')
    put(ws_e, r, 14, f'=SUMIFS({col["GrossAmt"]},{col["ProductKey"]},$B{r},{col["Country"]},$A{r})', GBP)
    put(ws_e, r, 15, f'=SUMIFS({col["CreditAmt"]},{col["ProductKey"]},$B{r},{col["Country"]},$A{r})', GBP)
    put(ws_e, r, 16, f"=ROUND(N{r}-D{r},2)+ROUND(O{r}-E{r},2)", GBP)
EXN = E2r + 1 + len(ex_df)
ws_e.conditional_formatting.add(f"J{E2r+2}:J{EXN}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
E3r = EXN + 4
ws_e.cell(E3r - 1, 1, "3. Largest credit invoices (trace to Lines via SourceRow)").font = f_h2
tc = S["rpt_top_credit_invoices"]
hdr(ws_e, E3r, 1, list(tc.columns))
for i, row in enumerate(tc.itertuples(index=False)):
    for j, v in enumerate(row, start=1):
        v = None if isinstance(v, float) and np.isnan(v) else (v.item() if hasattr(v, "item") else v)
        c = put(ws_e, E3r + 1 + i, j, v)
        if j == 6: c.number_format = GBP
ws_e.freeze_panes = "A4"

# =====================================================================================
# Recon Sample (XLOOKUP)
title(ws_s, "Recon Sample: invoice lines with the standardized product label brought in by XLOOKUP",
      "Columns E-F use XLOOKUP against ProductLookup (one row per key), so the lookup can never add rows. Columns H-K read the line back from Lines by SourceRow.")
sh = ["SourceRow", "InvoiceNo", "StockCode", "Source description", "Standard label (XLOOKUP)", "Category (XLOOKUP)",
      "Why sampled", "LineAmount (from Lines)", "LineClass (from Lines)", "Gross (from Lines)", "Credit (from Lines)", "Country"]
hdr(ws_s, 4, 1, sh, [10, 10, 10, 36, 36, 16, 34, 14, 22, 13, 13, 15])
samp = []
for inv in ["540815", "540818", "C550456", "550461"]:
    samp += [(r, "Handoff: customer 15749 re-bill") for r in lines[lines.InvoiceNo.eq(inv)].SourceRow]
samp += [(r, "Largest same-day reversal (Dec 2011)") for r in lines[lines.InvoiceNo.isin(["581483", "C581484"]) & lines.ProductKey.eq("23843")].SourceRow]
samp += [(r, "Second-largest reversal (Jan 2011)") for r in lines[lines.InvoiceNo.isin(["541431", "C541433"])].SourceRow]
desc_var = lines[lines.ProductKey.isin(lk[lk.SourceDescVariants > 1].ProductKey) & lines.Status.eq("Included")]
samp += [(r, "Key with several source descriptions") for r in desc_var.sample(10, random_state=7).SourceRow]
samp += [(r, "Lower-case stock code in source") for r in lines[lines.StockCode.str.contains("[a-z]") & lines.Status.eq("Included")].sample(5, random_state=7).SourceRow]
samp += [(r, "Blank description (excluded, zero price)") for r in lines[lines.Description.isna()].head(3).SourceRow]
samp += [(r, "Random included line") for r in lines[lines.Status.eq("Included")].sample(25, random_state=11).SourceRow]
li = lines.set_index("SourceRow")
for i, (sr, why) in enumerate(samp):
    r = 5 + i; x = li.loc[sr]
    put(ws_s, r, 1, int(sr)); put(ws_s, r, 2, x.InvoiceNo, "@"); put(ws_s, r, 3, x.StockCode, "@")
    put(ws_s, r, 4, None if pd.isna(x.Description) else x.Description)
    put(ws_s, r, 5, f'=_xlfn.XLOOKUP(UPPER(TRIM(C{r})),ProductLookup!$A$2:$A${LKN},ProductLookup!$B$2:$B${LKN},"NOT IN LOOKUP")')
    put(ws_s, r, 6, f'=_xlfn.XLOOKUP(UPPER(TRIM(C{r})),ProductLookup!$A$2:$A${LKN},ProductLookup!$C$2:$C${LKN},"NOT IN LOOKUP")')
    put(ws_s, r, 7, why, font=f_note)
    put(ws_s, r, 8, f"=INDEX({col['LineAmount']},$A{r})", GBP)
    put(ws_s, r, 9, f"=INDEX({col['LineClass']},$A{r})")
    put(ws_s, r, 10, f"=INDEX({col['GrossAmt']},$A{r})", GBP)
    put(ws_s, r, 11, f"=INDEX({col['CreditAmt']},$A{r})", GBP)
    put(ws_s, r, 12, f"=INDEX({col['Country']},$A{r})")
SN = 4 + len(samp)
put(ws_s, SN + 2, 1, "Sample lines", font=f_b); put(ws_s, SN + 2, 4, f"=COUNT(A5:A{SN})", INT0)
put(ws_s, SN + 3, 1, "Rows after lookup", font=f_b); put(ws_s, SN + 3, 4, f'=COUNTA(G5:G{SN})', INT0)
put(ws_s, SN + 4, 1, "Re-bill check: C550456 credit vs 540815+540818 sales", font=f_b)
put(ws_s, SN + 4, 4, f'=SUMIFS({col["CreditAmt"]},{col["InvoiceNo"]},"C550456")-SUMIFS({col["GrossAmt"]},{col["InvoiceNo"]},"540815")-SUMIFS({col["GrossAmt"]},{col["InvoiceNo"]},"540818")', GBP)
ws_s.freeze_panes = "B5"

# =====================================================================================
# Notes + PowerQuery_M
title(ws_n, "Notes: scope, definitions and rules", "Read this before using the numbers.")
notes = [
    ("Source", "UCI Machine Learning Repository, Online Retail (id 352): https://archive.ics.uci.edu/dataset/352/online-retail. 541,909 invoice lines, UK online retailer, 1 Dec 2010-9 Dec 2011. Amounts in GBP."),
    ("Grain", "One row = one invoice line. SourceRow = row number in Online Retail.xlsx (header is row 1) and on the Lines sheet."),
    ("Text keys", "InvoiceNo, StockCode, ProductKey and CustomerID are stored as text so leading letters and zeros are never lost."),
    ("ProductKey", "UPPER(TRIM(StockCode)). The source mixes cases (e.g. 15056bl / 15056BL), giving 4,070 raw codes and 3,958 keys."),
    ("Line amount", "Quantity x UnitPrice, rounded to 3 decimals only to clear floating-point noise (prices have at most 3 decimals)."),
    ("Gross sales", "Sum of line amount for included lines with positive quantity on a non-C invoice."),
    ("Credits and negative adjustments", "Absolute value of included lines with negative quantity. Split into C-prefixed cancellations (source-designated) and negative non-C lines. After exclusions the non-C bucket is GBP 0: every negative non-C source line has a zero price."),
    ("Net sales", "Gross sales minus credits."),
    ("Credit value ratio", "Credits / gross sales for the same slice. A value ratio, not a return rate: the data does not reliably link each credit to its original sale, so credits can fall in a later month or exceed gross for a small slice."),
    ("Exclusions", "Applied in order E1-E7; each line gets the first reason that applies. See Exceptions section 1. Missing CustomerID never excludes a line."),
    ("December 2011", "Covers 1-9 Dec only. Flagged 'Partial' and left out of month-over-month comparisons and the 'complete months' total."),
    ("Product lookup", "ProductLookup has exactly one row per ProductKey (checked). Label = most frequent cleaned description for the key."),
    ("Precision", "Excel and SQL totals reconcile when |difference| < GBP 0.005 (i.e. to the penny)."),
    ("Ranks", "ROW_NUMBER style: descending by value, ties broken by ProductKey. Full period, merchandise only. RankChange = GrossRank - NetRank."),
    ("Refresh", "The Lines and ProductLookup sheets are the output of the Power Query queries on the PowerQuery_M sheet (also in the powerquery/ folder). Set SourceFilePath, then Data > Refresh All. Formulas use whole-column references so a reload keeps them working."),
    ("Colour code", "Blue on yellow = input (Dashboard filters). Green = link to another sheet. Black = formula."),
]
hdr(ws_n, 4, 1, ["Topic", "Detail"], [26, 120])
for i, (a, b) in enumerate(notes):
    put(ws_n, 5 + i, 1, a, font=f_b); c = put(ws_n, 5 + i, 2, b); c.alignment = Alignment(wrap_text=True, vertical="top")
title(ws_pq, "Power Query M (paste each into Data > Get Data > Blank Query > Advanced Editor, named as shown)", "Same text as the .pq files delivered with the workbook.")
r = 4
for fn in ["SourceFilePath", "qryLines", "qryProductLookup", "qryProductSummary"]:
    ws_pq.cell(r, 1, f"Query: {fn}").font = f_h2; r += 1
    for ln in open(f"{REPO}/powerquery/{fn}.pq").read().splitlines():
        ws_pq.cell(r, 1, ln).font = Font(name="Consolas", size=9); r += 1
    r += 1
ws_pq.column_dimensions["A"].width = 150

for ws in wb.worksheets:
    ws.sheet_properties.tabColor = {"Dashboard": "1F3864", "Monthly Pivot": "2E75B6", "Product Review": "2E75B6",
                                     "Checks": "00B050", "Exceptions": "C00000", "Reconciliation": "00B050"}.get(ws.title)
wb.save(OUT + ".tmp.xlsx")

# =====================================================================================
# Stream the 541,909 Lines rows straight into the sheet XML (memory-light)
idx = wb.sheetnames.index("Lines") + 1
z = zipfile.ZipFile(OUT + ".tmp.xlsx")
sheet_xml = z.read(f"xl/worksheets/sheet{idx}.xml").decode()
row2 = re.search(r'<row r="2".*?</row>', sheet_xml, re.S).group(0)
styles = re.findall(r'<c r="([A-S])2"[^>]*?s="(\d+)"', row2)
sid = dict(styles)
head, rest = sheet_xml.split("<sheetData>")
_, tail = rest.split("</sheetData>")
row1 = re.search(r'<row r="1".*?</row>', sheet_xml, re.S).group(0)
head = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:S{LAST}"/>', head)
letters = "ABCDEFGHIJKLMNOPQRS"
epoch = pd.Timestamp("1899-12-30")
names_ = z.namelist()
HAS_SST = "xl/sharedStrings.xml" in names_
sst_xml = z.read("xl/sharedStrings.xml").decode() if HAS_SST else '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>'
if not HAS_SST: sst_xml = sst_xml.replace("></sst>", "><si></si></sst>").replace("<si></si>", "")
sst_items = re.findall(r"<si>.*?</si>", sst_xml, re.S)
sst_new = []; sst_idx = {}
def tcell(ref, s, v):
    if v is None or (isinstance(v, float) and np.isnan(v)) or v == "": return ""
    v = str(v); k = sst_idx.get(v)
    if k is None:
        k = len(sst_items) + len(sst_new); sst_idx[v] = k
        sst_new.append(f'<si><t xml:space="preserve">{escape(v)}</t></si>')
    return f'<c r="{ref}" s="{s}" t="s"><v>{k}</v></c>'
def ncell(ref, s, v):
    return f'<c r="{ref}" s="{s}"><v>{repr(float(v)) if not float(v).is_integer() else int(v)}</v></c>'
serial = ((lines.InvoiceDate - epoch).dt.total_seconds() / 86400).round(8).values
cust = lines.CustomerID.astype("Int64").astype(str).replace("<NA>", "").values
text_cols = {"InvoiceNo", "StockCode", "ProductKey", "Description", "Country", "InvoiceMonth", "Status", "ExclusionReason", "LineClass"}
arrs = {c: lines[c].values for c in lines_cols if c in lines.columns}
arrs["IsCInvoice"] = np.where(lines.IsCInvoice.values, "Y", "N")
tmpx = OUT + ".sheet.xml"
with open(tmpx, "w", encoding="utf-8") as fh:
    fh.write(head + "<sheetData>" + row1)
    for i in range(N):
        rn = i + 2; parts = [f'<row r="{rn}">']
        for j, c in enumerate(lines_cols):
            ref = f"{letters[j]}{rn}"; s = sid[letters[j]]
            if c == "InvoiceDate": parts.append(f'<c r="{ref}" s="{s}"><v>{serial[i]}</v></c>')
            elif c == "CustomerID": parts.append(tcell(ref, s, cust[i]))
            elif c in text_cols or c == "IsCInvoice": parts.append(tcell(ref, s, arrs[c][i]))
            else: parts.append(ncell(ref, s, arrs[c][i]))
        parts.append("</row>"); fh.write("".join(parts))
    fh.write("</sheetData>" + tail)
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zo:
    for item in z.infolist():
        if item.filename == f"xl/worksheets/sheet{idx}.xml":
            zo.write(tmpx, item.filename)
        elif item.filename == "xl/sharedStrings.xml":
            tot = len(sst_items) + len(sst_new)
            head_ = re.sub(r'(count|uniqueCount)="\d+"', lambda m: f'{m.group(1)}="{tot}"', sst_xml.split("<si>")[0])
            zo.writestr(item, head_ + "".join(sst_items) + "".join(sst_new) + "</sst>")
        elif item.filename == "[Content_Types].xml" and not HAS_SST:
            ct = z.read(item.filename).decode().replace("</Types>",
                 '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
            zo.writestr(item, ct)
        elif item.filename == "xl/_rels/workbook.xml.rels" and not HAS_SST:
            rl = z.read(item.filename).decode().replace("</Relationships>",
                 '<Relationship Id="rIdSST1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
            zo.writestr(item, rl)
        else:
            zo.writestr(item, z.read(item.filename))
    if not HAS_SST:
        tot = len(sst_new)
        zo.writestr("xl/sharedStrings.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{tot}" uniqueCount="{tot}">' + "".join(sst_new) + "</sst>")
z.close(); os.remove(tmpx); os.remove(OUT + ".tmp.xlsx")
print("built", OUT, os.path.getsize(OUT) / 1e6, "MB")
