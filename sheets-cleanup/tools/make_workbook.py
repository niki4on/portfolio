"""Builds orders_cleanup_demo.xlsx: a FICTIONAL dirty order export plus formulas that clean it, flag duplicates and summarise."""
import random, datetime as dt, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter as L

random.seed(7)
customers = ["Anna de Vries", "Bram Jansen", "Chloe Peeters", "Daan Visser", "Eva Bakker", "Finn Smit", "Giulia Rossi", "Hugo Meijer", "Isa Mulder", "Jonas Koch", "Kim Dekker", "Lars Berg"]
products = {"Notebook A5": 6.5, "Desk lamp": 24.9, "USB hub": 18.0, "Ceramic mug": 9.5, "Tote bag": 12.0, "Wall planner": 15.5}
countries = {"NL": ["NL", "nl", "Netherlands", " NL"], "DE": ["DE", "Germany", "de"], "BE": ["BE", "Belgium"]}
statuses = ["Shipped", "shipped ", "SHIPPED", "Delivered", "delivered", "Pending", "Cancelled", "canceled"]
rows = []
oid = 1000
start = dt.date(2026, 1, 5)
for i in range(110):
    oid += 1
    c = random.choice(customers); p = random.choice(list(products)); q = random.randint(1, 6)
    d = start + dt.timedelta(days=random.randint(0, 150)); price = products[p]
    ds = d.isoformat() if random.random() < .5 else d.strftime("%d/%m/%Y")
    ps = random.choice([f"{price:.2f}", f"{price:.2f}".replace(".", ","), "€" + f"{price:.2f}".replace(".", ","), f"{price:.2f} EUR"])
    qs = str(q) if random.random() < .8 else f"{q} pcs"
    cs = random.choice([c, c.upper(), "  " + c, c.lower() + " "])
    em = c.split()[0].lower() + "." + c.split()[-1].lower() + "@example.test"
    em = random.choice([em, em.upper(), " " + em])
    idt = random.choice([f"ORD-{oid}", f"ord-{oid}", f"ORD-{oid} "])
    ct = random.choice([x for v in countries.values() for x in v])
    rows.append([idt, cs, em, ds, p, qs, ps, random.choice(statuses), ct])
dups = random.sample(range(len(rows)), 9)
for k in dups:
    r = list(rows[k]); r[0] = r[0].upper().strip() if k % 2 else r[0]; rows.append(r)
random.shuffle(rows)
for pos in (12, 47, 90): rows.insert(pos, [None] * 9)

wb = Workbook(); ws = wb.active; ws.title = "Raw"
hdr = ["Order ID", "Customer", "Email", "Order date (text)", "Product", "Qty (text)", "Unit price (text)", "Status", "Country"]
ws.append(hdr)
for r in rows: ws.append(r)
for c in range(1, 10):
    ws.cell(1, c).font = Font(bold=True, color="FFFFFF"); ws.cell(1, c).fill = PatternFill("solid", fgColor="7F1D1D")
    ws.column_dimensions[L(c)].width = [14, 20, 32, 17, 14, 10, 16, 12, 13][c - 1]
for row in ws.iter_rows(min_row=2, max_col=9):
    for cell in row: cell.number_format = "@"
N = len(rows) + 1  # last data row

cl = wb.create_sheet("Clean")
ch = ["Order ID", "Customer", "Email", "Order date", "Month", "Product", "Qty", "Unit price EUR", "Status", "Country", "Duplicate check", "Line total EUR"]
cl.append(ch)
for r in range(2, N + 1):
    blank = f'Raw!A{r}=""'
    f = {
        1: f'=IF({blank},"",UPPER(SUBSTITUTE(Raw!A{r}," ","")))',
        2: f'=IF({blank},"",PROPER(TRIM(Raw!B{r})))',
        3: f'=IF({blank},"",LOWER(TRIM(Raw!C{r})))',
        4: f'=IF({blank},"",IF(ISNUMBER(FIND("-",TRIM(Raw!D{r}))),DATE(VALUE(LEFT(TRIM(Raw!D{r}),4)),VALUE(MID(TRIM(Raw!D{r}),6,2)),VALUE(MID(TRIM(Raw!D{r}),9,2))),DATE(VALUE(RIGHT(TRIM(Raw!D{r}),4)),VALUE(MID(TRIM(Raw!D{r}),4,2)),VALUE(LEFT(TRIM(Raw!D{r}),2)))))',
        5: f'=IF({blank},"",YEAR(D{r})*100+MONTH(D{r}))',
        6: f'=IF({blank},"",TRIM(Raw!E{r}))',
        7: f'=IF({blank},"",VALUE(LEFT(TRIM(Raw!F{r}),FIND(" ",TRIM(Raw!F{r})&" ")-1)))',
        8: f'=IF({blank},"",_xlfn.NUMBERVALUE(TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER(TRIM(Raw!G{r})),"€",""),"EUR",""),",",".")),"."))',
        9: f'=IF({blank},"",IF(LEFT(UPPER(TRIM(Raw!H{r})),3)="CAN","Cancelled",PROPER(TRIM(Raw!H{r}))))',
        10: f'=IF({blank},"",IF(OR(UPPER(TRIM(Raw!I{r}))="NL",UPPER(TRIM(Raw!I{r}))="NETHERLANDS"),"NL",IF(OR(UPPER(TRIM(Raw!I{r}))="DE",UPPER(TRIM(Raw!I{r}))="GERMANY"),"DE","BE")))',
        11: f'=IF({blank},"blank row",IF(COUNTIF($A$2:A{r},A{r})>1,"duplicate","ok"))',
        12: f'=IF(AND(K{r}="ok",I{r}<>"Cancelled"),G{r}*H{r},0)',
    }
    for c, v in f.items(): cl.cell(r, c, v)
    cl.cell(r, 4).number_format = "yyyy-mm-dd"; cl.cell(r, 8).number_format = "0.00"; cl.cell(r, 12).number_format = "0.00"
for c in range(1, 13):
    cl.cell(1, c).font = Font(bold=True, color="FFFFFF"); cl.cell(1, c).fill = PatternFill("solid", fgColor="14532D")
    cl.column_dimensions[L(c)].width = [13, 18, 30, 12, 9, 14, 6, 13, 11, 9, 15, 13][c - 1]
cl.freeze_panes = "A2"

sm = wb.create_sheet("Summary")
rng = lambda col: f"Clean!${col}$2:${col}${N}"
sm["A1"] = "Orders report (FICTIONAL data)"; sm["A1"].font = Font(bold=True, size=14)
kp = [("Raw rows (incl. blank)", f"=ROWS(Raw!A2:A{N})"),
      ("Blank rows removed", f'=COUNTIF({rng("K")},"blank row")'),
      ("Duplicate orders removed", f'=COUNTIF({rng("K")},"duplicate")'),
      ("Unique orders", f'=COUNTIF({rng("K")},"ok")'),
      ("Cancelled orders (unique)", f'=COUNTIFS({rng("K")},"ok",{rng("I")},"Cancelled")'),
      ("Valid orders", "=B6-B7"),
      ("Revenue EUR", f'=SUM({rng("L")})'),
      ("Average order value EUR", '=IF(B8=0,0,B9/B8)')]
for i, (k, v) in enumerate(kp, start=3): sm.cell(i, 1, k); sm.cell(i, 2, v)
sm["B9"].number_format = "0.00"; sm["B10"].number_format = "0.00"
months = [202601, 202602, 202603, 202604, 202605, 202606]
sm["D2"] = "Month"; sm["E2"] = "Revenue EUR"; sm["F2"] = "Valid orders"
for i, m in enumerate(months, start=3):
    sm.cell(i, 4, m); sm.cell(i, 5, f'=SUMIFS({rng("L")},{rng("E")},D{i})'); sm.cell(i, 6, f'=COUNTIFS({rng("E")},D{i},{rng("K")},"ok",{rng("I")},"<>Cancelled")')
    sm.cell(i, 5).number_format = "0.00"
sm["A13"] = "Product"; sm["B13"] = "Revenue EUR"; sm["C13"] = "Units"
for i, p in enumerate(products, start=14):
    sm.cell(i, 1, p); sm.cell(i, 2, f'=SUMIFS({rng("L")},{rng("F")},A{i})'); sm.cell(i, 3, f'=SUMIFS({rng("G")},{rng("F")},A{i},{rng("K")},"ok",{rng("I")},"<>Cancelled")')
    sm.cell(i, 2).number_format = "0.00"
sm["A22"] = "Customer"; sm["B22"] = "Revenue EUR"; sm["C22"] = "Rank"
for i, c in enumerate(customers, start=23):
    sm.cell(i, 1, c); sm.cell(i, 2, f'=SUMIFS({rng("L")},{rng("B")},A{i})'); sm.cell(i, 3, f"=RANK(B{i},$B$23:$B${22+len(customers)})"); sm.cell(i, 2).number_format = "0.00"
sm["A36"] = "Check: sum of products = revenue"; sm["B36"] = '=IF(ABS(SUM(B14:B19)-B9)<0.005,"OK","MISMATCH")'
sm["A37"] = "Check: sum of months = revenue"; sm["B37"] = '=IF(ABS(SUM(E3:E8)-B9)<0.005,"OK","MISMATCH")'
for c in ("A2", "D2", "E2", "F2", "A13", "B13", "C13", "A22", "B22", "C22"): sm[c].font = Font(bold=True)
sm.column_dimensions["A"].width = 30; sm.column_dimensions["B"].width = 14; sm.column_dimensions["D"].width = 10; sm.column_dimensions["E"].width = 13; sm.column_dimensions["F"].width = 13
bc = BarChart(); bc.title = "Revenue by month (EUR)"; bc.height = 7; bc.width = 13
bc.add_data(Reference(sm, min_col=5, min_row=2, max_row=8), titles_from_data=True); bc.set_categories(Reference(sm, min_col=4, min_row=3, max_row=8)); bc.legend = None
sm.add_chart(bc, "H2")
for s in (ws, cl, sm):
    s.page_setup.orientation = "landscape"; s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0; s.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(sys.argv[1])
import json; json.dump({"rows": rows, "months": months, "products": list(products), "customers": customers}, open(sys.argv[2], "w"))
