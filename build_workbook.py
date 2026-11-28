"""
build_workbook.py
Reads the CSVs in ./data and builds the Excel workbook with live formulas.

Run:  python build_workbook.py
Then: python recalc step is only needed if you want cached values (see README).
"""
import csv
from datetime import date, datetime, time, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT = "Claims_Query_Tracker_SLA_Dashboard.xlsx"
AS_OF = date(2026, 11, 27)

# ---------- styles ----------
FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_title = Font(name=FONT, size=18, bold=True, color="1F3864")
f_sub = Font(name=FONT, size=10, italic=True, color="595959")
f_section = Font(name=FONT, size=12, bold=True, color="1F3864")
f_input = Font(name=FONT, size=10, color="0000FF")
f_kpi = Font(name=FONT, size=18, bold=True, color="1F3864")
f_kpi_lbl = Font(name=FONT, size=9, bold=True, color="595959")

fill_head = PatternFill("solid", fgColor="1F3864")
fill_calc = PatternFill("solid", fgColor="7F7F7F")      # header of formula columns
fill_kpi = PatternFill("solid", fgColor="EAF0FA")
fill_input = PatternFill("solid", fgColor="FFFF99")
fill_band = PatternFill("solid", fgColor="F5F7FB")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
wrap_top = Alignment(vertical="top", wrap_text=True)


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        rows = list(csv.reader(f))
    return rows[0], rows[1:]


def style_header(ws, row, ncols, fill=fill_head, start_col=1):
    for c in range(start_col, start_col + ncols):
        cell = ws.cell(row=row, column=c)
        cell.font = f_head
        cell.fill = fill
        cell.alignment = center
        cell.border = border


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


wb = Workbook()

# =====================================================================
# Load data
# =====================================================================
sla_h, sla_rows = read_csv("data/sla_targets.csv")
kb_h, kb_rows = read_csv("data/knowledge_base.csv")
case_h, case_rows = read_csv("data/case_log.csv")
cb_h, cb_rows = read_csv("data/callbacks.csv")

N = len(case_rows)             # cases
LAST = N + 1                   # last data row in Case_Log
NC = len(sla_rows)             # categories
NCB = len(cb_rows)
CB_LAST = NCB + 1

agents = sorted({r[7] for r in case_rows})
# order categories by volume so the dashboard reads top-down
vol = {}
for r in case_rows:
    vol[r[5]] = vol.get(r[5], 0) + 1
cat_order = sorted([r[0] for r in sla_rows], key=lambda c: -vol.get(c, 0))

# =====================================================================
# Sheet 1: About
# =====================================================================
ws = wb.active
ws.title = "About"
ws.sheet_view.showGridLines = False
set_widths(ws, [26, 100])
ws["A1"] = "Claims Query Tracker & SLA Dashboard"
ws["A1"].font = f_title
ws["A2"] = "Health and motor insurance claims support desk (calls + emails). ALL DATA IS SIMULATED."
ws["A2"].font = f_sub

about = [
    ("Purpose", "Log every customer query, check it against an SLA, track call-backs, and report on resolution, SLA compliance and customer satisfaction."),
    ("Data", f"{N} simulated cases between 01-Sep-2026 and 27-Nov-2026. No real customer or insurer data is used."),
    ("", ""),
    ("SHEETS", ""),
    ("Dashboard", "KPIs, category / channel / agent tables, daily and weekly trends, charts. Everything is formula-driven."),
    ("Case_Log", "One row per query. Grey-headed columns (N to Q) are formulas: SLA target, SLA status, resolved date, week start."),
    ("SLA_Targets", "SLA hours for each query category. Change a number here and the whole workbook updates."),
    ("Knowledge_Base", "14 common claim issues with diagnosis questions, resolution steps, alternative option and escalation trigger."),
    ("Callbacks", "Follow-up call tracker with due dates, outcome, customer feedback and an Overdue / Upcoming flag."),
    ("", ""),
    ("HOW TO READ IT", ""),
    ("Blue text, yellow fill", "Input cells you can change (As-of date, Pulse weights). Everything else is a formula or raw data."),
    ("As-of date", "Dashboard!B4 is the 'today' of the simulation. It is fixed so the numbers do not shift when the file is reopened. Type =TODAY() if you want it live."),
    ("", ""),
    ("ASSUMPTIONS", ""),
    ("SLA clock", "Measured in calendar hours from the logged date and time to resolution. Business-hours SLA would need a working-calendar table."),
    ("SLA compliance %", "Met / (Met + Breached). Open cases that are still inside their SLA window are excluded from the percentage."),
    ("Open cases", "A case that is not Resolved and has already run past its SLA target is flagged Breached."),
    ("CSAT", "Scale 1 to 5. Only about 70% of resolved cases have a rating, like a real survey. Averages ignore blanks."),
    ("Pulse score", "My own composite, not an industry standard: 50% SLA compliance + 30% CSAT (as % of 5) + 20% resolution rate. Weights are editable on the Dashboard."),
    ("Pivots", "The dashboard tables use COUNTIFS / AVERAGEIFS instead of pivot tables, so they refresh without clicking Refresh All."),
]
r = 4
for k, v in about:
    ws.cell(row=r, column=1, value=k).font = f_bold if k else f_norm
    c = ws.cell(row=r, column=2, value=v)
    c.font = f_norm
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if k in ("SHEETS", "HOW TO READ IT", "ASSUMPTIONS"):
        ws.cell(row=r, column=1).font = f_section
    r += 1

# =====================================================================
# Sheet: SLA_Targets  (built before Case_Log so references are clear)
# =====================================================================
wsS = wb.create_sheet("SLA_Targets")
set_widths(wsS, [34, 14, 18, 46])
for j, h in enumerate(sla_h, start=1):
    wsS.cell(row=1, column=j, value=h)
wsS.cell(row=1, column=4, value="Why this target")
style_header(wsS, 1, 4)
why = {
    "Claim Intimation Guidance": "Quick information, should be answered on first contact",
    "Claim Status Enquiry": "Look-up only, answered on the same call or within 4 hours",
    "Cashless Pre-Auth Query": "Patient may be in hospital, time critical",
    "Document Upload Issue": "Blocks the customer from progressing the claim",
    "Policy Coverage Query": "Needs a policy wording check",
    "Garage / Cashless Repair Query": "Vehicle is off the road, needs garage confirmation",
    "Missing Documents": "Needs back-office check for received documents",
    "Re-submission Guidance": "Needs a review of the return reason",
    "Bank Detail Update": "Needs verification before updating",
    "Deduction Explanation": "Needs the assessment sheet from claims team",
    "Claim Rejected Query": "Needs claim file review and sometimes reviewer input",
    "Reimbursement Delay": "Depends on payments team",
    "Surveyor Delay": "Depends on the surveyor desk",
    "Partial Settlement Dispute": "Needs re-assessment by a claims reviewer",
}
for i, row in enumerate(sla_rows, start=2):
    wsS.cell(row=i, column=1, value=row[0]).font = f_norm
    wsS.cell(row=i, column=2, value=row[1]).font = f_norm
    c = wsS.cell(row=i, column=3, value=int(row[2]))
    c.font = f_input
    c.alignment = Alignment(horizontal="center")
    wsS.cell(row=i, column=4, value=why.get(row[0], "")).font = f_norm
    for j in range(1, 5):
        wsS.cell(row=i, column=j).border = border
wsS.cell(row=NC + 3, column=1, value="Blue numbers are inputs. SLA targets are my assumptions for a typical claims desk, not from any insurer.").font = f_sub
wsS.freeze_panes = "A2"
SLA_LAST = NC + 1

# =====================================================================
# Sheet: Case_Log
# =====================================================================
wsC = wb.create_sheet("Case_Log")
heads = case_h + ["SLA Target (hrs)", "SLA Status", "Resolved Date", "Week Start"]
for j, h in enumerate(heads, start=1):
    wsC.cell(row=1, column=j, value=h)
style_header(wsC, 1, len(case_h))
style_header(wsC, 1, 4, fill=fill_calc, start_col=len(case_h) + 1)
wsC.row_dimensions[1].height = 32

for i, row in enumerate(case_rows, start=2):
    tid, d, t, ch, ct, cat, pr, ag, st, res, cs, cb, alt = row
    wsC.cell(row=i, column=1, value=tid)
    wsC.cell(row=i, column=2, value=datetime.strptime(d, "%Y-%m-%d").date()).number_format = "dd-mmm-yy"
    hh, mm = map(int, t.split(":"))
    wsC.cell(row=i, column=3, value=time(hh, mm)).number_format = "hh:mm"
    wsC.cell(row=i, column=4, value=ch)
    wsC.cell(row=i, column=5, value=ct)
    wsC.cell(row=i, column=6, value=cat)
    wsC.cell(row=i, column=7, value=pr)
    wsC.cell(row=i, column=8, value=ag)
    wsC.cell(row=i, column=9, value=st)
    if res != "":
        wsC.cell(row=i, column=10, value=float(res)).number_format = "0.0"
    if cs != "":
        wsC.cell(row=i, column=11, value=int(cs))
    wsC.cell(row=i, column=12, value=cb)
    wsC.cell(row=i, column=13, value=alt)
    # formula columns
    wsC.cell(row=i, column=14,
             value=f"=IFERROR(INDEX(SLA_Targets!$C$2:$C${SLA_LAST},MATCH(F{i},SLA_Targets!$A$2:$A${SLA_LAST},0)),\"\")")
    wsC.cell(row=i, column=15,
             value=f'=IF(J{i}="",IF((Dashboard!$B$4+1-(B{i}+C{i}))*24>N{i},"Breached","Open"),IF(J{i}<=N{i},"Met","Breached"))')
    wsC.cell(row=i, column=16, value=f'=IF(J{i}="","",INT(B{i}+C{i}+J{i}/24))').number_format = "dd-mmm-yy"
    wsC.cell(row=i, column=17, value=f"=B{i}-WEEKDAY(B{i},2)+1").number_format = "dd-mmm-yy"
    for j in range(1, 18):
        c = wsC.cell(row=i, column=j)
        c.font = f_norm
        if j in (1, 2, 3, 4, 5, 7, 9, 10, 11, 12, 14, 15, 16, 17):
            c.alignment = Alignment(horizontal="center")

set_widths(wsC, [16, 11, 8, 9, 11, 30, 9, 15, 21, 13, 9, 11, 50, 12, 12, 13, 12])
wsC.freeze_panes = "B2"
wsC.auto_filter.ref = f"A1:Q{LAST}"
# colour the SLA status
red_fill = PatternFill("solid", bgColor="F8CBAD", fgColor="F8CBAD")
green_fill = PatternFill("solid", bgColor="C6E0B4", fgColor="C6E0B4")
wsC.conditional_formatting.add(f"O2:O{LAST}", CellIsRule(operator="equal", formula=['"Breached"'], fill=red_fill))
wsC.conditional_formatting.add(f"O2:O{LAST}", CellIsRule(operator="equal", formula=['"Met"'], fill=green_fill))

# =====================================================================
# Sheet: Knowledge_Base
# =====================================================================
wsK = wb.create_sheet("Knowledge_Base")
kb_heads = kb_h + ["SLA Target (hrs)"]
for j, h in enumerate(kb_heads, start=1):
    wsK.cell(row=1, column=j, value=h)
style_header(wsK, 1, len(kb_h))
style_header(wsK, 1, 1, fill=fill_calc, start_col=len(kb_h) + 1)
for i, row in enumerate(kb_rows, start=2):
    for j, v in enumerate(row, start=1):
        c = wsK.cell(row=i, column=j, value=v)
        c.font = f_norm
        c.alignment = wrap_top
        c.border = border
    c = wsK.cell(row=i, column=9,
                 value=f"=IFERROR(INDEX(SLA_Targets!$C$2:$C${SLA_LAST},MATCH(B{i},SLA_Targets!$A$2:$A${SLA_LAST},0)),\"\")")
    c.font = f_norm
    c.alignment = Alignment(horizontal="center", vertical="top")
    c.border = border
    wsK.row_dimensions[i].height = 150
set_widths(wsK, [8, 24, 10, 34, 46, 62, 36, 34, 12])
wsK.freeze_panes = "C2"

# =====================================================================
# Sheet: Callbacks
# =====================================================================
wsB = wb.create_sheet("Callbacks")
cb_heads = ["Ticket ID", "Query Category", "Assigned Agent", "Callback Due Date", "Status",
            "Completed On", "Call Outcome", "Customer Feedback", "Follow-up Flag"]
for j, h in enumerate(cb_heads, start=1):
    wsB.cell(row=1, column=j, value=h)
style_header(wsB, 1, 7)
style_header(wsB, 1, 1, fill=fill_calc, start_col=2)   # B formula
wsB.cell(row=1, column=2).fill = fill_calc
wsB.cell(row=1, column=3).fill = fill_calc
style_header(wsB, 1, 1, fill=fill_calc, start_col=9)
wsB.cell(row=1, column=8).fill = fill_head
wsB.cell(row=1, column=8).font = f_head
wsB.cell(row=1, column=8).alignment = center
wsB.cell(row=1, column=8).border = border
for i, row in enumerate(cb_rows, start=2):
    tid, due, st, done, outc, fb = row
    wsB.cell(row=i, column=1, value=tid)
    wsB.cell(row=i, column=2, value=f"=IFERROR(INDEX(Case_Log!$F$2:$F${LAST},MATCH(A{i},Case_Log!$A$2:$A${LAST},0)),\"\")")
    wsB.cell(row=i, column=3, value=f"=IFERROR(INDEX(Case_Log!$H$2:$H${LAST},MATCH(A{i},Case_Log!$A$2:$A${LAST},0)),\"\")")
    wsB.cell(row=i, column=4, value=datetime.strptime(due, "%Y-%m-%d").date()).number_format = "dd-mmm-yy"
    wsB.cell(row=i, column=5, value=st)
    if done:
        wsB.cell(row=i, column=6, value=datetime.strptime(done, "%Y-%m-%d").date()).number_format = "dd-mmm-yy"
    if outc:
        wsB.cell(row=i, column=7, value=outc)
    if fb:
        wsB.cell(row=i, column=8, value=fb)
    wsB.cell(row=i, column=9,
             value=f'=IF(E{i}="Completed","Closed",IF(D{i}<Dashboard!$B$4,"Overdue",IF(D{i}=Dashboard!$B$4,"Due Today","Upcoming")))')
    for j in range(1, 10):
        c = wsB.cell(row=i, column=j)
        c.font = f_norm
        if j in (1, 4, 5, 6, 9):
            c.alignment = Alignment(horizontal="center")
set_widths(wsB, [16, 30, 15, 17, 12, 14, 24, 48, 15])
wsB.freeze_panes = "B2"
wsB.auto_filter.ref = f"A1:I{CB_LAST}"
wsB.conditional_formatting.add(f"I2:I{CB_LAST}", CellIsRule(operator="equal", formula=['"Overdue"'], fill=red_fill))

# =====================================================================
# Sheet: Dashboard
# =====================================================================
wsD = wb.create_sheet("Dashboard", 1)
wsD.sheet_view.showGridLines = False
set_widths(wsD, [32, 15, 15, 15, 15, 15, 15, 15, 3])

CL = "Case_Log"
rng = lambda col: f"{CL}!${col}$2:${col}${LAST}"
R_DATE, R_CH, R_CAT, R_AG = rng("B"), rng("D"), rng("F"), rng("H")
R_STATUS, R_RES, R_CSAT = rng("I"), rng("J"), rng("K")
R_SLA, R_RDATE, R_WEEK = rng("O"), rng("P"), rng("Q")
R_TGT = rng("N")

wsD["A1"] = "Claims Query Tracker & SLA Dashboard"
wsD["A1"].font = f_title
wsD["A2"] = "Health + motor insurance claims desk  |  Simulated data, 01-Sep-2026 to 27-Nov-2026"
wsD["A2"].font = f_sub
wsD["A4"] = "As-of date (input)"
wsD["A4"].font = f_bold
wsD["B4"] = AS_OF
wsD["B4"].number_format = "dd-mmm-yyyy"
wsD["B4"].font = f_input
wsD["B4"].fill = fill_input
wsD["B4"].border = border
wsD["B4"].alignment = Alignment(horizontal="center")

# ---- KPI strip ----
kpis = [
    ("TOTAL CASES", f"=COUNTA({rng('A')})", "#,##0"),
    ("RESOLVED", f'=COUNTIF({R_STATUS},"Resolved")', "#,##0"),
    ("RESOLUTION RATE", "=IFERROR(B7/A7,0)", "0.0%"),
    ("SLA COMPLIANCE", f'=IFERROR(COUNTIF({R_SLA},"Met")/(COUNTIF({R_SLA},"Met")+COUNTIF({R_SLA},"Breached")),0)', "0.0%"),
    ("AVG HANDLING (HRS)", f"=IFERROR(AVERAGE({R_RES}),0)", "0.0"),
    ("AVG CSAT (OUT OF 5)", f"=IFERROR(AVERAGE({R_CSAT}),0)", "0.00"),
    ("PENDING CALL-BACKS", f'=COUNTIF(Callbacks!$E$2:$E${CB_LAST},"Pending")', "#,##0"),
    ("OVERDUE CALL-BACKS", f'=COUNTIF(Callbacks!$I$2:$I${CB_LAST},"Overdue")', "#,##0"),
]
for j, (lbl, fml, fmt) in enumerate(kpis, start=1):
    a = wsD.cell(row=6, column=j, value=lbl)
    a.font = f_kpi_lbl
    a.fill = fill_kpi
    a.alignment = center
    a.border = border
    b = wsD.cell(row=7, column=j, value=fml)
    b.font = f_kpi
    b.fill = fill_kpi
    b.alignment = center
    b.number_format = fmt
    b.border = border
wsD.row_dimensions[6].height = 22
wsD.row_dimensions[7].height = 36

# ---- Table 1: categories ----
wsD["A10"] = "1. Query categories (sorted by volume)"
wsD["A10"].font = f_section
t1h = ["Query Category", "Cases", "% of Cases", "SLA Target (hrs)", "SLA Met %", "Avg Handling (hrs)", "Avg CSAT"]
for j, h in enumerate(t1h, start=1):
    wsD.cell(row=11, column=j, value=h)
style_header(wsD, 11, len(t1h))
T1_FIRST = 12
for i, cat in enumerate(cat_order):
    r = T1_FIRST + i
    wsD.cell(row=r, column=1, value=cat)
    wsD.cell(row=r, column=2, value=f"=COUNTIF({R_CAT},A{r})")
    wsD.cell(row=r, column=3, value=f"=IFERROR(B{r}/$A$7,0)").number_format = "0.0%"
    wsD.cell(row=r, column=4, value=f"=IFERROR(INDEX(SLA_Targets!$C$2:$C${SLA_LAST},MATCH(A{r},SLA_Targets!$A$2:$A${SLA_LAST},0)),\"\")")
    wsD.cell(row=r, column=5, value=(f'=IFERROR(COUNTIFS({R_CAT},A{r},{R_SLA},"Met")/'
                                     f'(COUNTIFS({R_CAT},A{r},{R_SLA},"Met")+COUNTIFS({R_CAT},A{r},{R_SLA},"Breached")),"")')).number_format = "0.0%"
    wsD.cell(row=r, column=6, value=f'=IFERROR(AVERAGEIFS({R_RES},{R_CAT},A{r}),"")').number_format = "0.0"
    wsD.cell(row=r, column=7, value=f'=IFERROR(AVERAGEIFS({R_CSAT},{R_CAT},A{r}),"")').number_format = "0.00"
    for j in range(1, 8):
        c = wsD.cell(row=r, column=j)
        c.font = f_norm
        c.border = border
        if j > 1:
            c.alignment = Alignment(horizontal="center")
T1_LAST = T1_FIRST + len(cat_order) - 1
rt = T1_LAST + 1
wsD.cell(row=rt, column=1, value="Total / overall")
wsD.cell(row=rt, column=2, value=f"=SUM(B{T1_FIRST}:B{T1_LAST})")
wsD.cell(row=rt, column=3, value=f"=SUM(C{T1_FIRST}:C{T1_LAST})").number_format = "0.0%"
wsD.cell(row=rt, column=5, value="=D7").number_format = "0.0%"
wsD.cell(row=rt, column=6, value="=E7").number_format = "0.0"
wsD.cell(row=rt, column=7, value="=F7").number_format = "0.00"
for j in range(1, 8):
    c = wsD.cell(row=rt, column=j)
    c.font = f_bold
    c.border = border
    c.fill = fill_kpi
    if j > 1:
        c.alignment = Alignment(horizontal="center")
# highlight SLA < 85%
wsD.conditional_formatting.add(f"E{T1_FIRST}:E{T1_LAST}",
                               CellIsRule(operator="lessThan", formula=["0.85"], fill=red_fill))

# ---- Table 2: channel ----
r0 = rt + 2     # section title row
wsD.cell(row=r0, column=1, value="2. Channel: call vs email").font = f_section
t2h = ["Channel", "Cases", "Resolved", "SLA Met %", "Avg Handling (hrs)", "Avg CSAT"]
for j, h in enumerate(t2h, start=1):
    wsD.cell(row=r0 + 1, column=j, value=h)
style_header(wsD, r0 + 1, len(t2h))
for k, ch in enumerate(["Call", "Email"]):
    r = r0 + 2 + k
    wsD.cell(row=r, column=1, value=ch)
    wsD.cell(row=r, column=2, value=f"=COUNTIF({R_CH},A{r})")
    wsD.cell(row=r, column=3, value=f'=COUNTIFS({R_CH},A{r},{R_STATUS},"Resolved")')
    wsD.cell(row=r, column=4, value=(f'=IFERROR(COUNTIFS({R_CH},A{r},{R_SLA},"Met")/'
                                     f'(COUNTIFS({R_CH},A{r},{R_SLA},"Met")+COUNTIFS({R_CH},A{r},{R_SLA},"Breached")),"")')).number_format = "0.0%"
    wsD.cell(row=r, column=5, value=f'=IFERROR(AVERAGEIFS({R_RES},{R_CH},A{r}),"")').number_format = "0.0"
    wsD.cell(row=r, column=6, value=f'=IFERROR(AVERAGEIFS({R_CSAT},{R_CH},A{r}),"")').number_format = "0.00"
    for j in range(1, 7):
        c = wsD.cell(row=r, column=j)
        c.font = f_norm
        c.border = border
        if j > 1:
            c.alignment = Alignment(horizontal="center")
T2_END = r0 + 3

# ---- Table 3: agents ----
r1 = T2_END + 2
wsD.cell(row=r1, column=1, value="3. Agent scorecard").font = f_section
t3h = ["Agent", "Cases", "Resolved", "SLA Met %", "Avg Handling (hrs)", "Avg CSAT", "Pulse Score"]
for j, h in enumerate(t3h, start=1):
    wsD.cell(row=r1 + 1, column=j, value=h)
style_header(wsD, r1 + 1, len(t3h))
A_FIRST = r1 + 2
PW_ROW = A_FIRST + len(agents) + 1          # row holding Pulse weights
for k, ag in enumerate(agents):
    r = A_FIRST + k
    wsD.cell(row=r, column=1, value=ag)
    wsD.cell(row=r, column=2, value=f"=COUNTIF({R_AG},A{r})")
    wsD.cell(row=r, column=3, value=f'=COUNTIFS({R_AG},A{r},{R_STATUS},"Resolved")')
    wsD.cell(row=r, column=4, value=(f'=IFERROR(COUNTIFS({R_AG},A{r},{R_SLA},"Met")/'
                                     f'(COUNTIFS({R_AG},A{r},{R_SLA},"Met")+COUNTIFS({R_AG},A{r},{R_SLA},"Breached")),0)')).number_format = "0.0%"
    wsD.cell(row=r, column=5, value=f'=IFERROR(AVERAGEIFS({R_RES},{R_AG},A{r}),"")').number_format = "0.0"
    wsD.cell(row=r, column=6, value=f'=IFERROR(AVERAGEIFS({R_CSAT},{R_AG},A{r}),0)').number_format = "0.00"
    wsD.cell(row=r, column=7,
             value=f"=ROUND(100*($B${PW_ROW}*D{r}+$C${PW_ROW}*F{r}/5+$D${PW_ROW}*IFERROR(C{r}/B{r},0)),1)").number_format = "0.0"
    for j in range(1, 8):
        c = wsD.cell(row=r, column=j)
        c.font = f_norm
        c.border = border
        if j > 1:
            c.alignment = Alignment(horizontal="center")
A_LAST = A_FIRST + len(agents) - 1
wsD.conditional_formatting.add(f"D{A_FIRST}:D{A_LAST}", CellIsRule(operator="lessThan", formula=["0.85"], fill=red_fill))
wsD.cell(row=PW_ROW, column=1, value="Pulse weights (SLA/CSAT/Resol.)").font = f_sub
for j, w in enumerate([0.5, 0.3, 0.2], start=2):
    c = wsD.cell(row=PW_ROW, column=j, value=w)
    c.font = f_input
    c.fill = fill_input
    c.number_format = "0%"
    c.border = border
    c.alignment = Alignment(horizontal="center")
wsD.cell(row=PW_ROW, column=5, value="(sum = 100%)").font = f_sub
wsD.cell(row=PW_ROW, column=6, value=f"=IF(ROUND(SUM(B{PW_ROW}:D{PW_ROW}),4)=1,\"OK\",\"Check weights\")").font = f_bold

# ---- Table 4: daily trend ----
r2 = PW_ROW + 2
wsD.cell(row=r2, column=1, value="4. Daily trend, last 14 days").font = f_section
for j, h in enumerate(["Date", "Cases Received", "Cases Resolved"], start=1):
    wsD.cell(row=r2 + 1, column=j, value=h)
style_header(wsD, r2 + 1, 3)
D_FIRST = r2 + 2
for k in range(14):
    r = D_FIRST + k
    wsD.cell(row=r, column=1, value=f"=$B$4-{13 - k}").number_format = "ddd dd-mmm"
    wsD.cell(row=r, column=2, value=f"=COUNTIF({R_DATE},A{r})")
    wsD.cell(row=r, column=3, value=f"=COUNTIF({R_RDATE},A{r})")
    for j in range(1, 4):
        c = wsD.cell(row=r, column=j)
        c.font = f_norm
        c.border = border
        c.alignment = Alignment(horizontal="center" if j > 1 else "left")
D_LAST = D_FIRST + 13
wsD["A8"] = "Avg cases resolved per day (last 14 days, incl. Sundays):"
wsD["A8"].font = f_sub
wsD["E8"] = f"=AVERAGE(C{D_FIRST}:C{D_LAST})"
wsD["E8"].number_format = "0.0"
wsD["E8"].font = f_bold
wsD["E8"].alignment = Alignment(horizontal="center")

# ---- Table 5: weekly trend ----
r3 = D_LAST + 2
wsD.cell(row=r3, column=1, value="5. Weekly trend").font = f_section
for j, h in enumerate(["Week Starting (Mon)", "Cases", "SLA Met %", "Avg CSAT"], start=1):
    wsD.cell(row=r3 + 1, column=j, value=h)
style_header(wsD, r3 + 1, 4)
W_FIRST = r3 + 2
n_weeks = 13
for k in range(n_weeks):
    r = W_FIRST + k
    if k == 0:
        wsD.cell(row=r, column=1, value=f"=MIN({R_WEEK})")
    else:
        wsD.cell(row=r, column=1, value=f"=A{r - 1}+7")
    wsD.cell(row=r, column=1).number_format = "dd-mmm-yy"
    wsD.cell(row=r, column=2, value=f"=COUNTIF({R_WEEK},A{r})")
    wsD.cell(row=r, column=3, value=(f'=IFERROR(COUNTIFS({R_WEEK},A{r},{R_SLA},"Met")/'
                                     f'(COUNTIFS({R_WEEK},A{r},{R_SLA},"Met")+COUNTIFS({R_WEEK},A{r},{R_SLA},"Breached")),"")')).number_format = "0.0%"
    wsD.cell(row=r, column=4, value=f'=IFERROR(AVERAGEIFS({R_CSAT},{R_WEEK},A{r}),"")').number_format = "0.00"
    for j in range(1, 5):
        c = wsD.cell(row=r, column=j)
        c.font = f_norm
        c.border = border
        c.alignment = Alignment(horizontal="center" if j > 1 else "left")
W_LAST = W_FIRST + n_weeks - 1
wsD.cell(row=W_LAST + 1, column=1, value="First week is partial (data starts Tue 01-Sep).").font = f_sub


# ---- Charts ----
def finish(ch, title, w=17, h=7.6):
    ch.title = title
    ch.title.overlay = False
    ch.roundedCorners = False
    ch.width, ch.height = w, h
    if ch.legend is not None:
        ch.legend.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    return ch


# chart 1: cases by category
c1 = BarChart()
c1.type = "bar"
c1.add_data(Reference(wsD, min_col=2, min_row=11, max_row=T1_LAST), titles_from_data=True)
c1.set_categories(Reference(wsD, min_col=1, min_row=T1_FIRST, max_row=T1_LAST))
c1.legend = None
c1.x_axis.scaling.orientation = "maxMin"
finish(c1, "Cases by query category", h=10.5)
c1.gapWidth = 40
c1.series[0].graphicalProperties.solidFill = "1F3864"
c1.y_axis.majorGridlines = None
wsD.add_chart(c1, "J10")

# chart 2: SLA met % by category
c2 = BarChart()
c2.type = "bar"
c2.add_data(Reference(wsD, min_col=5, min_row=11, max_row=T1_LAST), titles_from_data=True)
c2.set_categories(Reference(wsD, min_col=1, min_row=T1_FIRST, max_row=T1_LAST))
c2.legend = None
c2.x_axis.scaling.orientation = "maxMin"
c2.y_axis.scaling.min = 0
c2.y_axis.scaling.max = 1
c2.y_axis.number_format = "0%"
finish(c2, "SLA met % by category", h=10.5)
c2.gapWidth = 40
c2.series[0].graphicalProperties.solidFill = "1F3864"
c2.y_axis.majorGridlines = None
wsD.add_chart(c2, "J32")

# chart 3: daily resolved
c3 = BarChart()
c3.type = "col"
c3.add_data(Reference(wsD, min_col=2, max_col=3, min_row=D_FIRST - 1, max_row=D_LAST), titles_from_data=True)
c3.set_categories(Reference(wsD, min_col=1, min_row=D_FIRST, max_row=D_LAST))
c3.x_axis.number_format = "dd-mmm"
c3.legend.position = "b"
finish(c3, "Cases received vs resolved per day (last 14 days)")
c3.series[0].graphicalProperties.solidFill = "1F3864"
c3.series[1].graphicalProperties.solidFill = "ED7D31"
wsD.add_chart(c3, "J54")

# chart 4: weekly SLA and CSAT
c4 = LineChart()
c4.add_data(Reference(wsD, min_col=4, min_row=W_FIRST - 1, max_row=W_LAST), titles_from_data=True)
c4.set_categories(Reference(wsD, min_col=1, min_row=W_FIRST, max_row=W_LAST))
c4.x_axis.number_format = "dd-mmm"
c4.y_axis.scaling.min = 1
c4.y_axis.scaling.max = 5
c4.legend = None
finish(c4, "Weekly average CSAT (1 to 5)")
c4.series[0].smooth = False
c4.series[0].graphicalProperties.line.solidFill = "1F3864"
wsD.add_chart(c4, "J70")

c5 = LineChart()
c5.add_data(Reference(wsD, min_col=3, min_row=W_FIRST - 1, max_row=W_LAST), titles_from_data=True)
c5.set_categories(Reference(wsD, min_col=1, min_row=W_FIRST, max_row=W_LAST))
c5.x_axis.number_format = "dd-mmm"
c5.y_axis.scaling.min = 0.5
c5.y_axis.scaling.max = 1
c5.y_axis.number_format = "0%"
c5.legend = None
finish(c5, "Weekly SLA compliance %")
c5.series[0].smooth = False
c5.series[0].graphicalProperties.line.solidFill = "1F3864"
wsD.add_chart(c5, "J86")

# sheet order: About, Dashboard, Case_Log, SLA_Targets, Knowledge_Base, Callbacks
order = ["About", "Dashboard", "Case_Log", "SLA_Targets", "Knowledge_Base", "Callbacks"]
wb._sheets = [wb[n] for n in order]
wb.active = 1
wb.save(OUT)
print("saved", OUT)
