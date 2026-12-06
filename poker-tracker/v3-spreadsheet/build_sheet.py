"""Builds poker-league.xlsx — a formula-driven poker league tracker.

Run:  python3 build_sheet.py
Works in Excel, Google Sheets (File > Import) and Numbers.
"""
import random
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

FELT = "0E5A3A"
GREEN, RED = "0F7A47", "C62839"
INPUT = PatternFill("solid", fgColor="FFF7DB")
HEAD = PatternFill("solid", fgColor=FELT)
WHITE_B = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=18, color=FELT)
NOTE = Font(italic=True, color="5B6B62")
THIN = Border(bottom=Side(style="thin", color="DBE4DE"))
MONEY = '+$#,##0.00;[Red]-$#,##0.00;$0.00'
PLAIN_MONEY = '$#,##0.00'

PLAYERS = ["Alex", "Priya", "Marcus", "Jen", "Dev", "Sam", "Luis", "Tara", "Omar"]
MAX_PLAYERS = 12   # columns reserved in the log
MAX_GAMES = 200    # rows reserved in the log

wb = Workbook()


def header(ws, row, labels, start=1):
    for i, text in enumerate(labels):
        c = ws.cell(row=row, column=start + i, value=text)
        c.fill, c.font = HEAD, WHITE_B
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def red_green(ws, rng):
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], font=Font(color=GREEN, bold=True)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=Font(color=RED, bold=True)))


# ---------------------------------------------------------------- Game Night
gn = wb.active
gn.title = "Game Night"
gn["A1"] = "Game night calculator"
gn["A1"].font = TITLE
gn["A2"] = "Fill the yellow cells. Everything else is worked out. Copy the Net column into the Log when done."
gn["A2"].font = NOTE
gn["A4"], gn["B4"] = "Buy-in ($)", 30
gn["A5"], gn["B5"] = "Chips per buy-in", 300
gn["A6"], gn["B6"] = "Date", date.today()
gn["B6"].number_format = "yyyy-mm-dd"
for r in (4, 5, 6):
    gn[f"A{r}"].font = BOLD
    gn[f"B{r}"].fill = INPUT

header(gn, 8, ["Player", "Buy-ins\n(incl. rebuys)", "Final chips", "Paid in", "Cash out", "Net", "Pays the host", "Host pays them"])
first, last = 9, 9 + MAX_PLAYERS - 1
sample_chips = [450, 120, 0, 300, 410, 260, 700, 140, 320]
for i in range(MAX_PLAYERS):
    r = first + i
    if i < len(PLAYERS):
        gn[f"A{r}"] = PLAYERS[i]
        gn[f"B{r}"] = 1
        gn[f"C{r}"] = sample_chips[i]
    for c in "ABC":
        gn[f"{c}{r}"].fill = INPUT
    gn[f"D{r}"] = f'=IF(A{r}="","",B{r}*$B$4)'
    gn[f"E{r}"] = f'=IF(A{r}="","",IF($C${last+2}=0,0,ROUND(C{r}*$D${last+2}/$C${last+2},2)))'
    gn[f"F{r}"] = f'=IF(A{r}="","",E{r}-D{r})'
    gn[f"G{r}"] = f'=IF(A{r}="","",IF(F{r}<0,-F{r},""))'
    gn[f"H{r}"] = f'=IF(A{r}="","",IF(F{r}>0,F{r},""))'
    for c in "DEFGH":
        gn[f"{c}{r}"].number_format = MONEY if c == "F" else PLAIN_MONEY
    for c in "ABCDEFGH":
        gn[f"{c}{r}"].border = THIN
red_green(gn, f"F{first}:F{last}")

t = last + 2
gn[f"A{t}"] = "Totals"
gn[f"A{t}"].font = BOLD
gn[f"B{t}"] = f"=SUM(B{first}:B{last})"
gn[f"C{t}"] = f"=SUM(C{first}:C{last})"
gn[f"D{t}"] = f"=SUM(D{first}:D{last})"
gn[f"E{t}"] = f"=SUM(E{first}:E{last})"
gn[f"F{t}"] = f"=ROUND(SUM(F{first}:F{last}),2)"
for c in "DEF":
    gn[f"{c}{t}"].number_format = PLAIN_MONEY
for c in "ABCDEF":
    gn[f"{c}{t}"].font = BOLD

gn[f"A{t+2}"] = "Chips that should be on the table"
gn[f"C{t+2}"] = f"=B{t}*B5"
gn[f"A{t+3}"] = "Chip check"
gn[f"C{t+3}"] = (f'=IF(C{t}=0,"Enter final chip counts",IF(C{t}=C{t+2},"Balanced ✔",'
                 f'"Off by "&TEXT(ABS(C{t}-C{t+2}),"#,##0")&" chips — pot is split in proportion so money still balances"))')
gn[f"A{t+4}"] = "Rounding left over"
gn[f"C{t+4}"] = f"=F{t}"
gn[f"C{t+4}"].number_format = PLAIN_MONEY
for r in (t + 2, t + 3, t + 4):
    gn[f"A{r}"].font = BOLD
gn[f"A{t+6}"] = ("How to settle: everyone in 'Pays the host' sends that amount to the host; the host then pays everyone "
                 "in 'Host pays them'. (The web app versions work out the fewest direct payments instead.)")
gn[f"A{t+6}"].font = NOTE
gn.column_dimensions["A"].width = 30
for c, w in zip("BCDEFGH", (14, 13, 12, 12, 12, 15, 15)):
    gn.column_dimensions[c].width = w
gn.row_dimensions[8].height = 32
gn.freeze_panes = "A9"
dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
gn.add_data_validation(dv)
dv.add(f"B{first}:C{last}")

# ---------------------------------------------------------------- Log
lg = wb.create_sheet("Log")
lg["A1"] = "Date"
for i in range(MAX_PLAYERS):
    lg.cell(row=1, column=2 + i, value=PLAYERS[i] if i < len(PLAYERS) else None)
header(lg, 1, [lg.cell(row=1, column=c).value or "" for c in range(1, 2 + MAX_PLAYERS)])
lc = col(1 + MAX_PLAYERS)
lg.cell(row=1, column=2 + MAX_PLAYERS, value="Check (should be 0)").font = BOLD

# Sample season: 8 weekly zero-sum games (delete rows 2-9 to start fresh).
random.seed(11)
start = date.today() - timedelta(days=7 * 8)
skill = [1.3, 1.6, 0.9, 1.1, 0.7, 1.0, 1.2, 0.8, 1.0]
for g in range(8):
    r = 2 + g
    lg.cell(row=r, column=1, value=start + timedelta(days=7 * g)).number_format = "yyyy-mm-dd"
    played = [i for i in range(len(PLAYERS)) if random.random() > 0.15 or i < 4]
    buys = {i: (2 if random.random() > 0.8 else 1) for i in played}
    pot = sum(buys.values()) * 30
    w = {i: (random.random() ** 1.4) * skill[i] * buys[i] for i in played}
    tot = sum(w.values())
    nets = {i: float(round(w[i] / tot * pot - buys[i] * 30)) for i in played}
    drift = round(sum(nets.values()), 2)
    nets[max(nets, key=nets.get)] -= drift
    for i, n in nets.items():
        lg.cell(row=r, column=2 + i, value=round(n, 2))
for r in range(2, 2 + MAX_GAMES):
    lg.cell(row=r, column=2 + MAX_PLAYERS, value=f'=IF(A{r}="","",ROUND(SUM(B{r}:{lc}{r}),2))').number_format = PLAIN_MONEY
    for c in range(2, 2 + MAX_PLAYERS):
        lg.cell(row=r, column=c).number_format = MONEY
    lg.cell(row=r, column=1).number_format = "yyyy-mm-dd"
red_green(lg, f"B2:{lc}{1+MAX_GAMES}")
lg.column_dimensions["A"].width = 13
for c in range(2, 3 + MAX_PLAYERS):
    lg.column_dimensions[col(c)].width = 11
lg.column_dimensions[col(2 + MAX_PLAYERS)].width = 18
lg.freeze_panes = "B2"
lg.cell(row=1, column=4 + MAX_PLAYERS, value="One row per game. Type each player's Net (from Game Night). Leave blank if they didn't play. "
        "Add new players in the empty header cells. Rows 2–9 are sample data — delete them to start.").font = NOTE

# ---------------------------------------------------------------- Leaderboard
lb = wb.create_sheet("Leaderboard", 0)
lb["A1"] = "Poker Night League — standings"
lb["A1"].font = TITLE
lb["A2"] = '="Games logged: "&COUNT(Log!A2:A%d)&"   ·   Leader: "&IFERROR(INDEX(B5:B%d,MATCH(1,A5:A%d,0)),"—")' % (
    1 + MAX_GAMES, 4 + MAX_PLAYERS, 4 + MAX_PLAYERS)
lb["A2"].font = NOTE
header(lb, 4, ["Rank", "Player", "Total net", "Games", "Wins", "Win %", "Avg / game", "Best night", "Worst night", "Last game"])
for i in range(MAX_PLAYERS):
    r = 5 + i
    c = col(2 + i)
    rng = f"Log!{c}$2:{c}${1+MAX_GAMES}"
    lb[f"B{r}"] = f'=IF(Log!{c}1="","",Log!{c}1)'
    lb[f"C{r}"] = f'=IF(B{r}="","",SUM({rng}))'
    lb[f"D{r}"] = f'=IF(B{r}="","",COUNT({rng}))'
    lb[f"E{r}"] = f'=IF(B{r}="","",COUNTIF({rng},">0"))'
    lb[f"F{r}"] = f'=IF(OR(B{r}="",D{r}=0),"",E{r}/D{r})'
    lb[f"G{r}"] = f'=IF(OR(B{r}="",D{r}=0),"",C{r}/D{r})'
    lb[f"H{r}"] = f'=IF(OR(B{r}="",D{r}=0),"",MAX({rng}))'
    lb[f"I{r}"] = f'=IF(OR(B{r}="",D{r}=0),"",MIN({rng}))'
    lb[f"J{r}"] = f'=IF(OR(B{r}="",D{r}=0),"",LOOKUP(2,1/({rng}<>""),{rng}))'
    lb[f"A{r}"] = f'=IF(OR(B{r}="",D{r}=0),"",RANK(C{r},$C$5:$C${4+MAX_PLAYERS}))'
    for x in "CGHIJ":
        lb[f"{x}{r}"].number_format = MONEY
    lb[f"F{r}"].number_format = "0%"
    for x in "ABCDEFGHIJ":
        lb[f"{x}{r}"].border = THIN
    lb[f"A{r}"].font = BOLD
red_green(lb, f"C5:C{4+MAX_PLAYERS}")
red_green(lb, f"G5:J{4+MAX_PLAYERS}")
lb["A%d" % (6 + MAX_PLAYERS)] = "Tip: sort by Rank with Data > Sort if you want the table in order. Everything here updates from the Log tab."
lb["A%d" % (6 + MAX_PLAYERS)].font = NOTE
lb.column_dimensions["A"].width = 7
lb.column_dimensions["B"].width = 14
for x in "CDEFGHIJ":
    lb.column_dimensions[x].width = 12
lb.row_dimensions[4].height = 30
lb.freeze_panes = "A5"

# ---------------------------------------------------------------- Running totals + chart
rt = wb.create_sheet("Season Race")
rt["A1"] = "Running totals (feeds the chart)"
rt["A1"].font = BOLD
header(rt, 2, ["Date"] + [""] * MAX_PLAYERS)
for i in range(MAX_PLAYERS):
    c = col(2 + i)
    rt[f"{c}2"] = f'=IF(Log!{c}1="","",Log!{c}1)'
for k in range(MAX_GAMES):
    r, lr = 3 + k, 2 + k
    rt[f"A{r}"] = f'=IF(Log!A{lr}="",NA(),Log!A{lr})'
    rt[f"A{r}"].number_format = "mmm d"
    for i in range(MAX_PLAYERS):
        c = col(2 + i)
        rt[f"{c}{r}"] = f'=IF(Log!A{lr}="",NA(),SUM(Log!{c}$2:{c}{lr}))'
        rt[f"{c}{r}"].number_format = MONEY
chart = LineChart()
chart.title = "Season race — cumulative winnings"
chart.y_axis.title = "Net ($)"
chart.height, chart.width = 11, 24
data = Reference(rt, min_col=2, max_col=1 + len(PLAYERS), min_row=2, max_row=2 + 52)
chart.add_data(data, titles_from_data=True)
chart.set_categories(Reference(rt, min_col=1, min_row=3, max_row=2 + 52))
lb.add_chart(chart, "A%d" % (8 + MAX_PLAYERS))
rt["N1"] = "Chart covers the first 52 games (a year). For more, right-click the chart > Select data and extend the range."
rt["N1"].font = NOTE

wb.save("poker-league.xlsx")
print("wrote poker-league.xlsx")
