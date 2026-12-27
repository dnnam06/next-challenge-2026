import openpyxl, datetime as dt
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import LineChart, Reference, PieChart, BarChart
from openpyxl.worksheet.datavalidation import DataValidation

NAVY="17365D"; LBL="EAF3F8"; GREEN="E2F0D9"; YEL="FFF2CC"
def F(**k): return Font(name="Arial", **({"size":10}|k))
thin=Side(style="thin", color="BFBFBF"); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
HF=PatternFill("solid", fgColor=NAVY)
def hdr(ws,row,vals,start=1):
    for i,v in enumerate(vals):
        c=ws.cell(row,start+i,v); c.font=F(b=True,color="FFFFFF"); c.fill=HF; c.border=BOX
        c.alignment=Alignment(wrap_text=True,vertical="center",horizontal="center")
def W(ws,d):
    for k,v in d.items(): ws.column_dimensions[k].width=v
def inp(c,fill=GREEN): c.fill=PatternFill("solid",fgColor=fill); c.font=F(color="0000FF")
red=PatternFill("solid",fgColor="F8CBAD"); grn=PatternFill("solid",fgColor="C6EFCE"); yel=PatternFill("solid",fgColor=YEL)

# Data come from the repository CSV files, so the workbook can be rebuilt after every update:
#   python scripts/build_live_tracker.py
from pathlib import Path
import pandas as pd
_r=pd.read_csv(Path(__file__).resolve().parents[1]/"data"/"portfolio"/"risk_aptimum.csv",parse_dates=["report_date"])
_apt_date=_r.loc[_r["id"]=="vol","report_date"].max(); _apt=_r[_r["report_date"]==_apt_date].set_index("id")["portfolio"]  # latest full report

ROOT = Path(__file__).resolve().parents[1]
PORT = ROOT / "data" / "portfolio"
_tx = pd.read_csv(PORT / "transactions.csv", parse_dates=["date"])
_hd = pd.read_csv(PORT / "holdings.csv")
_log = pd.read_csv(PORT / "performance_log.csv", parse_dates=["date"])
ASOF = pd.to_datetime(_hd["price_date"]).max()

# Holdings use the ticker spelling of the transaction log (Paris tickers carry ".PA")
_txt = set(_tx["ticker"])
def _tk(t): return t + ".PA" if (t + ".PA") in _txt else t
# name, ticker, type, sector, last price (NextWise), target weight (none: set it in the green cells if wanted)
H = [(r["name"], _tk(r["ticker"]), r["type"], r["sector"], float(r["last_price"]), None)
     for _, r in _hd[_hd["ticker"] != "CASH"].iterrows()]
TX = []
for _, r in _tx.iterrows():
    side = "Cash" if r["side"] == "Dividend" else r["side"]
    TX.append((r["ticker"], side, float(r["quantity"]), float(r["price"]), r["date"].to_pydatetime(), str(r["note"])))
# Reconciliation row so that the cash computed from the log equals the NextWise cash (rounding of execution prices)
_cash_nw = float(_hd.loc[_hd["ticker"] == "CASH", "last_price"].iloc[0])
_flow = {"Buy": -1, "Sell": 1, "Cash": 1, "Free": 0}
_calc = 50000 + sum(_flow[t[1]] * t[2] * t[3] for t in TX)
_diff = round(_cash_nw - _calc, 2)
TX.append(("CASH", "Cash", 1, _diff, ASOF.to_pydatetime(),
           f"Reconciliation to NextWise cash EUR {_cash_nw:,.2f} on {ASOF:%d/%m/%Y} (rounding of execution prices and dividends)"))
N=len(H); EXTRA=4; NR=N+EXTRA   # 4 empty rows for new lines (e.g. IEGA / Veolia)
CAP=50000; TXN=300; LOG=150
wb=openpyxl.Workbook(); wb.remove(wb.active)

# ---------- Start Here
ws=wb.create_sheet("Start Here"); ws.sheet_properties.tabColor="5B9BD5"
ws.merge_cells("A1:B1"); ws["A1"]="NEXT CHALLENGE 2026–27 — LIVE PORTFOLIO TRACKER (Nhat Nam Duong)"
ws["A1"].font=F(b=True,color="FFFFFF",size=13); ws["A1"].fill=HF
rows=[
("What this file does","Tracks the real Next Challenge portfolio (€50,000 virtual capital, 05/10/2026 → 09/04/2027): positions, P&L, contest rules (≥10 stocks, ≥4 sectors, ≤15% per line, UCITS 5/10/40, HHI), rebalancing needs and performance/risk vs the CAC 40."),
("1 · Transactions","Log EVERY executed order (date, ticker, Buy/Sell, quantity, execution price). Holdings quantities, average cost and cash are calculated from this log. Pre-filled from data/portfolio/transactions.csv (purchases, sales, dividends as 'Cash', and the free shares granted by the contest: side = 'Free', counted in holdings and cost, no cash impact)."),
("2 · Holdings","Update the green 'Current price' column whenever you review (e.g. weekly and before each monthly ranking). To add a new line, type its name/ticker/type/sector in one of the 4 empty rows and log the trade in Transactions with the SAME ticker."),
("3 · Rebalance","Flags lines drifting toward the 5% / 10% limits and suggests how many shares to sell/buy to return to the target weight (yellow column in Holdings)."),
("4 · Performance Log","Add one row per review date: the total portfolio value shown on NextWise and the CAC 40 close. Return, volatility, Sharpe, max drawdown, beta and tracking error update automatically."),
("5 · Dashboard","One-page summary: value, P&L, return vs CAC 40, rule status, alerts, best/worst lines, charts."),
("Colour code","Blue text on green/yellow = inputs you edit · black = formulas · red/green cell highlights = alerts / OK."),
("Prices pre-filled","NextWise prices of the date shown in Holdings (rebuilt from the repository CSV files by scripts/build_live_tracker.py). Cash = €50,000 − purchases + sales + dividends + a reconciliation row so that it matches NextWise. Return uses the NextWise basis: €50,000 + free shares at grant value (Holdings › Starting value)."),
("Not investment advice","Educational tool for a simulated competition."),
]
for i,(a,b) in enumerate(rows,start=2):
    ws.cell(i,1,a).font=F(b=True,color=NAVY); ws.cell(i,1).fill=PatternFill("solid",fgColor=LBL); ws.cell(i,1).alignment=Alignment(vertical="top")
    c=ws.cell(i,2,b); c.alignment=Alignment(wrap_text=True,vertical="top"); c.font=F()
W(ws,{"A":24,"B":120})

# ---------- Settings (in Dashboard area later); create sheets in order
wd=wb.create_sheet("Dashboard"); wh=wb.create_sheet("Holdings"); wq=wb.create_sheet("Rules Check")
wt=wb.create_sheet("Transactions"); wl=wb.create_sheet("Performance Log")

# ---------- Transactions
wt.sheet_properties.tabColor="00B050"
hdr(wt,1,["Date","Ticker","Side (Buy/Sell/Free)","Quantity","Execution price (€)","Amount (€)","Signed cash flow (€)","Note"])
dv=DataValidation(type="list",formula1='"Buy,Sell,Free,Cash"',allow_blank=True); wt.add_data_validation(dv); dv.add(f"C2:C{TXN+1}")
for i,t in enumerate(TX):
    tk,sd,q,p=t[:4]
    r=i+2
    c=wt.cell(r,1,t[4] if len(t)>4 else (dt.datetime(2026,10,16) if sd=="Buy" else dt.datetime(2026,10,5))); c.number_format="dd/mm/yyyy"; inp(c)
    for col,v in [(2,tk),(3,sd),(4,q),(5,p)]: c=wt.cell(r,col,v); inp(c)
    wt.cell(r,5).number_format='#,##0.000'
    wt.cell(r,8,t[5] if len(t)>5 else ("Purchase reported 16/10/2026 (date approximate)" if sd=="Buy" else "Free share granted by the contest (no cash impact; date approximate)")).font=F(i=True,color="7F7F7F")
for r in range(2,TXN+2):
    wt.cell(r,6,f'=IF(D{r}="","",D{r}*E{r})').number_format='#,##0.00'
    wt.cell(r,7,f'=IF(D{r}="","",IF(OR(C{r}="Sell",C{r}="Cash"),1,IF(C{r}="Free",0,-1))*F{r})').number_format='#,##0.00;[Red]-#,##0.00'
    if r>len(TX)+1:
        for col in range(1,6): inp(wt.cell(r,col))
        wt.cell(r,1).number_format="dd/mm/yyyy"; wt.cell(r,5).number_format='#,##0.000'
W(wt,{"A":12,"B":11,"C":13,"D":10,"E":16,"F":14,"G":18,"H":44}); wt.freeze_panes="A2"
T=f"Transactions!$B$2:$B${TXN+1}"; S=f"Transactions!$C$2:$C${TXN+1}"; Q=f"Transactions!$D$2:$D${TXN+1}"; A=f"Transactions!$F$2:$F${TXN+1}"

# ---------- Holdings
wh.sheet_properties.tabColor="5B9BD5"
cols=["Company / ETF","Ticker","Type","Sector","Quantity held","Avg buy price (€)","Current price (€)","Market value (€)","Cost (€)","P&L (€)","P&L %","Weight","Target weight","Deviation","Status","Suggested trade (shares)"]
hdr(wh,1,cols)
for i in range(NR):
    r=i+2
    if i<N:
        h=H[i]
        for col,v in [(1,h[0]),(2,h[1]),(3,h[2]),(4,h[3])]: wh.cell(r,col,v)
        c=wh.cell(r,7,h[4]); inp(c)
        if h[5] is not None: c=wh.cell(r,13,h[5]); inp(c,YEL)
    else:
        for col in (1,2,3,4,7,13): inp(wh.cell(r,col), YEL if col==13 else GREEN)
    wh.cell(r,5,f'=IF(B{r}="","",SUMIFS({Q},{T},B{r},{S},"Buy")+SUMIFS({Q},{T},B{r},{S},"Free")-SUMIFS({Q},{T},B{r},{S},"Sell"))')
    wh.cell(r,6,f'=IFERROR((SUMIFS({A},{T},B{r},{S},"Buy")+SUMIFS({A},{T},B{r},{S},"Free"))/(SUMIFS({Q},{T},B{r},{S},"Buy")+SUMIFS({Q},{T},B{r},{S},"Free")),"")')
    wh.cell(r,8,f'=IF(OR(B{r}="",E{r}=""),"",IFERROR(E{r}*G{r},0))')
    wh.cell(r,9,f'=IF(OR(B{r}="",E{r}=""),"",IFERROR(E{r}*F{r},0))')
    wh.cell(r,10,f'=IF(OR(E{r}="",E{r}=0),"",H{r}-I{r})')
    wh.cell(r,11,f'=IFERROR(G{r}/F{r}-1,"")')
    wh.cell(r,12,f'=IFERROR(H{r}/$H${NR+4},"")')
    wh.cell(r,14,f'=IF(OR(M{r}="",L{r}=""),"",L{r}-M{r})')
    wh.cell(r,15,f'=IF(OR(E{r}="",E{r}=0),"",IF(L{r}>0.098,"TRIM – near 10%",IF(AND(M{r}<>"",M{r}<=0.05,L{r}>0.049),"TRIM – near 5%",IF(L{r}>0.05,"Large line (>5%)",IF(AND(M{r}<>"",L{r}<M{r}*0.7),"Top up?","OK")))))')
    wh.cell(r,16,f'=IF(OR(M{r}="",G{r}="",LEFT(O{r},4)<>"TRIM"),"",ROUND((M{r}*$H${NR+4}-H{r})/G{r},0))')
    for col,fm in [(6,'#,##0.000'),(7,'#,##0.000'),(8,'#,##0.00'),(9,'#,##0.00'),(10,'#,##0.00;[Red]-#,##0.00'),(11,'0.00%;[Red]-0.00%'),(12,'0.00%'),(13,'0.0%'),(14,'+0.00%;-0.00%'),(16,'+0;-0;""')]:
        wh.cell(r,col).number_format=fm
R1=NR+2
lab=[(R1,"TOTAL INVESTED",f"=SUM(H2:H{NR+1})",f"=SUM(I2:I{NR+1})",f"=SUM(J2:J{NR+1})"),
     (R1+1,"CASH (capital − buys + sells)",f"=Settings_Capital+SUM(Transactions!G2:G{TXN+1})",None,None),
     (R1+2,"TOTAL PORTFOLIO",f"=H{R1}+H{R1+1}",None,f"=H{R1+2}-H{R1+3}"),
     (R1+3,"STARTING VALUE (NextWise basis: capital + free shares at grant value)",f'=Settings_Capital+SUMIFS(Transactions!F2:F{TXN+1},Transactions!C2:C{TXN+1},"Free")',None,None)]
for r,a,hv,iv,jv in lab:
    wh.cell(r,1,a)
    wh.cell(r,8,hv).number_format='#,##0.00'
    if iv: wh.cell(r,9,iv).number_format='#,##0.00'
    if jv: wh.cell(r,10,jv).number_format='#,##0.00;[Red]-#,##0.00'
    for col in range(1,17): wh.cell(r,col).font=F(b=True); wh.cell(r,col).fill=PatternFill("solid",fgColor=GREEN)
wh.cell(R1+1,12,f"=H{R1+1}/H{R1+2}").number_format='0.00%'
wh.cell(R1+2,11,f"=H{R1+2}/H{R1+3}-1").number_format='0.00%;[Red]-0.00%'
assert NR+4==R1+2
wh.cell(R1+4,1,"Status rules: TRIM if a line >9.8% (UCITS 10%) or a small line (target ≤5%) >4.9%; 'Large line' = counts toward the 40% bucket; 'Top up?' = below 70% of target. Suggested trade = shares to reach target weight (− sell, + buy).").font=F(i=True,color="7F7F7F")
wh.conditional_formatting.add(f"O2:O{NR+1}",FormulaRule(formula=[f'LEFT(O2,4)="TRIM"'],fill=red))
wh.conditional_formatting.add(f"O2:O{NR+1}",FormulaRule(formula=['O2="OK"'],fill=grn))
wh.conditional_formatting.add(f"O2:O{NR+1}",FormulaRule(formula=['O2="Top up?"'],fill=yel))
wh.conditional_formatting.add(f"J2:K{NR+1}",CellIsRule(operator="lessThan",formula=["0"],font=Font(name="Arial",size=10,color="C00000")))
W(wh,{"A":32,"B":10,"C":7,"D":28,"E":10,"F":13,"G":13,"H":14,"I":13,"J":12,"K":10,"L":9,"M":9,"N":10,"O":17,"P":13}); wh.freeze_panes="C2"

# defined name for capital
from openpyxl.workbook.defined_name import DefinedName
wd.sheet_properties.tabColor=NAVY

# ---------- Rules Check
wq.sheet_properties.tabColor="C00000"
hdr(wq,1,["Rule","Limit","Current","Status","Note"])
WR=f"Holdings!$L$2:$L${NR+1}"; TY=f"Holdings!$C$2:$C${NR+1}"; QQ=f"Holdings!$E$2:$E${NR+1}"; SE=f"Holdings!$D$2:$D${NR+1}"
rules=[
("Number of individual stocks held","≥ 10",f'=COUNTIFS({TY},"Stock",{QQ},">0")','>=10',"0","Contest rule (individual)"),
("Number of distinct sectors (held lines)","≥ 4",f'=SUMPRODUCT(ISNUMBER({QQ})*({SE}<>"")*({QQ}>0)/(COUNTIFS({SE},{SE}&"",{QQ},">0")+(COUNTIFS({SE},{SE}&"",{QQ},">0")=0)))','>=4',"0","ETF categories count as their own sector"),
("Largest single line","≤ 15%",f"=MAX({WR})",'<=0.15',"0.00%","Contest rule (individual)"),
("UCITS: largest line","≤ 10%",f"=MAX({WR})",'<=0.10',"0.00%","5/10/40 (scored)"),
("UCITS: sum of lines above 5%","≤ 40%",f'=SUMIF({WR},">0.05")','<=0.40',"0.00%","5/10/40 (scored)"),
("Number of lines above 5%","info only",f'=COUNTIF({WR},">0.05")',None,"0","Information: the contest limit is the 40% sum above; more than 4 lines needs a check of that sum"),
("HHI (Σ weight²)","lower = better",f"=SUMPRODUCT({WR},{WR})",None,"0.0000","Contest metric, ETFs not looked through (APTimum look-through HHI is lower); 1/HHI ≈ effective number of lines"),
("Effective number of lines (1/HHI)","higher = better","=IFERROR(1/C8,\"\")",None,"0.0","Each ETF counts as one line here"),
("Cash weight","info only",f"=Holdings!L{R1+1}",None,"0.00%","Kept close to zero; the bond ETFs are the buffer"),
]
for k,(a,lim,f,cond,fm,note) in enumerate(rules):
    r=k+2
    wq.cell(r,1,a).font=F(b=True,color=NAVY); wq.cell(r,2,lim); c=wq.cell(r,3,f); c.number_format=fm
    if cond: wq.cell(r,4,f'=IF(C{r}{cond},"OK","BREACH")')
    wq.cell(r,5,note).font=F(color="404040")
wq.conditional_formatting.add("D2:D10",CellIsRule(operator="equal",formula=['"OK"'],fill=grn))
wq.conditional_formatting.add("D2:D10",CellIsRule(operator="equal",formula=['"BREACH"'],fill=red))
r0=13; hdr(wq,r0,["Sector","Weight","Lines"])
secs=sorted(set(h[3] for h in H))
for k,s in enumerate(secs):
    r=r0+1+k; wq.cell(r,1,s); wq.cell(r,2,f'=SUMIF({SE},A{r},{WR})').number_format='0.00%'; wq.cell(r,3,f'=COUNTIFS({SE},A{r},{QQ},">0")')
rs=r0+1+len(secs); wq.cell(rs,1,"Other / new sectors"); wq.cell(rs,2,f"=SUM({WR})-SUM(B{r0+1}:B{rs-1})").number_format='0.00%'
wq.conditional_formatting.add(f"B{r0+1}:B{rs}",CellIsRule(operator="greaterThan",formula=["0.2"],fill=yel))
W(wq,{"A":40,"B":16,"C":12,"D":11,"E":52}); wq.freeze_panes="A2"

# ---------- Performance Log
wl.sheet_properties.tabColor="5B9BD5"
hdr(wl,1,["Date","Portfolio value (€) – from NextWise","CAC 40 close","Portfolio return (period)","CAC 40 return (period)","Portfolio cumulative","CAC 40 cumulative","Running peak (€)","Drawdown","Excess (cum.)","Note"])
for _i, _row in _log.iterrows():
    _r = _i + 2
    c = wl.cell(_r, 1, _row["date"].to_pydatetime()); c.number_format = "dd/mm/yyyy"
    c = wl.cell(_r, 2, float(_row["portfolio_value_eur"])); c.number_format = '#,##0.00'
    c = wl.cell(_r, 3, float(_row["cac40_close"])); c.number_format = '#,##0.00'
    wl.cell(_r, 11, str(_row.get("note", ""))).font = F(i=True, color="7F7F7F")
for r in range(2,LOG+2):
    if r>2:
        for col in (1,2,3): inp(wl.cell(r,col))
        wl.cell(r,1).number_format="dd/mm/yyyy"; wl.cell(r,2).number_format='#,##0.00'; wl.cell(r,3).number_format='#,##0.00'
        wl.cell(r,4,f'=IF(OR(B{r}="",B{r-1}=""),"",B{r}/B{r-1}-1)'); wl.cell(r,5,f'=IF(OR(C{r}="",C{r-1}=""),"",C{r}/C{r-1}-1)')
    wl.cell(r,6,f'=IF(B{r}="","",B{r}/Settings_Base-1)')
    wl.cell(r,7,f'=IF(C{r}="","",C{r}/$C$2-1)')
    wl.cell(r,8,f'=IF(B{r}="","",MAX(Settings_Base,MAX($B$2:B{r})))')
    wl.cell(r,9,f'=IF(B{r}="","",B{r}/H{r}-1)')
    wl.cell(r,10,f'=IF(OR(F{r}="",G{r}=""),"",F{r}-G{r})')
    for col,fm in [(4,'0.00%'),(5,'0.00%'),(6,'0.00%;[Red]-0.00%'),(7,'0.00%;[Red]-0.00%'),(8,'#,##0.00'),(9,'0.00%'),(10,'+0.00%;[Red]-0.00%')]: wl.cell(r,col).number_format=fm
W(wl,{"A":12,"B":20,"C":12,"D":13,"E":13,"F":13,"G":13,"H":14,"I":11,"J":12,"K":44}); wl.freeze_panes="A2"
ch=LineChart(); ch.title="Cumulative return: portfolio vs CAC 40"; ch.height=8; ch.width=18
ch.add_data(Reference(wl,min_col=6,max_col=7,min_row=1,max_row=len(_log)+1),titles_from_data=True)
ch.set_categories(Reference(wl,min_col=1,min_row=2,max_row=len(_log)+1)); ch.y_axis.number_format='0%'; ch.x_axis.number_format="dd/mm"; ch.y_axis.majorGridlines=None
ch.series[0].graphicalProperties.line.solidFill="17365D"; ch.series[1].graphicalProperties.line.solidFill="ED7D31"
wl.add_chart(ch,"M2")
PR=f"'Performance Log'!$D$3:$D${LOG+1}"; MR=f"'Performance Log'!$E$3:$E${LOG+1}"

# ---------- Dashboard
hdr(wd,1,["NEXT CHALLENGE — LIVE DASHBOARD","Value","Note"])
db=[
("Capital (input)",CAP,'#,##0.00',"Next Challenge individual allocation"),
("Current portfolio value (€)",f"=Holdings!H{R1+2}",'#,##0.00',"From Holdings (current prices)"),
("P&L since start (€)",f"=B3-Settings_Base",'#,##0.00;[Red]-#,##0.00',""),
("Return since start (NextWise basis)",f"=B3/Settings_Base-1",'0.00%;[Red]-0.00%',"Base = capital + free shares (as NextWise)"),
("CAC 40 return since first log date",f"=IFERROR(LOOKUP(2,1/('Performance Log'!G2:G{LOG+1}<>\"\"),'Performance Log'!G2:G{LOG+1}),\"\")",'0.00%;[Red]-0.00%',"Performance Log"),
("Portfolio return (Performance Log)",f"=IFERROR(LOOKUP(2,1/('Performance Log'!F2:F{LOG+1}<>\"\"),'Performance Log'!F2:F{LOG+1}),\"\")",'0.00%;[Red]-0.00%',"Uses NextWise values you log"),
("Max drawdown (log)",f"=IFERROR(MIN('Performance Log'!I2:I{LOG+1}),\"\")",'0.00%',""),
("Observations in log",f"=COUNT({PR})",'0',"Risk stats need ≥ 10 observations"),
("Volatility (annualized, log)",f'=IF(B9<10,"n/a",_xlfn.STDEV.S({PR})*SQRT(252))','0.00%',"Approximate: a few October sessions are missing from the log"),
("Sharpe (annualized, log)",f'=IF(B9<10,"n/a",(AVERAGE({PR})-((1+B13)^(1/252)-1))/_xlfn.STDEV.S({PR})*SQRT(252))','0.00',"Annualised from less than 3 months: not a forecast"),
("Beta vs CAC 40 (log)",f'=IF(B9<10,"n/a",_xlfn.COVARIANCE.S({PR},{MR})/_xlfn.VAR.S({MR}))','0.00',""),
("Risk-free rate (input)",0.02,'0.00%',"Placeholder 2%"),
("Rules status",f"=IF(COUNTIF('Rules Check'!D2:D7,\"BREACH\")=0,\"All OK\",\"BREACH – see Rules Check\")",'@',"Contest + UCITS 5/10/40"),
("Lines flagged TRIM",f'=COUNTIF(Holdings!O2:O{NR+1},"TRIM*")','0',"See Holdings › Status"),
("Largest line",f"=INDEX(Holdings!A2:A{NR+1},MATCH(MAX(Holdings!L2:L{NR+1}),Holdings!L2:L{NR+1},0))",'@',f"=TEXT(MAX(Holdings!L2:L{NR+1}),\"0.00%\")"),
("Sum of lines > 5%","='Rules Check'!C6",'0.00%',"Limit 40%"),
("HHI","='Rules Check'!C8",'0.0000',"Lower = better"),
("Cash weight","='Rules Check'!C10",'0.00%',"Kept close to zero; the bond ETFs are the buffer"),
("Best line (P&L %)",f"=INDEX(Holdings!A2:A{NR+1},MATCH(MAX(Holdings!K2:K{NR+1}),Holdings!K2:K{NR+1},0))",'@',f"=TEXT(MAX(Holdings!K2:K{NR+1}),\"+0.0%;-0.0%\")"),
("Worst line (P&L %)",f"=INDEX(Holdings!A2:A{NR+1},MATCH(MIN(Holdings!K2:K{NR+1}),Holdings!K2:K{NR+1},0))",'@',f"=TEXT(MIN(Holdings!K2:K{NR+1}),\"+0.0%;-0.0%\")"),
("Ex-ante risk (APTimum)",f"{_apt['vol']:.1%} vol · β {_apt['beta']:.2f}",'@',f"Report of {_apt_date:%d/%m/%Y}"),
]
for i,(a,v,fm,n) in enumerate(db,start=2):
    wd.cell(i,1,a).font=F(b=True,color=NAVY); c=wd.cell(i,2,v); c.number_format=fm; c.alignment=Alignment(horizontal="right"); c.font=F()
    wd.cell(i,3,n).font=F(color="404040")
inp(wd["B2"],YEL); inp(wd["B13"],YEL)
wd.conditional_formatting.add("B14",FormulaRule(formula=['B14="All OK"'],fill=grn)); wd.conditional_formatting.add("B14",FormulaRule(formula=['B14<>"All OK"'],fill=red))
wd.conditional_formatting.add("B15",CellIsRule(operator="greaterThan",formula=["0"],fill=red))
W(wd,{"A":36,"B":20,"C":40}); wd.freeze_panes="A2"
wb.defined_names["Settings_Capital"]=DefinedName("Settings_Capital",attr_text="Dashboard!$B$2")
wb.defined_names["Settings_Base"]=DefinedName("Settings_Base",attr_text=f"Holdings!$H${R1+3}")
pc=PieChart(); pc.title="Allocation (market value)"; pc.height=9; pc.width=13
pc.add_data(Reference(wh,min_col=8,min_row=1,max_row=N+1),titles_from_data=True); pc.set_categories(Reference(wh,min_col=2,min_row=2,max_row=N+1))
wd.add_chart(pc,"E2")
bc=BarChart(); bc.type="bar"; bc.title="P&L % by line"; bc.height=10; bc.width=13; bc.legend=None
bc.add_data(Reference(wh,min_col=11,min_row=1,max_row=N+1),titles_from_data=True); bc.set_categories(Reference(wh,min_col=2,min_row=2,max_row=N+1))
bc.y_axis.number_format='0%'; bc.series[0].graphicalProperties.solidFill="5B9BD5"; bc.y_axis.majorGridlines=None
wd.add_chart(bc,"E21")
lc=LineChart(); lc.title="Cumulative return vs CAC 40"; lc.height=9; lc.width=13
lc.add_data(Reference(wl,min_col=6,max_col=7,min_row=1,max_row=len(_log)+1),titles_from_data=True)
lc.set_categories(Reference(wl,min_col=1,min_row=2,max_row=len(_log)+1)); lc.y_axis.number_format='0%'; lc.x_axis.number_format="dd/mm"; lc.x_axis.delete=False; lc.y_axis.delete=False; lc.x_axis.tickLblPos="low"
lc.series[0].graphicalProperties.line.solidFill="17365D"; lc.series[1].graphicalProperties.line.solidFill="ED7D31"
wd.add_chart(lc,"M2")

for w in wb:
    for row in w.iter_rows():
        for c in row:
            f=c.font
            if f is None or f.name!="Arial": c.font=Font(name="Arial",size=10,b=f.b if f else None,i=f.i if f else None,color=f.color if f else None)
wb.save(ROOT / "excel" / "03_Live_Tracker.xlsx"); print("ok", R1, "as of", ASOF.date(), "cash reconciliation", _diff)
