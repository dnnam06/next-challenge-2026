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

# name, ticker, type, sector, last price (NextWise close 06/11/2026), target weight
H=[
('Air Liquide', 'AI.PA', 'Stock', 'Industrial Gases', 187.58, 0.09),
('TotalEnergies', 'TTE.PA', 'Stock', 'Energy', 78.19, 0.09),
('iShares MSCI World Swap PEA', 'WPEA', 'ETF', 'Global equities (ETF)', 6.73, 0.09),
('BNP Paribas Easy STOXX Europe 600', 'ETZ', 'ETF', 'European equities (ETF)', 20.66, 0.05),
('AXA', 'CS.PA', 'Stock', 'Insurance', 45.14, 0.045),
('Capgemini', 'CAP.PA', 'Stock', 'IT Services', 117.7, 0.045),
('Crédit Agricole', 'ACA.PA', 'Stock', 'Banking', 15.31, 0.045),
('Danone', 'BN.PA', 'Stock', 'Food & Beverages', 68.28, 0.045),
('Engie', 'ENGI.PA', 'Stock', 'Utilities', 24.26, 0.045),
('Euronext', 'ENX.PA', 'Stock', 'Financial Services / Exchanges', 165.5, 0.045),
('Legrand', 'LR.PA', 'Stock', 'Electrical Equipment', 127.4, 0.045),
('Michelin', 'ML.PA', 'Stock', 'Tyres / Automotive', 31.21, 0.045),
('Orange', 'ORA.PA', 'Stock', 'Telecommunications', 15.12, 0.045),
('Sanofi', 'SAN.PA', 'Stock', 'Healthcare / Pharmaceuticals', 84.92, 0.045),
('Thales', 'HO.PA', 'Stock', 'Aerospace / Defense', 223.4, 0.045),
('iShares Core EUR Govt Bond', 'IEGA', 'ETF', 'Euro government bonds (ETF)', 104.79, 0.045),
("L'Oréal", 'OR.PA', 'Stock', 'Cosmetics / Consumer Goods', 435.0, 0.025),
('Unilever', 'UNA', 'Stock', 'Consumer Staples (Home & Personal Care, NL/UK)', 58.59, 0.045),
('Ahold Delhaize', 'AD', 'Stock', 'Food Retail (US/Benelux)', 34.58, 0.045),
('Wolters Kluwer', 'WKL', 'Stock', 'Professional Information & Software', 85.88, 0.02),
('Amundi EUR Overnight Return', 'CSH', 'ETF', 'Money market (ETF)', 114.83, 0.043),
('Snam', 'SRG', 'Stock', 'Gas infrastructure (Italy)', 6.0, 0.025),
('Amundi MSCI Emerging Markets', 'AEEM', 'ETF', 'Emerging-market equities (ETF)', 6.63, 0.038),
('KBC Group', 'KBC', 'Stock', 'Banking (Belgium)', 108.05, 0.02),
('Amundi Euro Gov Bond 1-3Y', 'MTA', 'ETF', 'Euro government bonds 1-3y (ETF)', 128.07, 0.044),
]
TX=[("IEGA","Buy",21,105.19),("CA.PA","Buy",135,16.45),("CS.PA","Buy",52,43.01),("ML.PA","Buy",66,33.99),("HO.PA","Buy",10,227.8),("ENGI.PA","Buy",95,23.59),
("BN.PA","Buy",37,60.82),("CAP.PA","Buy",19,117.95),("LR.PA","Buy",16,130.0),("ACA.PA","Buy",143,15.85),("SAN.PA","Buy",31,72.31),("ORA.PA","Buy",155,14.38),
("ENX.PA","Buy",13,168.5),("TTE.PA","Buy",56,80.92),("AI.PA","Buy",26,170.96),("ETZ","Buy",212,21.02),("WPEA","Buy",625,7.13),
("TTE.PA","Free",1,77.58),("THEP.PA","Free",1,65.0),("GLE.PA","Free",1,62.5),("ORA.PA","Free",1,14.23),("OR.PA","Free",1,374.05),("ENX.PA","Free",1,161.7),("ENGI.PA","Free",1,22.71),("AI.PA","Free",1,167.94),
("UNA","Buy",38,58.36,dt.datetime(2026,10,19),"Euronext Amsterdam, limit order filled 19/10/2026"),
("CASH","Cash",1,4.47,dt.datetime(2026,10,19),"Reconciliation to NextWise cash €970.22 (rounding of execution prices)"),
("CA.PA","Sell",135,14.01,dt.datetime(2026,10,22),"Profit warning 20/10 (riots in France) → replaced by Ahold Delhaize"),
("AD","Buy",57,32.49,dt.datetime(2026,10,22),"Euronext Amsterdam; replaces Carrefour (lower beta, mostly US sales)"),
("ETZ","Sell",95,21.07,dt.datetime(2026,10,22),"Trim ETZ (0.92 correlated with CAC 40) to fund Wolters Kluwer"),
("GLE.PA","Sell",1,61.08,dt.datetime(2026,10,22),"Odd free share sold for simpler management"),
("THEP.PA","Sell",1,61.60,dt.datetime(2026,10,23),"Odd free share sold for simpler management"),
("WKL","Buy",12,86.00,dt.datetime(2026,10,23),"Euronext Amsterdam; half position (~2%), low correlation with portfolio"),
("OR.PA","Buy",2,429.20,dt.datetime(2026,10,23),"Added after Q3 beat (+7.7% LFL); limit €430 to avoid chasing the gap"),
("IEGA","Sell",21,105.31,dt.datetime(2026,10,29),"Euro govt bonds → money market (ECB may still hike; duration risk)"),
("CSH","Buy",19,114.82,dt.datetime(2026,10,29),"Amundi EUR Overnight Return (FR0010510800), replaces IEGA"),
("SRG","Buy",205,6.12,dt.datetime(2026,10,30),"Euronext Milan; 21st line, regulated gas infrastructure, low beta, outside France"),
("TTE.PA","Sell",14,85.33,dt.datetime(2026,11,2),"Trim to ~7% to lower concentration (HHI)"),
("AI.PA","Sell",7,181.06,dt.datetime(2026,11,2),"Trim to ~7% to lower concentration (HHI)"),
("WPEA","Buy",60,7.088,dt.datetime(2026,11,2),"Top-up world ETF to ~9.4% (look-through keeps HHI low)"),
("AEEM","Buy",265,7.335,dt.datetime(2026,11,2),"Amundi MSCI Emerging Markets (LU1681045370); 22nd line"),
("CSH","Sell",19,114.83,dt.datetime(2026,11,4),"Money-market ETF counted as cash by NextWise"),
("ACA.PA","Sell",72,15.19,dt.datetime(2026,11,4),"Half switch to KBC (France exposure, highest marginal risk)"),
("ML.PA","Sell",33,32.60,dt.datetime(2026,11,4),"Half sale (high marginal risk, weak volumes)"),
("WKL","Buy",12,89.04,dt.datetime(2026,11,4),"Second half after good nine-month update"),
("KBC","Buy",9,116.60,dt.datetime(2026,11,4),"Euronext Brussels; replaces half of Credit Agricole"),
("MTA","Buy",18,127.89,dt.datetime(2026,11,4),"Short euro government bonds; counted as an investment, not cash")]
N=len(H); EXTRA=4; NR=N+EXTRA   # 4 empty rows for new lines (e.g. IEGA / Veolia)
CAP=50000; TXN=300; LOG=150
wb=openpyxl.Workbook(); wb.remove(wb.active)

# ---------- Start Here
ws=wb.create_sheet("Start Here"); ws.sheet_properties.tabColor="5B9BD5"
ws.merge_cells("A1:B1"); ws["A1"]="NEXT CHALLENGE 2026–27 — LIVE PORTFOLIO TRACKER (Nhat Nam Duong)"
ws["A1"].font=F(b=True,color="FFFFFF",size=13); ws["A1"].fill=HF
rows=[
("What this file does","Tracks the real Next Challenge portfolio (€50,000 virtual capital, 05/10/2026 → 09/04/2027): positions, P&L, contest rules (≥10 stocks, ≥4 sectors, ≤15% per line, UCITS 5/10/40, HHI), rebalancing needs and performance/risk vs the CAC 40."),
("1 · Transactions","Log EVERY executed order (date, ticker, Buy/Sell, quantity, execution price). Holdings quantities, average cost and cash are calculated from this log. Pre-filled with your purchases (16/10/2026) and the 8 free shares granted by the contest (side = 'Free': counted in holdings and cost, no cash impact)."),
("2 · Holdings","Update the green 'Current price' column whenever you review (e.g. weekly and before each monthly ranking). To add a new line, type its name/ticker/type/sector in one of the 4 empty rows and log the trade in Transactions with the SAME ticker."),
("3 · Rebalance","Flags lines drifting toward the 5% / 10% limits and suggests how many shares to sell/buy to return to the target weight (yellow column in Holdings)."),
("4 · Performance Log","Add one row per review date: the total portfolio value shown on NextWise and the CAC 40 close. Return, volatility, Sharpe, max drawdown, beta and tracking error update automatically."),
("5 · Dashboard","One-page summary: value, P&L, return vs CAC 40, rule status, alerts, best/worst lines, charts."),
("Colour code","Blue text on green/yellow = inputs you edit · black = formulas · red/green cell highlights = alerts / OK."),
("Prices pre-filled","Euronext official closes of 23/10/2026 (live.euronext.com). Cash = €50,000 − purchases + sales + a reconciliation row so that it matches NextWise (€1,243.57 on 23/10). Return uses the NextWise basis: €50,000 + free shares at grant value (Holdings › Starting value)."),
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
("Number of lines above 5%","≤ 4 (practical)",f'=COUNTIF({WR},">0.05")','<=4',"0","With 4 lines ≤10% the 40% bucket is safe"),
("HHI (Σ weight²)","lower = better",f"=SUMPRODUCT({WR},{WR})",None,"0.0000","Contest metric; 1/HHI ≈ effective number of lines"),
("Effective number of lines (1/HHI)","higher = better","=IFERROR(1/C8,\"\")",None,"0.0","~17–18 for this portfolio"),
("Cash weight","target ≈ 3–6%",f"=Holdings!L{R1+1}",None,"0.00%","Buffer for limit orders/rebalancing; too much cash dilutes returns"),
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
c=wl.cell(2,1,dt.datetime(2026,10,16)); c.number_format="dd/mm/yyyy"; inp(c)
c=wl.cell(2,2,51291.37); inp(c); c.number_format='#,##0.00'
c=wl.cell(2,3,7956.70); inp(c); c.number_format='#,##0.00'
wl.cell(2,11,"Estimate: 16/10 closes + cash before Unilever (€3,187.90)").font=F(i=True,color="7F7F7F")
c=wl.cell(3,1,dt.datetime(2026,10,19)); c.number_format="dd/mm/yyyy"; c=wl.cell(3,2,50865.54); c.number_format='#,##0.00'; c=wl.cell(3,3,7868.05); c.number_format='#,##0.00'
wl.cell(3,11,"NextWise value at close 19/10/2026 (after Unilever purchase)").font=F(i=True,color="7F7F7F")
c=wl.cell(4,1,dt.datetime(2026,10,23)); c.number_format="dd/mm/yyyy"; c=wl.cell(4,2,50799.89); c.number_format='#,##0.00'; c=wl.cell(4,3,7782.82); c.number_format='#,##0.00'
wl.cell(4,11,"NextWise value 23/10/2026 (after Carrefour→Ahold, ETZ→Wolters Kluwer, +2 L'Oréal)").font=F(i=True,color="7F7F7F")
for _r,(_d,_v,_c,_n) in enumerate([((2026,10,26),51082.34,7847.32,"NextWise value at close"),((2026,10,28),51138.56,7886.96,"NextWise value at close"),((2026,10,29),51539.25,7970.22,"NextWise value at close (after IEGA → CSH)"),((2026,10,30),51832.02,7969.42,"NextWise value at close; Snam added; October ranking 30th (16.71 pts)"),((2026,11,2),51793.73,8047.69,"After TTE/AI trim -> WPEA/AEEM"),((2026,11,3),51631.76,8020.31,"NextWise value at close"),((2026,11,4),52562.62,8177.89,"US midterms rally; CSH->MTA, ACA/ML halves -> KBC/WKL"),((2026,11,5),52659.39,8205.37,"Nasdaq -5.5% (AI sell-off)"),((2026,11,6),52134.15,8139.00,"NextWise value at close"),((2026,11,9),52353.78,8233.30,"NextWise value at close"),((2026,11,10),52556.99,8278.59,"US CPI above forecast"),((2026,11,11),52970.26,8332.87,"AI rebound (CoreWeave)"),((2026,11,12),53187.43,8361.36,"Incl. EUR 17.77 Unilever dividend; Nvidia CEO resigns"),((2026,11,13),53457.15,8368.89,"NextWise value at close"),((2026,11,16),53349.56,8352.00,"NextWise value at close"),((2026,11,17),52518.47,8216.78,"AI sell-off before Nvidia results"),((2026,11,18),52109.72,8146.83,"NextWise value at close"),((2026,11,19),51604.86,8080.99,"Hawkish Fed minutes"),((2026,11,20),51163.58,7927.75,"AI sell-off; CAC -5.3% on the week")],start=5):
    c=wl.cell(_r,1,dt.datetime(*_d)); c.number_format="dd/mm/yyyy"; c=wl.cell(_r,2,_v); c.number_format='#,##0.00'; c=wl.cell(_r,3,_c); c.number_format='#,##0.00'
    wl.cell(_r,11,_n).font=F(i=True,color="7F7F7F")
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
ch.add_data(Reference(wl,min_col=6,max_col=7,min_row=1,max_row=LOG+1),titles_from_data=True)
ch.set_categories(Reference(wl,min_col=1,min_row=2,max_row=LOG+1)); ch.y_axis.number_format='0%'; ch.x_axis.number_format="dd/mm"; ch.y_axis.majorGridlines=None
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
("Volatility (annualized, log)",f'=IF(B9<10,"n/a",_xlfn.STDEV.S({PR})*SQRT(252))','0.00%',"Assumes daily log entries"),
("Sharpe (annualized, log)",f'=IF(B9<10,"n/a",(AVERAGE({PR})-((1+B13)^(1/252)-1))/_xlfn.STDEV.S({PR})*SQRT(252))','0.00',"Contest metric"),
("Beta vs CAC 40 (log)",f'=IF(B9<10,"n/a",_xlfn.COVARIANCE.S({PR},{MR})/_xlfn.VAR.S({MR}))','0.00',""),
("Risk-free rate (input)",0.02,'0.00%',"Placeholder 2%"),
("Rules status",f"=IF(COUNTIF('Rules Check'!D2:D7,\"BREACH\")=0,\"All OK\",\"BREACH – see Rules Check\")",'@',"Contest + UCITS 5/10/40"),
("Lines flagged TRIM",f'=COUNTIF(Holdings!O2:O{NR+1},"TRIM*")','0',"See Holdings › Status"),
("Largest line",f"=INDEX(Holdings!A2:A{NR+1},MATCH(MAX(Holdings!L2:L{NR+1}),Holdings!L2:L{NR+1},0))",'@',f"=TEXT(MAX(Holdings!L2:L{NR+1}),\"0.00%\")"),
("Sum of lines > 5%","='Rules Check'!C6",'0.00%',"Limit 40%"),
("HHI","='Rules Check'!C8",'0.0000',"Lower = better"),
("Cash weight","='Rules Check'!C10",'0.00%',"Target ≈ 3–6%"),
("Best line (P&L %)",f"=INDEX(Holdings!A2:A{NR+1},MATCH(MAX(Holdings!K2:K{NR+1}),Holdings!K2:K{NR+1},0))",'@',f"=TEXT(MAX(Holdings!K2:K{NR+1}),\"+0.0%;-0.0%\")"),
("Worst line (P&L %)",f"=INDEX(Holdings!A2:A{NR+1},MATCH(MIN(Holdings!K2:K{NR+1}),Holdings!K2:K{NR+1},0))",'@',f"=TEXT(MIN(Holdings!K2:K{NR+1}),\"+0.0%;-0.0%\")"),
("Ex-ante risk (Jan–Sep 2026 data)","8.7% vol · β 0.40",'@',"Static estimate from the analysis, 23/10/2026"),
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
lc.add_data(Reference(wl,min_col=6,max_col=7,min_row=1,max_row=LOG+1),titles_from_data=True)
lc.set_categories(Reference(wl,min_col=1,min_row=2,max_row=LOG+1)); lc.y_axis.number_format='0%'; lc.x_axis.number_format="dd/mm"
lc.series[0].graphicalProperties.line.solidFill="17365D"; lc.series[1].graphicalProperties.line.solidFill="ED7D31"
wd.add_chart(lc,"M2")

for w in wb:
    for row in w.iter_rows():
        for c in row:
            f=c.font
            if f is None or f.name!="Arial": c.font=Font(name="Arial",size=10,b=f.b if f else None,i=f.i if f else None,color=f.color if f else None)
wb.save("tracker.xlsx"); print("ok",R1)
