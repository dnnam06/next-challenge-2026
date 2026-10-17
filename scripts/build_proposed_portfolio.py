import openpyxl, datetime as dt
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.chart import LineChart, Reference, BarChart, PieChart

# name, key, ticker, type, sector, ISIN/venue, budget, price 13-14/10, limit buffer
H=[
("iShares MSCI World Swap PEA (WPEA)","WPEA","WPEA","ETF","Global equities (ETF)","IE0002XZSHO1 · Euronext Paris",4500,7.221,0.005),
("BNP Paribas Easy STOXX Europe 600 (ETZ)","ETZ","ETZ","ETF","European equities (ETF)","FR0011550193 · Euronext Paris",4500,21.045,0.005),
("Air Liquide","AI","AI.PA","Stock","Industrial Gases","FR0000120073 · Euronext Paris",4500,170.34,0.003),
("TotalEnergies","TTE","TTE.PA","Stock","Energy","FR0000120271 · Euronext Paris",4500,80.17,0.003),
("Euronext","ENX","ENX.PA","Stock","Financial Services / Exchanges","NL0006294274 · Euronext Paris",2250,166.00,0.003),
("Orange","ORA","ORA.PA","Stock","Telecommunications","FR0000133308 · Euronext Paris",2250,13.88,0.003),
("Crédit Agricole","ACA","ACA.PA","Stock","Banking","FR0000045072 · Euronext Paris",2250,15.805,0.003),
("Sanofi","SAN","SAN.PA","Stock","Healthcare / Pharmaceuticals","FR0000120578 · Euronext Paris",2250,70.74,0.003),
("Legrand","LR","LR.PA","Stock","Electrical Equipment","FR0010307819 · Euronext Paris",2250,135.35,0.003),
("Danone","BN","BN.PA","Stock","Food & Beverages","FR0000120644 · Euronext Paris",2250,60.28,0.003),
("Capgemini","CAP","CAP.PA","Stock","IT Services","FR0000125338 · Euronext Paris",2250,118.00,0.003),
("Carrefour","CA","CA.PA","Stock","Food Retail","FR0000120172 · Euronext Paris",2250,16.165,0.003),
("Engie","ENGI","ENGI.PA","Stock","Utilities","FR0010208488 · Euronext Paris",2250,23.30,0.003),
("Thales","HO","HO.PA","Stock","Aerospace / Defense","FR0000121329 · Euronext Paris",2250,224.70,0.003),
("AXA","CS","CS.PA","Stock","Insurance","FR0000120628 · Euronext Paris",2250,42.45,0.003),
("Michelin","ML","ML.PA","Stock","Tyres / Automotive","FR001400AJ45 · Euronext Paris",2250,33.85,0.003),
("iShares Core EUR Govt Bond (IEGA)","IEGA","IEGA","ETF","Euro government bonds (ETF)","IE00B4WXJJ64 · Euronext Amsterdam",2250,104.69,0.005),
]
N=len(H); CAPITAL=50000
def load(k):
    rows=[[f"{d[8:10]}/{d[5:7]}",c] for d,c in (l.strip().split(',') for l in open(f'data/prices/{k}.csv').readlines()[1:] if l.strip())]
    return [(dt.datetime(2026,int(r[0][3:5]),int(r[0][:2])),float(r[1])) for r in rows]
cac=load('CAC40'); dates=[d for d,_ in cac]; T=len(dates); LR_=T+1
prices={h[1]:load(h[1]) for h in H}
for h in H: assert [d for d,_ in prices[h[1]]]==dates, h[1]

NAVY="17365D"; LBL="EAF3F8"; GREEN="E2F0D9"; YEL="FFF2CC"
def F(**k): return Font(name="Arial", **({"size":10}|k))
thin=Side(style="thin", color="BFBFBF"); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
HFILL=PatternFill("solid", fgColor=NAVY)
def header(ws,row,vals,start=1):
    for i,v in enumerate(vals):
        c=ws.cell(row,start+i,v); c.font=F(b=True,color="FFFFFF"); c.fill=HFILL
        c.alignment=Alignment(wrap_text=True,vertical="center",horizontal="center"); c.border=BOX
def widths(ws,d):
    for k,v in d.items(): ws.column_dimensions[k].width=v
def inp(c,fill=GREEN): c.fill=PatternFill("solid",fgColor=fill); c.font=F(color="0000FF")

wb=openpyxl.Workbook(); wb.remove(wb.active)
tick=[h[2] for h in H]; PC=[L(2+i) for i in range(N)]; PCL=PC[-1]; CACC=L(2+N)
NS=sum(1 for h in H if h[3]=="Stock")

# ---------------- Start Here
ws=wb.create_sheet("Start Here"); ws.sheet_properties.tabColor="5B9BD5"
ws.merge_cells("A1:B1"); ws["A1"]="NEXT CHALLENGE — PROPOSED PORTFOLIO: RISK ANALYSIS & ORDER PLAN"
ws["A1"].font=F(b=True,color="FFFFFF",size=13); ws["A1"].fill=HFILL
rows=[
("Purpose",f"Back-test of the proposed €{CAPITAL:,} Next Challenge portfolio (17 lines: {NS} stocks + 3 ETFs) as if it had been bought on 02/01/2026 and held to 30/09/2026 ({T} sessions), using the same methodology as the CAC 40 workbook. The 'Order Plan' sheet converts the same allocation into share quantities and limit prices for the live contest."),
("Allocation logic","4 'large' lines at €4,500 (9%) — MSCI World ETF, STOXX Europe 600 ETF, Air Liquide, TotalEnergies — and 13 'small' lines at €2,250 (4.5%). Stocks come from a minimum-variance optimisation on the 40 CAC 40 stocks (Jan–Sep 2026); ETFs add geographic and asset-class diversification. ≈5.5% of capital stays in cash."),
("Contest rules (individual)","≥10 stocks, ≥4 sectors, no line >15%. Scoring also uses Sharpe, HHI, line/sector diversification, diversification ratio and the UCITS 5/10/40 rule (no line >10%; lines >5% together ≤40%). See 'Rules Check'."),
("Sheets","Dashboard · Risk Analysis · Holdings · Rules Check · Order Plan · Daily Prices · Daily Returns · Portfolio · Stock Drawdowns · Stock Risk · Correlation."),
("Price basis","Euronext official closing prices, adjusted for corporate actions only; dividends are NOT included (price return). IEGA is a distributing bond ETF: its price drops on ex-dividend days (≈15/01 and 16/07) without the coupon being credited, so the back-test understates its return by roughly 2%."),
("Data source",f"Euronext Live historical data per ISIN (live.euronext.com), retrieved 15/10/2026. WPEA/ETZ/stocks: Euronext Paris; IEGA: Euronext Amsterdam. Order-plan prices are the latest closes available (13–14/10/2026)."),
("Inputs (blue text, green/yellow fill)","Holdings: budget per line · Risk Analysis: capital and risk-free rate · Order Plan: current price and limit buffer. Everything else is formula-driven."),
("Important caveat","The stock selection was optimised on the same Jan–Sep 2026 data used in this back-test, so the back-test is flattering (in-sample). Out-of-sample (fit Jan–Jun, test Jul–Sep) the minimum-variance approach returned −2.8% vs −5.2% for the CAC 40. Not investment advice."),
]
for i,(a,b) in enumerate(rows,start=2):
    ws.cell(i,1,a).font=F(b=True,color=NAVY); ws.cell(i,1).fill=PatternFill("solid",fgColor=LBL); ws.cell(i,1).alignment=Alignment(vertical="top",wrap_text=True)
    ws.cell(i,2,b).alignment=Alignment(wrap_text=True,vertical="top"); ws.cell(i,2).font=F()
widths(ws,{"A":27,"B":120}); ws.freeze_panes="A2"

# ---------------- Risk Analysis (created now so refs are stable; placed later)
wa=wb.create_sheet("Risk Analysis")
# ---------------- Holdings
wh=wb.create_sheet("Holdings"); wh.sheet_properties.tabColor="5B9BD5"
header(wh,1,["Company / ETF","Ticker","Type","Sector","Target Budget (€)","Entry Price 02/01 (€)","Whole Shares","Invested (€)","Residual vs Budget (€)","Weight on Capital","ISIN / listing"])
for i,h in enumerate(H):
    r=i+2
    wh.cell(r,1,h[0]); wh.cell(r,2,h[2]); wh.cell(r,3,h[3]); wh.cell(r,4,h[4])
    c=wh.cell(r,5,h[6]); inp(c); c.number_format='#,##0.00'
    wh.cell(r,6,f"=IFERROR('Daily Prices'!{PC[i]}2,\"\")").number_format='#,##0.000'
    wh.cell(r,7,f'=IFERROR(INT(E{r}/F{r}),"")')
    wh.cell(r,8,f'=IFERROR(F{r}*G{r},"")').number_format='#,##0.00'
    wh.cell(r,9,f'=IFERROR(E{r}-H{r},"")').number_format='#,##0.00'
    wh.cell(r,10,f"=IFERROR(H{r}/'Risk Analysis'!$B$2,\"\")").number_format='0.00%'
    wh.cell(r,11,h[5])
TR=N+2
wh.cell(TR,1,"TOTAL INVESTED"); 
for cc,f,fm in [(5,f"=SUM(E2:E{N+1})",'#,##0.00'),(8,f"=SUM(H2:H{N+1})",'#,##0.00'),(9,f"=SUM(I2:I{N+1})",'#,##0.00'),(10,f"=SUM(J2:J{N+1})",'0.00%')]:
    wh.cell(TR,cc,f).number_format=fm
wh.cell(TR+1,1,"CASH (capital − invested)"); wh.cell(TR+1,8,f"='Risk Analysis'!B2-H{TR}").number_format='#,##0.00'
wh.cell(TR+1,10,f"=H{TR+1}/'Risk Analysis'!B2").number_format='0.00%'
for rr in (TR,TR+1):
    for cc in range(1,12): wh.cell(rr,cc).font=F(b=True); wh.cell(rr,cc).fill=PatternFill("solid",fgColor=GREEN)
widths(wh,{"A":36,"B":10,"C":8,"D":28,"E":15,"F":15,"G":12,"H":14,"I":15,"J":13,"K":32}); wh.freeze_panes="B2"

# ---------------- Daily Prices / Returns / Drawdowns
wp=wb.create_sheet("Daily Prices"); wp.sheet_properties.tabColor="5B9BD5"
header(wp,1,["Date"]+tick+["CAC 40","Data source / notes"])
for t in range(T):
    r=t+2; wp.cell(r,1,dates[t]).number_format="dd/mm/yyyy"
    for i,h in enumerate(H): wp.cell(r,2+i,prices[h[1]][t][1]).number_format='#,##0.000'
    wp.cell(r,2+N,cac[t][1]).number_format='#,##0.00'
NC=L(3+N)
for r,txt in [(2,"Euronext official closes (EUR), corporate-action adjusted, not dividend-adjusted. Source: live.euronext.com, retrieved 15/10/2026."),(3,"IEGA = Euronext Amsterdam line; distributing (price drops on ex-dividend dates)."),(4,"Holidays excluded: 01/01, 03/04, 06/04/2026.")]:
    wp[f"{NC}{r}"]=txt; wp[f"{NC}{r}"].alignment=Alignment(wrap_text=True,vertical="top")
widths(wp,{"A":12,NC:46}); [widths(wp,{c:10}) for c in PC+[CACC]]; wp.freeze_panes="B2"

wr=wb.create_sheet("Daily Returns"); wr.sheet_properties.tabColor="5B9BD5"
header(wr,1,["Date"]+tick+["CAC 40"])
for t in range(T):
    r=t+2; wr.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    if t==0: continue
    for col in PC+[CACC]:
        c=wr[f"{col}{r}"]; c.value=f"=IFERROR('Daily Prices'!{col}{r}/'Daily Prices'!{col}{r-1}-1,\"\")"; c.number_format='0.00%'
widths(wr,{"A":12}); [widths(wr,{c:9}) for c in PC+[CACC]]; wr.freeze_panes="B2"

# ---------------- Portfolio
wo=wb.create_sheet("Portfolio"); wo.sheet_properties.tabColor="5B9BD5"
header(wo,1,["Date","Invested Value (€)","Cash (€)","Total Portfolio Value (€)","Portfolio Daily Return","CAC 40 Daily Return","CAC 40 Cumulative Return","Running Peak (€)","Drawdown","Portfolio Cumulative Return","Portfolio Index (base 100)","CAC 40 Index (base 100)","Active Return (Port − CAC)","CAC 40 Drawdown"])
for t in range(T):
    r=t+2
    wo.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    wo.cell(r,2,f"=IF(COUNT('Daily Prices'!B{r}:{PCL}{r})<{N},\"\",MMULT('Daily Prices'!B{r}:{PCL}{r},Holdings!$G$2:$G${N+1}))")
    wo.cell(r,3,f"=Holdings!$H${TR+1}")
    wo.cell(r,4,f'=IF(OR(B{r}="",C{r}=""),"",B{r}+C{r})')
    if t==0: wo.cell(r,7,0)
    else:
        wo.cell(r,5,f'=IFERROR(D{r}/D{r-1}-1,"")'); wo.cell(r,6,f"=IFERROR('Daily Returns'!{CACC}{r},\"\")")
        wo.cell(r,7,f'=IF(OR(G{r-1}="",F{r}=""),"",(1+G{r-1})*(1+F{r})-1)')
        wo.cell(r,13,f'=IFERROR(E{r}-F{r},"")')
    wo.cell(r,8,f'=IF(D{r}="","",MAX($D$2:D{r}))'); wo.cell(r,9,f'=IFERROR(D{r}/H{r}-1,"")')
    wo.cell(r,10,f"=IFERROR(D{r}/'Risk Analysis'!$B$2-1,\"\")")
    wo.cell(r,11,f'=IFERROR(100*(1+J{r}),"")'); wo.cell(r,12,f'=IFERROR(100*(1+G{r}),"")')
    wo.cell(r,14,f"=IFERROR('Daily Prices'!{CACC}{r}/MAX('Daily Prices'!${CACC}$2:{CACC}{r})-1,\"\")")
    for cc in (2,3,4,8): wo.cell(r,cc).number_format='#,##0.00'
    for cc in (5,6,7,9,10,13,14): wo.cell(r,cc).number_format='0.00%'
    for cc in (11,12): wo.cell(r,cc).number_format='0.0'
widths(wo,{"A":12,"B":16,"C":12,"D":18,"E":13,"F":13,"G":14,"H":15,"I":11,"J":14,"K":13,"L":13,"M":14,"N":12}); wo.freeze_panes="B2"
def linechart(title,h=9,w=22):
    ch=LineChart(); ch.title=title; ch.height=h; ch.width=w
    ch.add_data(Reference(wo,min_col=11,max_col=12,min_row=1,max_row=LR_),titles_from_data=True)
    ch.set_categories(Reference(wo,min_col=1,min_row=2,max_row=LR_)); ch.x_axis.number_format="mmm"; ch.y_axis.majorGridlines=None
    ch.series[0].graphicalProperties.line.solidFill="17365D"; ch.series[1].graphicalProperties.line.solidFill="ED7D31"
    for s in ch.series: s.graphicalProperties.line.width=20000; s.smooth=False
    return ch
wo.add_chart(linechart("Proposed portfolio vs CAC 40 (base 100 = 02/01/2026)"),"P2")

wd=wb.create_sheet("Stock Drawdowns"); wd.sheet_properties.tabColor="5B9BD5"
header(wd,1,["Date"]+tick)
for t in range(T):
    r=t+2; wd.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    for col in PC:
        c=wd[f"{col}{r}"]; c.value=f"=IFERROR('Daily Prices'!{col}{r}/MAX('Daily Prices'!${col}$2:{col}{r})-1,\"\")"; c.number_format='0.00%'
widths(wd,{"A":12}); [widths(wd,{c:9}) for c in PC]; wd.freeze_panes="B2"

# ---------------- Stock Risk
wk=wb.create_sheet("Stock Risk"); wk.sheet_properties.tabColor="5B9BD5"
header(wk,1,["Company / ETF","Ticker","Sector","Period Return","Daily Volatility","Annualized Volatility","Beta vs CAC 40","Max Drawdown","Invested (€)","Contribution to P&L (€)","Annualized Sharpe","Correlation vs CAC 40","Contribution to Portfolio Risk"])
mk=f"'Daily Returns'!${CACC}$3:${CACC}${LR_}"
for i,h in enumerate(H):
    r=i+2; col=PC[i]; rng=f"'Daily Returns'!{col}3:{col}{LR_}"
    wk.cell(r,1,h[0]); wk.cell(r,2,h[2]); wk.cell(r,3,h[4])
    wk.cell(r,4,f"=IFERROR(('Daily Prices'!{col}{LR_}/'Daily Prices'!{col}2)-1,\"\")")
    wk.cell(r,5,f'=IFERROR(_xlfn.STDEV.S({rng}),"")'); wk.cell(r,6,f'=IFERROR(E{r}*SQRT(252),"")')
    wk.cell(r,7,f'=IFERROR(_xlfn.COVARIANCE.S({rng},{mk})/_xlfn.VAR.S({mk}),"")')
    wk.cell(r,8,f"=IFERROR(MIN('Stock Drawdowns'!{col}2:{col}{LR_}),\"\")")
    wk.cell(r,9,f"=Holdings!H{r}")
    wk.cell(r,10,f"=IFERROR(('Daily Prices'!{col}{LR_}-'Daily Prices'!{col}2)*Holdings!G{r},\"\")")
    wk.cell(r,11,f"=IFERROR((AVERAGE({rng})-((1+'Risk Analysis'!$B$12)^(1/252)-1))*SQRT(252)/E{r},\"\")")
    wk.cell(r,12,f'=IFERROR(CORREL({rng},{mk}),"")')
    # risk contribution ≈ w_i * cov(r_i, r_p) / var(r_p)
    wk.cell(r,13,f"=IFERROR(Holdings!J{r}*_xlfn.COVARIANCE.S({rng},Portfolio!$E$3:$E${LR_})/_xlfn.VAR.S(Portfolio!$E$3:$E${LR_}),\"\")")
    for cc in (4,5,6,8,13): wk.cell(r,cc).number_format='0.00%'
    for cc in (7,11,12): wk.cell(r,cc).number_format='0.00'
    for cc in (9,10): wk.cell(r,cc).number_format='#,##0.00'
SR=N+2
wk.cell(SR,1,"TOTAL / AVERAGE")
for cc,f,fm in [(4,f"=AVERAGE(D2:D{N+1})",'0.00%'),(6,f"=AVERAGE(F2:F{N+1})",'0.00%'),(7,f"=AVERAGE(G2:G{N+1})",'0.00'),(8,f"=AVERAGE(H2:H{N+1})",'0.00%'),(9,f"=SUM(I2:I{N+1})",'#,##0.00'),(10,f"=SUM(J2:J{N+1})",'#,##0.00'),(13,f"=SUM(M2:M{N+1})",'0.00%')]:
    wk.cell(SR,cc,f).number_format=fm
wk.cell(SR+1,6,f"=SUMPRODUCT(F2:F{N+1},Holdings!J2:J{N+1})").number_format='0.00%'
wk.cell(SR+1,1,"Weighted average annualized volatility (for diversification ratio)")
for cc in range(1,14): wk.cell(SR,cc).font=F(b=True); wk.cell(SR,cc).fill=PatternFill("solid",fgColor=GREEN)
wk.cell(SR+2,1,"Contribution to portfolio risk sums to 100% (cash adds no risk). A line whose risk share far exceeds its weight is a risk concentrator.").font=F(i=True,color="7F7F7F")
red=PatternFill("solid",fgColor="F8CBAD"); grn=PatternFill("solid",fgColor="C6EFCE")
for colL in ("D","J"):
    wk.conditional_formatting.add(f"{colL}2:{colL}{N+1}",CellIsRule(operator="lessThan",formula=["0"],fill=red))
    wk.conditional_formatting.add(f"{colL}2:{colL}{N+1}",CellIsRule(operator="greaterThan",formula=["0"],fill=grn))
widths(wk,{"A":36,"B":10,"C":28,"D":12,"E":12,"F":13,"G":11,"H":12,"I":12,"J":15,"K":11,"L":12,"M":14}); wk.freeze_panes="C2"

# ---------------- Correlation
wc=wb.create_sheet("Correlation"); wc.sheet_properties.tabColor="5B9BD5"
header(wc,1,["Correlation"]+tick+["CAC 40"])
allc=PC+[CACC]
for i,a in enumerate(allc):
    r=i+2; c=wc.cell(r,1,(tick+["CAC 40"])[i]); c.font=F(b=True,color="FFFFFF"); c.fill=HFILL; c.border=BOX
    for j,b in enumerate(allc):
        x=wc.cell(r,2+j,f"=IFERROR(CORREL('Daily Returns'!{a}$3:{a}${LR_},'Daily Returns'!{b}$3:{b}${LR_}),\"\")"); x.number_format='0.00'
rngc=f"B2:{L(1+len(allc))}{len(allc)+1}"
wc.conditional_formatting.add(rngc,ColorScaleRule(start_type='num',start_value=-0.4,start_color='5B9BD5',mid_type='num',mid_value=0.2,mid_color='FFFFFF',end_type='num',end_value=1,end_color='F8696B'))
avg=len(allc)+3
wc.cell(avg,1,"Average pairwise correlation among the 17 holdings (excl. diagonal)").font=F(b=True)
inner=f"B2:{PCL}{N+1}"
wc.cell(avg,9,f"=(SUM({inner})-{N})/({N}*{N}-{N})").number_format='0.00'
widths(wc,{"A":11}); [widths(wc,{c:8}) for c in allc]; wc.freeze_panes="B2"

# ---------------- Rules Check
wq=wb.create_sheet("Rules Check"); wq.sheet_properties.tabColor="C00000"
header(wq,1,["Line","Type","Sector","Weight at entry","Weight at 30/09 (drifted)","> 5% at entry?","> 5% at 30/09?"])
for i,h in enumerate(H):
    r=i+2
    wq.cell(r,1,f"=Holdings!A{r}"); wq.cell(r,2,f"=Holdings!C{r}"); wq.cell(r,3,f"=Holdings!D{r}")
    wq.cell(r,4,f"=Holdings!J{r}").number_format='0.00%'
    wq.cell(r,5,f"=IFERROR('Daily Prices'!{PC[i]}{LR_}*Holdings!G{r}/Portfolio!$D${LR_},\"\")").number_format='0.00%'
    wq.cell(r,6,f'=IF(D{r}>0.05,"Yes","")'); wq.cell(r,7,f'=IF(E{r}>0.05,"Yes","")')
wq.conditional_formatting.add(f"D2:E{N+1}",CellIsRule(operator="greaterThan",formula=["0.1"],fill=red))
wq.conditional_formatting.add(f"D2:E{N+1}",CellIsRule(operator="between",formula=["0.05","0.1"],fill=PatternFill("solid",fgColor=YEL)))
q0=N+3
header(wq,q0,["Rule","Limit","At entry","Status","At 30/09","Status","Note"])
rules=[
("Number of individual stocks","≥ 10",f'=COUNTIF(B2:B{N+1},"Stock")',f'=COUNTIF(B2:B{N+1},"Stock")',">=10","Contest rule (individual)"),
("Number of distinct sectors","≥ 4",f"=SUMPRODUCT(1/COUNTIF(C2:C{N+1},C2:C{N+1}))",f"=SUMPRODUCT(1/COUNTIF(C2:C{N+1},C2:C{N+1}))",">=4","ETF categories counted as their own sector"),
("Largest single line","≤ 15%",f"=MAX(D2:D{N+1})",f"=MAX(E2:E{N+1})","<=0.15","Contest rule (individual)"),
("UCITS: largest line","≤ 10%",f"=MAX(D2:D{N+1})",f"=MAX(E2:E{N+1})","<=0.10","5/10/40 rule (scored)"),
("UCITS: sum of lines > 5%","≤ 40%",f'=SUMIF(D2:D{N+1},">0.05")',f'=SUMIF(E2:E{N+1},">0.05")',"<=0.40","5/10/40 rule (scored)"),
("HHI (sum of squared weights)","lower is better",f"=SUMPRODUCT(D2:D{N+1},D2:D{N+1})",f"=SUMPRODUCT(E2:E{N+1},E2:E{N+1})",None,"Equal-weight 17 lines ≈ 0.059; cash excluded"),
("Cash weight","—",f"=Holdings!J{TR+1}",f"=Portfolio!C{LR_}/Portfolio!D{LR_}",None,"Buffer for limit orders and rebalancing"),
]
for k,(a,lim,f0,f1,cond,note) in enumerate(rules):
    r=q0+1+k
    wq.cell(r,1,a).font=F(b=True,color=NAVY); wq.cell(r,2,lim)
    c0=wq.cell(r,3,f0); c1=wq.cell(r,5,f1)
    fm='0' if k<2 else ('0.000' if k==5 else '0.00%')
    c0.number_format=fm; c1.number_format=fm
    if cond:
        wq.cell(r,4,f'=IF(C{r}{cond},"OK","BREACH")'); wq.cell(r,6,f'=IF(E{r}{cond},"OK","BREACH")')
    wq.cell(r,7,note)
for col in ("D","F"):
    wq.conditional_formatting.add(f"{col}{q0+1}:{col}{q0+len(rules)}",CellIsRule(operator="equal",formula=['"OK"'],fill=grn))
    wq.conditional_formatting.add(f"{col}{q0+1}:{col}{q0+len(rules)}",CellIsRule(operator="equal",formula=['"BREACH"'],fill=red))
wq.cell(q0+len(rules)+2,1,"Weights at 30/09 show how buy-and-hold drift moves lines toward the 5%/10% limits — check before each monthly ranking and trim lines that drift above ~4.9% (small) or ~9.8% (large).").font=F(i=True,color="7F7F7F")
widths(wq,{"A":36,"B":14,"C":26,"D":14,"E":16,"F":12,"G":40}); wq.freeze_panes="A2"

# ---------------- Order Plan
wl=wb.create_sheet("Order Plan"); wl.sheet_properties.tabColor="00B050"
header(wl,1,["Company / ETF","Ticker","Budget (€)","Latest price (€)","Price date","Quantity","Value at price (€)","Weight on capital","Limit buffer","Limit price (€)","Cash reserved at limit (€)"])
for i,h in enumerate(H):
    r=i+2
    wl.cell(r,1,h[0]); wl.cell(r,2,h[2]); wl.cell(r,3,f"=Holdings!E{r}").number_format='#,##0.00'
    c=wl.cell(r,4,h[7]); inp(c); c.number_format='#,##0.000'
    wl.cell(r,5,"13/10/2026" if h[1] in ("ENX","ORA","SAN") else "14/10/2026")
    wl.cell(r,6,f"=INT(C{r}/D{r})")
    wl.cell(r,7,f"=F{r}*D{r}").number_format='#,##0.00'
    wl.cell(r,8,f"=G{r}/'Risk Analysis'!$B$2").number_format='0.00%'
    c=wl.cell(r,9,h[8]); inp(c,YEL); c.number_format='0.0%'
    wl.cell(r,10,f"=ROUND(D{r}*(1+I{r}),3)").number_format='#,##0.000'
    wl.cell(r,11,f"=F{r}*J{r}").number_format='#,##0.00'
OR_=N+2
wl.cell(OR_,1,"TOTAL")
for cc,f,fm in [(3,f"=SUM(C2:C{N+1})",'#,##0.00'),(7,f"=SUM(G2:G{N+1})",'#,##0.00'),(8,f"=SUM(H2:H{N+1})",'0.00%'),(11,f"=SUM(K2:K{N+1})",'#,##0.00')]:
    wl.cell(OR_,cc,f).number_format=fm
wl.cell(OR_+1,1,"Cash left after all orders fill at limit"); wl.cell(OR_+1,11,f"='Risk Analysis'!B2-K{OR_}").number_format='#,##0.00'
wl.cell(OR_+2,1,"Enough cash for all pending orders?"); wl.cell(OR_+2,11,f'=IF(K{OR_+1}>=0,"Yes","NO – reduce quantities")')
for rr in (OR_,OR_+1,OR_+2):
    for cc in range(1,12): wl.cell(rr,cc).font=F(b=True); wl.cell(rr,cc).fill=PatternFill("solid",fgColor=GREEN)
tips=["How to use: overwrite 'Latest price' (green) with the price shown on the Next Challenge platform just before ordering; quantity, limit and cash update automatically.",
"Limit buffer (yellow): +0.3% for large-cap stocks, +0.5% for ETFs; raise to 0.5–0.8% on very volatile days, never above ~1%. Prices on the platform are delayed 15 min.",
"Place orders between ~09:30 and 17:00; if an order has not filled after ~30 min, cancel and re-enter at the new price rather than chasing.",
"Check on the platform that every line (especially IEGA, Euronext Amsterdam) is tradable; if not, move its budget to a defensive stock such as Veolia or Bureau Veritas."]
for k,t in enumerate(tips):
    c=wl.cell(OR_+4+k,1,t); c.font=F(i=True,color="404040"); wl.merge_cells(start_row=OR_+4+k,start_column=1,end_row=OR_+4+k,end_column=11); c.alignment=Alignment(wrap_text=True); wl.row_dimensions[OR_+4+k].height=28
widths(wl,{"A":36,"B":10,"C":12,"D":13,"E":12,"F":10,"G":15,"H":12,"I":11,"J":13,"K":17}); wl.freeze_panes="B2"

# ---------------- Risk Analysis content
wa.sheet_properties.tabColor=NAVY
header(wa,1,["Metric","Value","How to interpret / notes"])
P=f"Portfolio!E3:E{LR_}"; M=f"Portfolio!F3:F{LR_}"
ra=[
("Initial capital (€)",CAPITAL,'#,##0.00',"Next Challenge individual allocation (input)."),
("Ending portfolio value (€)",f'=IFERROR(LOOKUP(2,1/(Portfolio!D2:D{LR_}<>""),Portfolio!D2:D{LR_}),"")','#,##0.00',"Value on 30/09/2026 (back-test)."),
("Portfolio period return",'=IFERROR(B3/B2-1,"")','0.00%',"Price return incl. cash drag."),
("CAC 40 period return",f'=IFERROR(LOOKUP(2,1/(Portfolio!G2:G{LR_}<>""),Portfolio!G2:G{LR_}),"")','0.00%',"Benchmark."),
("Excess return vs CAC 40",'=IFERROR(B4-B5,"")','0.00%',""),
("Portfolio daily volatility",f'=IFERROR(_xlfn.STDEV.S({P}),"")','0.00%',"Sample std. dev. of daily returns."),
("Portfolio annualized volatility",'=IFERROR(B7*SQRT(252),"")','0.00%',"× SQRT(252)."),
("Maximum drawdown",f'=IFERROR(MIN(Portfolio!I2:I{LR_}),"")','0.00%',"Worst peak-to-trough fall."),
("Portfolio beta vs CAC 40",f'=IFERROR(_xlfn.COVARIANCE.S({P},{M})/_xlfn.VAR.S({M}),"")','0.00',"Market sensitivity."),
("Annualized Sharpe ratio",f'=IFERROR((AVERAGE({P})-((1+B12)^(1/252)-1))*SQRT(252)/B7,"")','0.00',"Contest scoring metric."),
("Annual risk-free rate (input)",0.02,'0.00%',"Yellow input; 2% placeholder."),
("Number of daily observations",f'=COUNT({P})','0',f"Should be {T-1}."),
("Correlation with CAC 40",f'=IFERROR(CORREL({P},{M}),"")','0.00',""),
("Tracking error (annualized)",f'=IFERROR(_xlfn.STDEV.S(Portfolio!M3:M{LR_})*SQRT(252),"")','0.00%',""),
("CAC 40 annualized volatility",f'=IFERROR(_xlfn.STDEV.S({M})*SQRT(252),"")','0.00%',""),
("CAC 40 maximum drawdown",f'=IFERROR(MIN(Portfolio!N2:N{LR_}),"")','0.00%',""),
("Weighted avg. line volatility",f"='Stock Risk'!F{SR+1}",'0.00%',"Σ weight × line volatility (cash = 0)."),
("Diversification ratio",'=IFERROR(B18/B8,"")','0.00',"Weighted avg. volatility / portfolio volatility (contest metric; higher = better)."),
("HHI at entry",f"='Rules Check'!C{q0+6}",'0.000',"Contest metric; lower = less concentrated."),
("Sharpe of CAC 40 (same period)",f'=IFERROR((AVERAGE({M})-((1+B12)^(1/252)-1))*SQRT(252)/_xlfn.STDEV.S({M}),"")','0.00',"Benchmark Sharpe for comparison."),
("Reference: CAC 40 40-stock equal-budget portfolio",-0.0105,'0.00%',"From the CAC 40 workbook (same period, buy-and-hold)."),
]
for i,(a,v,fm,n) in enumerate(ra,start=2):
    wa.cell(i,1,a).font=F(b=True,color=NAVY); c=wa.cell(i,2,v); c.number_format=fm; c.font=F()
    wa.cell(i,3,n).alignment=Alignment(wrap_text=True); wa.cell(i,3).font=F()
    if i in (2,12): inp(c,YEL)
    if a.startswith("Reference"): c.font=F(color="0000FF")
widths(wa,{"A":44,"B":18,"C":70}); wa.freeze_panes="A2"

# ---------------- Dashboard
wdb=wb.create_sheet("Dashboard",1); wdb.sheet_properties.tabColor=NAVY
header(wdb,1,["PROPOSED PORTFOLIO — DASHBOARD (back-test 02/01–30/09/2026)","Value","Note"])
db=[
("Initial capital (€)","='Risk Analysis'!B2",'#,##0.00',"Next Challenge allocation"),
("Ending value (€)","='Risk Analysis'!B3",'#,##0.00',"30/09/2026"),
("Portfolio return","='Risk Analysis'!B4",'0.00%',"Buy-and-hold, price return"),
("CAC 40 return","='Risk Analysis'!B5",'0.00%',"Benchmark"),
("Excess return vs CAC 40","='Risk Analysis'!B6",'0.00%',""),
("Annualized volatility","='Risk Analysis'!B8",'0.00%',"vs CAC 40 below"),
("CAC 40 annualized volatility","='Risk Analysis'!B16",'0.00%',""),
("Maximum drawdown","='Risk Analysis'!B9",'0.00%',"vs CAC 40 below"),
("CAC 40 maximum drawdown","='Risk Analysis'!B17",'0.00%',""),
("Beta vs CAC 40","='Risk Analysis'!B10",'0.00',""),
("Sharpe ratio (portfolio)","='Risk Analysis'!B11",'0.00',"Contest metric"),
("Sharpe ratio (CAC 40)","='Risk Analysis'!B21",'0.00',""),
("Diversification ratio","='Risk Analysis'!B19",'0.00',"Contest metric"),
("HHI at entry","='Risk Analysis'!B20",'0.000',"Contest metric"),
("Average pairwise correlation",f"=Correlation!I{avg}",'0.00',"Among the 17 holdings"),
("Best line",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MAX('Stock Risk'!D2:D{N+1}),'Stock Risk'!D2:D{N+1},0))",'@',f"=TEXT(MAX('Stock Risk'!D2:D{N+1}),\"+0.0%;-0.0%\")"),
("Worst line",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MIN('Stock Risk'!D2:D{N+1}),'Stock Risk'!D2:D{N+1},0))",'@',f"=TEXT(MIN('Stock Risk'!D2:D{N+1}),\"+0.0%;-0.0%\")"),
("Rules at entry (UCITS 5/10/40 & contest)",f"=IF(COUNTIF('Rules Check'!D{q0+1}:D{q0+5},\"BREACH\")=0,\"All OK\",\"Check Rules\")",'@',"See Rules Check"),
("Rules after drift (30/09)",f"=IF(COUNTIF('Rules Check'!F{q0+1}:F{q0+5},\"BREACH\")=0,\"All OK\",\"Rebalance needed\")",'@',"Buy-and-hold drift"),
("Cash needed for live orders (€)",f"='Order Plan'!K{OR_}",'#,##0.00',"At limit prices (Order Plan)"),
]
for i,(a,v,fm,n) in enumerate(db,start=2):
    wdb.cell(i,1,a).font=F(b=True,color=NAVY); c=wdb.cell(i,2,v); c.number_format=fm; c.alignment=Alignment(horizontal="right"); c.font=F()
    wdb.cell(i,3,n).font=F()
widths(wdb,{"A":40,"B":18,"C":30}); wdb.freeze_panes="A2"
wdb.add_chart(linechart("Proposed portfolio vs CAC 40 (base 100)",8,20),"E2")
pc=PieChart(); pc.title="Allocation at entry"; pc.height=9; pc.width=12
pc.add_data(Reference(wh,min_col=8,min_row=1,max_row=N+1),titles_from_data=True); pc.set_categories(Reference(wh,min_col=2,min_row=2,max_row=N+1))
wdb.add_chart(pc,"E19")
bc=BarChart(); bc.type="bar"; bc.title="Period return by line"; bc.height=9; bc.width=12; bc.legend=None
bc.add_data(Reference(wk,min_col=4,min_row=1,max_row=N+1),titles_from_data=True); bc.set_categories(Reference(wk,min_col=2,min_row=2,max_row=N+1))
bc.y_axis.number_format='0%'; bc.series[0].graphicalProperties.solidFill="5B9BD5"; bc.y_axis.majorGridlines=None
wdb.add_chart(bc,"L19")

order=["Start Here","Dashboard","Risk Analysis","Holdings","Rules Check","Order Plan","Daily Prices","Daily Returns","Portfolio","Stock Drawdowns","Stock Risk","Correlation"]
wb._sheets=[wb[n] for n in order]
for w in wb:
    for row in w.iter_rows():
        for c in row:
            f=c.font
            if f is None or f.name!="Arial": c.font=Font(name="Arial",size=10,b=f.b if f else None,i=f.i if f else None,color=f.color if f else None)
wb.save("prop.xlsx"); print("ok", q0, OR_, SR, avg)
