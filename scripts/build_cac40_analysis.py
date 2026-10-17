import openpyxl, datetime as dt
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.chart import LineChart, Reference, BarChart
from openpyxl.comments import Comment

STOCKS = [  # name, file key, ticker, sector, ISIN, venue
("Accor","AC","AC.PA","Hotels / Travel","FR0000120404","XPAR"),
("Air Liquide","AI","AI.PA","Industrial Gases","FR0000120073","XPAR"),
("Airbus","AIR","AIR.PA","Aerospace / Defense","NL0000235190","XPAR"),
("ArcelorMittal","MT","MT.AS","Steel / Basic Materials","LU1598757687","XAMS"),
("AXA","CS","CS.PA","Insurance","FR0000120628","XPAR"),
("BNP Paribas","BNP","BNP.PA","Banking","FR0000131104","XPAR"),
("Bouygues","EN","EN.PA","Construction / Telecom","FR0000120503","XPAR"),
("Bureau Veritas","BVI","BVI.PA","Testing & Certification","FR0006174348","XPAR"),
("Capgemini","CAP","CAP.PA","IT Services","FR0000125338","XPAR"),
("Carrefour","CA","CA.PA","Food Retail","FR0000120172","XPAR"),
("Crédit Agricole","ACA","ACA.PA","Banking","FR0000045072","XPAR"),
("Danone","BN","BN.PA","Food & Beverages","FR0000120644","XPAR"),
("Dassault Systèmes","DSY","DSY.PA","Software","FR0014003TT8","XPAR"),
("Eiffage","FGR","FGR.PA","Construction / Concessions","FR0000130452","XPAR"),
("Engie","ENGI","ENGI.PA","Utilities","FR0010208488","XPAR"),
("EssilorLuxottica","EL","EL.PA","Healthcare / Eyewear","FR0000121667","XPAR"),
("Eurofins Scientific","ERF","ERF.PA","Testing / Laboratories","FR0014000MR3","XPAR"),
("Euronext","ENX","ENX.PA","Financial Services / Exchanges","NL0006294274","XPAR"),
("Hermès","RMS","RMS.PA","Luxury Goods","FR0000052292","XPAR"),
("Kering","KER","KER.PA","Luxury Goods","FR0000121485","XPAR"),
("L'Oréal","OR","OR.PA","Cosmetics / Consumer Goods","FR0000120321","XPAR"),
("Legrand","LR","LR.PA","Electrical Equipment","FR0010307819","XPAR"),
("LVMH","MC","MC.PA","Luxury Goods","FR0000121014","XPAR"),
("Michelin","ML","ML.PA","Tyres / Automotive","FR001400AJ45","XPAR"),
("Orange","ORA","ORA.PA","Telecommunications","FR0000133308","XPAR"),
("Pernod Ricard","RI","RI.PA","Spirits","FR0000120693","XPAR"),
("Publicis Groupe","PUB","PUB.PA","Advertising / Media","FR0000130577","XPAR"),
("Renault","RNO","RNO.PA","Automotive","FR0000131906","XPAR"),
("Safran","SAF","SAF.PA","Aerospace / Propulsion","FR0000073272","XPAR"),
("Saint-Gobain","SGO","SGO.PA","Building Materials","FR0000125007","XPAR"),
("Sanofi","SAN","SAN.PA","Healthcare / Pharmaceuticals","FR0000120578","XPAR"),
("Schneider Electric","SU","SU.PA","Energy Management / Automation","FR0000121972","XPAR"),
("Société Générale","GLE","GLE.PA","Banking","FR0000130809","XPAR"),
("Stellantis","STLAP","STLAP.PA","Automotive","NL00150001Q9","XPAR"),
("STMicroelectronics","STMPA","STMPA.PA","Semiconductors","NL0000226223","XPAR"),
("Thales","HO","HO.PA","Aerospace / Defense Electronics","FR0000121329","XPAR"),
("TotalEnergies","TTE","TTE.PA","Energy","FR0000120271","XPAR"),
("Unibail-Rodamco-Westfield","URW","URW.PA","Real Estate","FR0013326246","XPAR"),
("Veolia","VIE","VIE.PA","Environmental Services","FR0000124141","XPAR"),
("Vinci","DG","DG.PA","Infrastructure / Concessions","FR0000125486","XPAR"),
]
N=len(STOCKS); assert N==40
def load(k):
    rows=[[f"{d[8:10]}/{d[5:7]}",c] for d,c in (l.strip().split(',') for l in open(f'data/prices/{k}.csv').readlines()[1:] if l.strip())]
    return [(dt.datetime(2026,int(r[0][3:5]),int(r[0][:2])),float(r[1])) for r in rows]
cac=load('CAC40'); dates=[d for d,_ in cac]; T=len(dates)   # 191
prices={s[1]:load(s[1]) for s in STOCKS}
for s in STOCKS: assert [d for d,_ in prices[s[1]]]==dates
FR=2; LR_=FR+T-1   # rows 2..192
BUDGET=5000; CAPITAL=BUDGET*N

NAVY="17365D"; LBL="EAF3F8"; GREEN="E2F0D9"; YEL="FFF2CC"
F=lambda **k: Font(name="Arial", **({"size":10}|k))
thin=Side(style="thin", color="BFBFBF"); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
HFILL=PatternFill("solid", fgColor=NAVY)
def header(ws,row,vals,start=1):
    for i,v in enumerate(vals):
        c=ws.cell(row,start+i,v); c.font=F(b=True,color="FFFFFF"); c.fill=HFILL
        c.alignment=Alignment(wrap_text=True,vertical="center",horizontal="center"); c.border=BOX
def widths(ws,d):
    for k,v in d.items(): ws.column_dimensions[k].width=v
def style_all(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name!="Arial":
                c.font=F(b=c.font.b, color=c.font.color, i=c.font.i)

wb=openpyxl.Workbook(); wb.remove(wb.active)
tickers=[s[2] for s in STOCKS]
PC=[L(2+i) for i in range(N)]      # price columns B..AO
CACC=L(2+N)                         # AP
PCL=PC[-1]

# ---------- Start Here
ws=wb.create_sheet("Start Here"); ws.sheet_properties.tabColor="5B9BD5"
ws.merge_cells("A1:B1"); ws["A1"]="NEXT CHALLENGE — CAC 40 PORTFOLIO & RISK ANALYSIS (40 STOCKS)"
ws["A1"].font=F(b=True,color="FFFFFF",size=13); ws["A1"].fill=HFILL
rows=[
("Project objective",f"Analyze a hypothetical €{CAPITAL:,.0f} equal-budget portfolio holding all 40 CAC 40 constituents (€{BUDGET:,} per stock) from 01/01/2026 to 30/09/2026. First trading session: 02/01/2026; last: 30/09/2026 ({T} sessions)."),
("Universe","The 40 CAC 40 members in force throughout 2026. Euronext's March, June and September 2026 reviews announced no change to the CAC 40, so the same 40 stocks apply for the whole period."),
("Step 1 — Holdings","Open Holdings. Budget is €5,000 per stock (green input cells). Entry price links to the first session in Daily Prices; whole-share quantities and residual cash calculate automatically. Hermès (≈€2,100/share) can only be bought 2 times, so it carries a large residual cash amount."),
("Step 2 — Daily Prices",f"Official Euronext closing prices for each stock (columns B:{PCL}) and the CAC 40 index close (column {CACC}). Market holidays (01/01, 03/04 Good Friday, 06/04 Easter Monday) are excluded; no prices are invented."),
("Step 3 — Daily Returns","Simple daily returns from consecutive closes. The first row has no return."),
("Step 4 — Portfolio","Buy-and-hold: fixed whole-share quantities × daily close (MMULT) + initial residual cash. No rebalancing, no dividends reinvested, no transaction costs."),
("Step 5 — Risk Analysis","Portfolio return vs CAC 40, daily/annualized volatility, max drawdown, beta, Sharpe, tracking error and excess return. Stock Risk ranks all 40 stocks."),
("Step 6 — Correlation","40×40 correlation matrix of daily returns with a colour scale (red = high correlation). Correlation is not causation and rises in stressed markets."),
("Step 7 — Conclusion","See Dashboard → Key findings, then write your own interpretation: return vs benchmark, best/worst stocks, volatility, drawdown, diversification, limitations, what you would change."),
("Price basis","Euronext official closing prices, adjusted only for corporate actions (splits, bonus shares — e.g. Air Liquide 1-new-for-10 bonus share issue in June 2026; Euronext also adjusts earlier Kering and Carrefour prices for their corporate actions). Dividends are NOT included → this is a price-return analysis, consistent with the CAC 40 price index. The 10-stock template used Yahoo dividend-adjusted closes, so early-period prices there differ slightly from these."),
("Data source","Euronext Live historical price download (live.euronext.com, 'Historical Data', per ISIN, 01/01/2026–30/09/2026), retrieved 15/10/2026. ArcelorMittal uses its Euronext Amsterdam (EUR) line. Cross-check: 30/09/2026 closes match the template for all 10 overlapping stocks and every CAC 40 close matches exactly."),
("Colour legend","Navy = headers · Green fill = budget inputs (Holdings) · Yellow fill = assumptions (Risk Analysis) · all other numbers are formulas."),
]
for i,(a,b) in enumerate(rows,start=2):
    ws.cell(i,1,a).font=F(b=True,color=NAVY); ws.cell(i,1).fill=PatternFill("solid",fgColor=LBL)
    ws.cell(i,1).alignment=Alignment(vertical="top")
    ws.cell(i,2,b).alignment=Alignment(wrap_text=True,vertical="top")
widths(ws,{"A":27,"B":120}); ws.freeze_panes="A2"

# ---------- Holdings
wh=wb.create_sheet("Holdings"); wh.sheet_properties.tabColor="5B9BD5"
header(wh,1,["Company","Ticker","Sector","Target Budget (€)","Entry Price (€)","Whole Shares","Invested (€)","Residual Cash (€)",f"Weight on €{CAPITAL:,.0f}","ISIN / listing"])
for i,s in enumerate(STOCKS):
    r=i+2; col=PC[i]
    wh.cell(r,1,s[0]); wh.cell(r,2,s[2]); wh.cell(r,3,s[3])
    c=wh.cell(r,4,BUDGET); c.fill=PatternFill("solid",fgColor=GREEN); c.font=F(color="0000FF")
    wh.cell(r,5,f"=IFERROR('Daily Prices'!{col}2,\"\")").fill=PatternFill("solid",fgColor=GREEN)
    wh.cell(r,6,f'=IFERROR(INT(D{r}/E{r}),"")')
    wh.cell(r,7,f'=IFERROR(E{r}*F{r},"")'); wh.cell(r,8,f'=IFERROR(D{r}-G{r},"")')
    wh.cell(r,9,f"=IFERROR(G{r}/'Risk Analysis'!$B$2,\"\")")
    wh.cell(r,10,f"{s[4]} · Euronext {'Paris' if s[5]=='XPAR' else 'Amsterdam'}")
    for cc in (4,5,7,8): wh.cell(r,cc).number_format='#,##0.00'
    wh.cell(r,9).number_format='0.00%'
TR=N+2
wh.cell(TR,1,"TOTAL")
for cc,f in [(4,f"=SUM(D2:D{N+1})"),(7,f"=SUM(G2:G{N+1})"),(8,f"=SUM(H2:H{N+1})"),(9,f"=SUM(I2:I{N+1})")]:
    wh.cell(TR,cc,f).number_format='0.00%' if cc==9 else '#,##0.00'
for cc in range(1,11):
    wh.cell(TR,cc).font=F(b=True); wh.cell(TR,cc).fill=PatternFill("solid",fgColor=GREEN)
widths(wh,{"A":26,"B":12,"C":32,"D":16,"E":15,"F":13,"G":15,"H":16,"I":16,"J":34}); wh.freeze_panes="B2"

# ---------- Daily Prices
wp=wb.create_sheet("Daily Prices"); wp.sheet_properties.tabColor="5B9BD5"
header(wp,1,["Date"]+tickers+["CAC 40","Data source / notes"])
for t in range(T):
    r=t+2; wp.cell(r,1,dates[t]).number_format="dd/mm/yyyy"
    for i,s in enumerate(STOCKS): wp.cell(r,2+i,prices[s[1]][t][1]).number_format='#,##0.00'
    wp.cell(r,2+N,cac[t][1]).number_format='#,##0.00'
NC=L(3+N)
wp[f"{NC}2"]="Euronext official closing prices (EUR), corporate-action adjusted, not dividend-adjusted. Source: live.euronext.com historical data per ISIN, retrieved 15/10/2026."
wp[f"{NC}3"]="CAC 40 = index FR0003500008 (price index), Euronext."
wp[f"{NC}4"]="Excluded holidays: 01/01, 03/04, 06/04/2026."
for r in (2,3,4): wp[f"{NC}{r}"].alignment=Alignment(wrap_text=True,vertical="top")
widths(wp,{"A":12, NC:48}); [widths(wp,{c:11}) for c in PC+[CACC]]; wp.freeze_panes="B2"

# ---------- Daily Returns
wr=wb.create_sheet("Daily Returns"); wr.sheet_properties.tabColor="5B9BD5"
header(wr,1,["Date"]+tickers+["CAC 40"])
for t in range(T):
    r=t+2; wr.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    if t==0: continue
    for col in PC+[CACC]:
        c=wr[f"{col}{r}"]; c.value=f"=IFERROR('Daily Prices'!{col}{r}/'Daily Prices'!{col}{r-1}-1,\"\")"; c.number_format='0.00%'
widths(wr,{"A":12}); [widths(wr,{c:10}) for c in PC+[CACC]]; wr.freeze_panes="B2"

# ---------- Portfolio
wo=wb.create_sheet("Portfolio"); wo.sheet_properties.tabColor="5B9BD5"
header(wo,1,["Date","Invested Stock Value (€)","Cash (€)","Total Portfolio Value (€)","Portfolio Daily Return","CAC 40 Daily Return","CAC 40 Cumulative Return","Running Peak (€)","Drawdown","Portfolio Cumulative Return","Portfolio Index (base 100)","CAC 40 Index (base 100)"])
for t in range(T):
    r=t+2
    wo.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    wo.cell(r,2,f"=IF(COUNT('Daily Prices'!B{r}:{PCL}{r})<{N},\"\",MMULT('Daily Prices'!B{r}:{PCL}{r},Holdings!$F$2:$F${N+1}))")
    wo.cell(r,3,f"=IF(COUNT(Holdings!$F$2:$F${N+1})<{N},\"\",SUM(Holdings!$H$2:$H${N+1}))")
    wo.cell(r,4,f'=IF(OR(B{r}="",C{r}=""),"",B{r}+C{r})')
    if t==0: wo.cell(r,7,0)
    else:
        wo.cell(r,5,f'=IFERROR(D{r}/D{r-1}-1,"")'); wo.cell(r,6,f"=IFERROR('Daily Returns'!{CACC}{r},\"\")")
        wo.cell(r,7,f'=IF(OR(G{r-1}="",F{r}=""),"",(1+G{r-1})*(1+F{r})-1)')
    wo.cell(r,8,f'=IF(D{r}="","",MAX($D$2:D{r}))'); wo.cell(r,9,f'=IFERROR(D{r}/H{r}-1,"")')
    wo.cell(r,10,f"=IFERROR(D{r}/'Risk Analysis'!$B$2-1,\"\")")
    wo.cell(r,11,f'=IFERROR(100*(1+J{r}),"")'); wo.cell(r,12,f'=IFERROR(100*(1+G{r}),"")')
    for cc in (2,3,4,8): wo.cell(r,cc).number_format='#,##0.00'
    for cc in (5,6,7,9,10): wo.cell(r,cc).number_format='0.00%'
    for cc in (11,12): wo.cell(r,cc).number_format='0.0'
widths(wo,{"A":12,"B":20,"C":13,"D":20,"E":15,"F":15,"G":16,"H":16,"I":12,"J":16,"K":15,"L":15}); wo.freeze_panes="B2"
ch=LineChart(); ch.title="Portfolio vs CAC 40 (base 100 = 02/01/2026)"; ch.height=9; ch.width=22
ch.add_data(Reference(wo,min_col=11,max_col=12,min_row=1,max_row=LR_),titles_from_data=True)
ch.set_categories(Reference(wo,min_col=1,min_row=2,max_row=LR_)); ch.y_axis.title="Index"; ch.x_axis.number_format="mmm"
ch.series[0].graphicalProperties.line.solidFill="17365D"; ch.series[1].graphicalProperties.line.solidFill="ED7D31"
for s_ in ch.series: s_.graphicalProperties.line.width=20000; s_.smooth=False
ch.y_axis.majorGridlines=None
wo.add_chart(ch,"N2")

# ---------- Stock Drawdowns
wd=wb.create_sheet("Stock Drawdowns"); wd.sheet_properties.tabColor="5B9BD5"
header(wd,1,["Date"]+tickers)
for t in range(T):
    r=t+2; wd.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    for col in PC:
        c=wd[f"{col}{r}"]; c.value=f"=IFERROR('Daily Prices'!{col}{r}/MAX('Daily Prices'!${col}$2:{col}{r})-1,\"\")"; c.number_format='0.00%'
widths(wd,{"A":12}); [widths(wd,{c:10}) for c in PC]; wd.freeze_panes="B2"

# ---------- Stock Risk
wk=wb.create_sheet("Stock Risk"); wk.sheet_properties.tabColor="5B9BD5"
header(wk,1,["Company","Ticker","Sector","Period Return","Daily Volatility","Annualized Volatility","Beta vs CAC 40","Max Drawdown","Invested (€)","Contribution to P&L (€)","Annualized Sharpe","Correlation vs CAC 40","Rank (return)","Beat CAC 40?"])
for i,s in enumerate(STOCKS):
    r=i+2; col=PC[i]; rng=f"'Daily Returns'!{col}3:{col}{LR_}"; mk=f"'Daily Returns'!${CACC}$3:${CACC}${LR_}"
    wk.cell(r,1,s[0]); wk.cell(r,2,s[2]); wk.cell(r,3,s[3])
    wk.cell(r,4,f"=IFERROR(('Daily Prices'!{col}{LR_}/'Daily Prices'!{col}2)-1,\"\")")
    wk.cell(r,5,f'=IFERROR(_xlfn.STDEV.S({rng}),"")'); wk.cell(r,6,f'=IFERROR(E{r}*SQRT(252),"")')
    wk.cell(r,7,f'=IFERROR(_xlfn.COVARIANCE.S({rng},{mk})/_xlfn.VAR.S({mk}),"")')
    wk.cell(r,8,f"=IFERROR(MIN('Stock Drawdowns'!{col}2:{col}{LR_}),\"\")")
    wk.cell(r,9,f"=Holdings!G{r}")
    wk.cell(r,10,f"=IFERROR(('Daily Prices'!{col}{LR_}-'Daily Prices'!{col}2)*Holdings!F{r},\"\")")
    wk.cell(r,11,f"=IFERROR((AVERAGE({rng})-((1+'Risk Analysis'!$B$12)^(1/252)-1))*SQRT(252)/E{r},\"\")")
    wk.cell(r,12,f'=IFERROR(CORREL({rng},{mk}),"")')
    wk.cell(r,13,f'=IFERROR(RANK(D{r},$D$2:$D${N+1},0),"")')
    wk.cell(r,14,f"=IF(D{r}>'Risk Analysis'!$B$5,\"Yes\",\"No\")")
    for cc in (4,5,6,8): wk.cell(r,cc).number_format='0.00%'
    for cc in (7,11,12): wk.cell(r,cc).number_format='0.00'
    for cc in (9,10): wk.cell(r,cc).number_format='#,##0.00'
SR=N+2
wk.cell(SR,1,"TOTAL / AVERAGE")
wk.cell(SR,4,f"=AVERAGE(D2:D{N+1})"); wk.cell(SR,6,f"=AVERAGE(F2:F{N+1})"); wk.cell(SR,7,f"=AVERAGE(G2:G{N+1})")
wk.cell(SR,8,f"=AVERAGE(H2:H{N+1})"); wk.cell(SR,9,f"=SUM(I2:I{N+1})"); wk.cell(SR,10,f"=SUM(J2:J{N+1})")
wk.cell(SR,14,f'=COUNTIF(N2:N{N+1},"Yes")&" / {N}"')
for cc,fm in [(4,'0.00%'),(6,'0.00%'),(7,'0.00'),(8,'0.00%'),(9,'#,##0.00'),(10,'#,##0.00')]: wk.cell(SR,cc).number_format=fm
for cc in range(1,15): wk.cell(SR,cc).font=F(b=True); wk.cell(SR,cc).fill=PatternFill("solid",fgColor=GREEN)
wk.cell(SR+1,1,"Averages are simple (unweighted) means across the 40 stocks.").font=F(i=True,color="7F7F7F")
red=PatternFill("solid",fgColor="F8CBAD"); grn=PatternFill("solid",fgColor="C6EFCE")
for colL in ("D","J"):
    wk.conditional_formatting.add(f"{colL}2:{colL}{N+1}",CellIsRule(operator="lessThan",formula=["0"],fill=red))
    wk.conditional_formatting.add(f"{colL}2:{colL}{N+1}",CellIsRule(operator="greaterThan",formula=["0"],fill=grn))
widths(wk,{"A":26,"B":11,"C":30,"D":13,"E":13,"F":14,"G":12,"H":13,"I":13,"J":17,"K":12,"L":13,"M":10,"N":11}); wk.freeze_panes="C2"

# ---------- Correlation
wc=wb.create_sheet("Correlation"); wc.sheet_properties.tabColor="5B9BD5"
header(wc,1,["Correlation"]+tickers)
for i in range(N):
    r=i+2; c=wc.cell(r,1,tickers[i]); c.font=F(b=True,color="FFFFFF"); c.fill=HFILL; c.border=BOX
    for j in range(N):
        a,b=PC[i],PC[j]
        x=wc.cell(r,2+j,f"=IFERROR(CORREL('Daily Returns'!{a}$3:{a}${LR_},'Daily Returns'!{b}$3:{b}${LR_}),\"\")"); x.number_format='0.00'
        x.font=F(size=9)
rng=f"B2:{PCL}{N+1}"
wc.conditional_formatting.add(rng,ColorScaleRule(start_type='num',start_value=-0.2,start_color='5B9BD5',mid_type='num',mid_value=0.3,mid_color='FFFFFF',end_type='num',end_value=1,end_color='F8696B'))
avg=N+3
wc.cell(avg,1,"Average pairwise correlation (excl. diagonal)").font=F(b=True)
wc.cell(avg,4,f"=(SUM({rng})-{N})/({N}*{N}-{N})").number_format='0.00'
widths(wc,{"A":13}); [widths(wc,{c:7.5}) for c in PC]; wc.freeze_panes="B2"

# ---------- Risk Analysis
wa=wb.create_sheet("Risk Analysis",1); wa.sheet_properties.tabColor=NAVY
header(wa,1,["Metric","Value","How to interpret / notes"])
P=f"Portfolio!E3:E{LR_}"; M=f"Portfolio!F3:F{LR_}"
ra=[
("Initial capital (€)",f"=SUM(Holdings!D2:D{N+1})",'#,##0.00',"40 stocks × €5,000 budget (from Holdings)."),
("Ending portfolio value (€)",f'=IFERROR(LOOKUP(2,1/(Portfolio!D2:D{LR_}<>""),Portfolio!D2:D{LR_}),"")','#,##0.00',"Last populated portfolio value (30/09/2026)."),
("Portfolio period return",'=IFERROR(B3/B2-1,"")','0.00%',"Ending value / initial capital − 1 (price return, includes residual cash)."),
("CAC 40 period return",f'=IFERROR(LOOKUP(2,1/(Portfolio!G2:G{LR_}<>""),Portfolio!G2:G{LR_}),"")','0.00%',"Cumulative benchmark return from 02/01/2026."),
("Excess return vs CAC 40",'=IFERROR(B4-B5,"")','0.00%',"Positive = equal-weight portfolio beat the cap-weighted index."),
("Portfolio daily volatility",f'=IFERROR(_xlfn.STDEV.S({P}),"")','0.00%',"Sample standard deviation of daily portfolio returns."),
("Portfolio annualized volatility",'=IFERROR(B7*SQRT(252),"")','0.00%',"Daily volatility × SQRT(252)."),
("Maximum drawdown",f'=IFERROR(MIN(Portfolio!I2:I{LR_}),"")','0.00%',"Worst decline from a previous portfolio peak."),
("Portfolio beta vs CAC 40",f'=IFERROR(_xlfn.COVARIANCE.S({P},{M})/_xlfn.VAR.S({M}),"")','0.00',"Cov(portfolio, CAC 40) / Var(CAC 40)."),
("Annualized Sharpe ratio",f'=IFERROR((AVERAGE({P})-((1+B12)^(1/252)-1))*SQRT(252)/B7,"")','0.00',"(mean daily return − daily risk-free) × SQRT(252) / daily volatility."),
("Annual risk-free rate (input)",0.02,'0.00%',"Yellow input: 2% placeholder (≈ ECB deposit facility rate). Replace with a sourced rate if required."),
("Number of daily observations",f'=COUNT({P})','0',f"Should equal {T-1} (= {T} sessions − 1)."),
("Correlation with CAC 40",f'=IFERROR(CORREL({P},{M}),"")','0.00',"How closely the portfolio tracks the index day to day."),
("Tracking error (annualized)",f'=IFERROR(_xlfn.STDEV.S(Portfolio!M3:M{LR_})*SQRT(252),"")','0.00%',"Std. dev. of (portfolio − CAC 40) daily returns × SQRT(252)."),
("CAC 40 annualized volatility",f'=IFERROR(_xlfn.STDEV.S({M})*SQRT(252),"")','0.00%',"Benchmark risk for comparison."),
("CAC 40 maximum drawdown",f"=IFERROR(MIN(Portfolio!N2:N{LR_}),\"\")",'0.00%',"Worst decline of the index from its running peak."),
("Average single-stock annualized volatility",f"='Stock Risk'!F{SR}",'0.00%',"Compare with portfolio volatility: the gap is the diversification benefit."),
("Diversification ratio",'=IFERROR(B18/B8,"")','0.00',"Avg stock volatility / portfolio volatility (>1 = diversification works)."),
("Stocks beating the CAC 40",f"='Stock Risk'!N{SR}",'@',"Count of stocks whose period return exceeded the index."),
]
for i,(a,v,fm,n) in enumerate(ra,start=2):
    wa.cell(i,1,a).font=F(b=True,color=NAVY); c=wa.cell(i,2,v); c.number_format=fm
    wa.cell(i,3,n).alignment=Alignment(wrap_text=True)
    if a.startswith("Annual risk-free"): c.fill=PatternFill("solid",fgColor=YEL); c.font=F(color="0000FF")
wa["B2"].fill=PatternFill("solid",fgColor=YEL)
widths(wa,{"A":42,"B":20,"C":80}); wa.freeze_panes="A2"
# helper cols in Portfolio for tracking error & CAC drawdown
header(wo,1,["Active Return (Port − CAC)","CAC 40 Drawdown"],start=13)
for t in range(T):
    r=t+2
    if t>0: wo.cell(r,13,f'=IFERROR(E{r}-F{r},"")').number_format='0.00%'
    wo.cell(r,14,f"=IFERROR('Daily Prices'!{CACC}{r}/MAX('Daily Prices'!${CACC}$2:{CACC}{r})-1,\"\")").number_format='0.00%'
widths(wo,{"M":15,"N":13})
wo._charts[0].anchor="P2"

# ---------- Dashboard
wdb=wb.create_sheet("Dashboard",1); wdb.sheet_properties.tabColor=NAVY
header(wdb,1,["PORTFOLIO DASHBOARD — CAC 40 (40 stocks)","Value","Status / note"])
db=[
("Initial capital (€)","='Risk Analysis'!B2",'#,##0.00',"€5,000 × 40 stocks"),
("Ending portfolio value (€)","='Risk Analysis'!B3",'#,##0.00',"30/09/2026 close"),
("Portfolio return","='Risk Analysis'!B4",'0.00%',"Equal-budget, buy-and-hold, price return"),
("CAC 40 return","='Risk Analysis'!B5",'0.00%',"Benchmark (price index)"),
("Excess return vs CAC 40","='Risk Analysis'!B6",'0.00%',"Portfolio − CAC 40"),
("Annualized portfolio volatility","='Risk Analysis'!B8",'0.00%',"vs CAC 40 volatility below"),
("CAC 40 annualized volatility","='Risk Analysis'!B16",'0.00%',"Benchmark risk"),
("Maximum drawdown","='Risk Analysis'!B9",'0.00%',"Worst peak-to-trough decline"),
("Beta vs CAC 40","='Risk Analysis'!B10",'0.00',"Market sensitivity"),
("Annualized Sharpe ratio","='Risk Analysis'!B11",'0.00',"Uses risk-free rate input on Risk Analysis"),
("Tracking error","='Risk Analysis'!B15",'0.00%',"Deviation from the index"),
("Stocks beating the CAC 40","='Risk Analysis'!B20",'@',"Out of 40"),
("Best stock",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MAX('Stock Risk'!D2:D{N+1}),'Stock Risk'!D2:D{N+1},0))",'@',f"=TEXT(MAX('Stock Risk'!D2:D{N+1}),\"+0.0%;-0.0%\")&\" period return\""),
("Worst stock",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MIN('Stock Risk'!D2:D{N+1}),'Stock Risk'!D2:D{N+1},0))",'@',f"=TEXT(MIN('Stock Risk'!D2:D{N+1}),\"+0.0%;-0.0%\")&\" period return\""),
("Most volatile stock",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MAX('Stock Risk'!F2:F{N+1}),'Stock Risk'!F2:F{N+1},0))",'@',f"=TEXT(MAX('Stock Risk'!F2:F{N+1}),\"0.0%\")&\" annualized volatility\""),
("Least volatile stock",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MIN('Stock Risk'!F2:F{N+1}),'Stock Risk'!F2:F{N+1},0))",'@',f"=TEXT(MIN('Stock Risk'!F2:F{N+1}),\"0.0%\")&\" annualized volatility\""),
("Largest P&L contributor",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MAX('Stock Risk'!J2:J{N+1}),'Stock Risk'!J2:J{N+1},0))",'@',f"=TEXT(MAX('Stock Risk'!J2:J{N+1}),\"+#,##0;-#,##0\")&\" €\""),
("Largest P&L detractor",f"=INDEX('Stock Risk'!A2:A{N+1},MATCH(MIN('Stock Risk'!J2:J{N+1}),'Stock Risk'!J2:J{N+1},0))",'@',f"=TEXT(MIN('Stock Risk'!J2:J{N+1}),\"+#,##0;-#,##0\")&\" €\""),
("Average pairwise correlation",f"=Correlation!D{avg}",'0.00',"Lower = more diversification"),
("Daily prices complete?",f"=IF(COUNT('Daily Prices'!B2:{PCL}{LR_})=COUNT('Daily Prices'!A2:A{LR_})*{N},\"Complete\",\"Incomplete\")",'@',f"All 40 stocks × {T} sessions"),
]
for i,(a,v,fm,n) in enumerate(db,start=2):
    wdb.cell(i,1,a).font=F(b=True,color=NAVY); c=wdb.cell(i,2,v); c.number_format=fm; c.alignment=Alignment(horizontal="right")
    wdb.cell(i,3,n).alignment=Alignment(wrap_text=True)
widths(wdb,{"A":38,"B":24,"C":46}); wdb.freeze_panes="A2"
KF=len(db)+3
wdb.cell(KF,1,"Key findings").font=F(b=True,color="FFFFFF"); wdb.cell(KF,1).fill=HFILL
wdb.merge_cells(start_row=KF,start_column=1,end_row=KF,end_column=3)
wb._kf_row=KF
ch2=LineChart(); ch2.title="Portfolio vs CAC 40 (base 100)"; ch2.height=8; ch2.width=20
ch2.add_data(Reference(wo,min_col=11,max_col=12,min_row=1,max_row=LR_),titles_from_data=True)
ch2.set_categories(Reference(wo,min_col=1,min_row=2,max_row=LR_)); ch2.x_axis.number_format="mmm"; ch2.y_axis.majorGridlines=None
ch2.series[0].graphicalProperties.line.solidFill="17365D"; ch2.series[1].graphicalProperties.line.solidFill="ED7D31"
wdb.add_chart(ch2,"E2")
bc=BarChart(); bc.type="bar"; bc.title="Period return by stock"; bc.height=18; bc.width=20; bc.legend=None
bc.add_data(Reference(wk,min_col=4,min_row=1,max_row=N+1),titles_from_data=True)
bc.set_categories(Reference(wk,min_col=1,min_row=2,max_row=N+1)); bc.y_axis.number_format='0%'
bc.series[0].graphicalProperties.solidFill="5B9BD5"; bc.y_axis.majorGridlines=None
wdb.add_chart(bc,"E19")

for w in wb:
    for row in w.iter_rows():
        for c in row:
            f=c.font; c.font=Font(name="Arial",size=f.size if f.size and f.size!=11 else 10,b=f.b,i=f.i,color=f.color)
wb.save("out.xlsx"); print("saved", KF)

# ---- Key findings (written from the 30/09/2026 data; static text)
kf=[
"1. Return: the equal-budget 40-stock portfolio lost 1.05% (€200,000 → €197,896) vs −2.82% for the CAC 40 → +1.76 pts of outperformance. Equal weighting helped because the heavyweights (LVMH −39%, Hermès −36%, EssilorLuxottica −45%) weigh far more in the cap-weighted index.",
"2. Dispersion was extreme: STMicroelectronics doubled (+100%), ArcelorMittal +49%, TotalEnergies +35%, while Stellantis fell 60%. Exactly 20 of 40 stocks beat the index.",
"3. Risk: portfolio volatility 14.4% vs CAC 40 14.8%; average single-stock volatility 30.7% → diversification ratio ≈2.1 (average pairwise correlation only 0.22).",
"4. Market exposure: beta 0.95 and correlation 0.97 with the CAC 40; tracking error 3.6%. Max drawdown −11.3% (CAC 40 −11.1%), driven by the March 2026 sell-off.",
"5. Risk-adjusted: Sharpe ≈ −0.16 with a 2% risk-free rate (negative return over the period). TotalEnergies had a negative beta (−0.49), a natural hedge during the market drawdown.",
"6. Limitations: price return only (no dividends, ≈2–3 pts missing), no transaction costs, whole-share rounding (Hermès only 2 shares, €792 cash idle), one 9-month window, betas and correlations unstable over short samples.",
]
for i,t in enumerate(kf):
    r=KF+1+i; wdb.merge_cells(start_row=r,start_column=1,end_row=r,end_column=3)
    c=wdb.cell(r,1,t); c.alignment=Alignment(wrap_text=True,vertical="top"); c.font=Font(name="Arial",size=10)
    wdb.row_dimensions[r].height=42
wdb.cell(KF+1+len(kf),1,"Findings text reflects data to 30/09/2026; the figures above recalculate if prices or budgets change.").font=Font(name="Arial",size=9,i=True,color="7F7F7F")
wb.save("out.xlsx"); print("findings added")
