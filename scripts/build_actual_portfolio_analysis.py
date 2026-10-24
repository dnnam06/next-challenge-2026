import openpyxl, datetime as dt
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.chart import LineChart, Reference, BarChart, PieChart
from openpyxl.workbook.defined_name import DefinedName

# name, key, ticker, type, sector, qty, avg cost, price 23/10, minvar weight
H=[
('Air Liquide', 'AI', 'AI.PA', 'Stock', 'Industrial Gases', 27, 170.8481, 174.68, 0.05),
('TotalEnergies', 'TTE', 'TTE.PA', 'Stock', 'Energy', 57, 80.8614, 83.45, 0.095),
('iShares MSCI World Swap PEA', 'WPEA', 'WPEA', 'ETF', 'Global equities (ETF)', 625, 7.13, 7.118, 0.095),
('BNP Paribas Easy STOXX Europe 600', 'ETZ', 'ETZ', 'ETF', 'European equities (ETF)', 117, 21.02, 20.975, 0.05),
('AXA', 'CS', 'CS.PA', 'Stock', 'Insurance', 52, 43.01, 41.71, 0.032),
('Capgemini', 'CAP', 'CAP.PA', 'Stock', 'IT Services', 19, 117.95, 123.95, 0.019),
('Crédit Agricole', 'ACA', 'ACA.PA', 'Stock', 'Banking', 143, 15.85, 14.92, 0.048),
('Danone', 'BN', 'BN.PA', 'Stock', 'Food & Beverages', 37, 60.82, 62.24, 0.026),
('Engie', 'ENGI', 'ENGI.PA', 'Stock', 'Utilities', 96, 23.5808, 22.81, 0.017),
('Euronext', 'ENX', 'ENX.PA', 'Stock', 'Financial Services / Exchanges', 14, 168.0143, 177.7, 0.095),
('Legrand', 'LR', 'LR.PA', 'Stock', 'Electrical Equipment', 16, 130.0, 124.1, 0.05),
('Michelin', 'ML', 'ML.PA', 'Stock', 'Tyres / Automotive', 66, 33.99, 31.27, 0.029),
('Orange', 'ORA', 'ORA.PA', 'Stock', 'Telecommunications', 156, 14.379, 14.205, 0.05),
('Sanofi', 'SAN', 'SAN.PA', 'Stock', 'Healthcare / Pharmaceuticals', 31, 72.31, 74.12, 0.04),
('Thales', 'HO', 'HO.PA', 'Stock', 'Aerospace / Defense', 10, 227.8, 228.0, 0.03),
('iShares Core EUR Govt Bond', 'IEGA', 'IEGA', 'ETF', 'Euro government bonds (ETF)', 21, 105.19, 104.79, 0.095),
("L'Oréal", 'OR', 'OR.PA', 'Stock', 'Cosmetics / Consumer Goods', 3, 410.8167, 436.3, 0.015),
('Unilever', 'UNA', 'UNA.AS', 'Stock', 'Consumer Staples (Home & Personal Care, NL/UK)', 38, 58.36, 59.02, 0.05),
('Ahold Delhaize', 'AD', 'AD.AS', 'Stock', 'Food Retail (US/Benelux)', 57, 32.49, 33.14, 0.038),
('Wolters Kluwer', 'WKL', 'WKL.AS', 'Stock', 'Professional Information & Software', 12, 86.0, 88.18, 0.026),
]
N=len(H); CAP=50000; CASH_LIVE=1243.57; LIVE_BASE=50000+945.71  # NextWise: free shares count as starting capital
TOT_LIVE=sum(h[5]*h[7] for h in H)+CASH_LIVE
def load(k):
    rows=[[f"{d[8:10]}/{d[5:7]}",c] for d,c in (l.strip().split(',') for l in open(f'data/prices/{k}.csv').readlines()[1:] if l.strip())]
    return [(dt.datetime(2026,int(r[0][3:5]),int(r[0][:2])),float(r[1])) for r in rows]
cac=load('CAC40'); dates=[d for d,_ in cac]; T=len(dates); LR_=T+1
P={h[1]:load(h[1]) for h in H}
for h in H: assert [d for d,_ in P[h[1]]]==dates, h[1]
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
tick=[h[2] for h in H]; PC=[L(2+i) for i in range(N)]; PCL=PC[-1]; CACC=L(2+N)
wb=openpyxl.Workbook(); wb.remove(wb.active)
names=["Start Here","Dashboard","Holdings","Daily Prices","Daily Returns","Portfolio","Risk Analysis","Stock Risk","Stock Drawdowns","Correlation","Live Positions","Rules Check","Forward Outlook"]
S={n:wb.create_sheet(n) for n in names}
def nm(n,ref): wb.defined_names[n]=DefinedName(n,attr_text=ref)

# ---------- Start Here (same structure as template)
ws=S["Start Here"]; ws.sheet_properties.tabColor="5B9BD5"
ws.merge_cells("A1:B1"); ws["A1"]="NEXT CHALLENGE — PORTFOLIO & RISK ANALYSIS (actual portfolio, 20 lines)"; ws["A1"].font=F(b=True,color="FFFFFF",size=13); ws["A1"].fill=HF
rows=[("Project objective",f"Analyze my actual Next Challenge portfolio (23/10/2026: 17 stocks + 3 ETFs, after the 19–23/10 trades). Back-test: the SAME weights applied to a hypothetical €50,000 bought on 02/01/2026 and held to 30/09/2026 ({T} sessions). Forward view: expected 6-month return to the contest end (09/04/2027)."),
("Important","Back-test weights = market-value weights of the real portfolio on 23/10/2026 (cash ≈ 2.4%). It shows how THIS allocation would have behaved; it is not the realised track record (positions were opened between 15/10 and 23/10/2026)."),
("Step 1 — Holdings","Target budget per line = €50,000 × actual weight. Entry price links to 02/01/2026 in Daily Prices; whole-share quantities and residual cash calculate automatically."),
("Step 2 — Daily Prices","Euronext official closes for the 20 lines and the CAC 40 (last column). Holidays excluded (01/01, 03/04, 06/04)."),
("Step 3 — Daily Returns","Simple daily returns; first row blank."),
("Step 4 — Portfolio","Buy-and-hold: fixed whole shares × close + cash (MMULT)."),
("Step 5 — Risk Analysis","Return, volatility, max drawdown, beta, Sharpe, tracking error, VaR, diversification ratio, HHI."),
("Step 6 — Correlation","20×20 matrix of daily-return correlations (colour scale)."),
("Step 7 — Live Positions","Real quantities, average cost, current prices, P&L and weights — update prices weekly."),
("Step 8 — Rules Check","Contest rules (≥10 stocks, ≥4 sectors, ≤15%) and UCITS 5/10/40 on live weights."),
("Step 9 — Forward Outlook","Expected 6-month return per line by two methods — (1) own estimate (CAPM default, overridable) and (2) average analyst target prices — and comparison of 3 portfolios (current, minimum-variance, equal-weight) on expected return, expected volatility (historical), Sharpe and probability of loss."),
("Data & basis","Euronext Live historical data (live.euronext.com), retrieved 16–17/10/2026; corporate-action adjusted, NOT dividend-adjusted (price return). IEGA = Euronext Amsterdam, distributing."),
("Limitations","Back-test is in-sample (stocks were chosen using Jan–Sep 2026 data). Expected returns are assumptions, not forecasts. Not investment advice.")]
for i,(a,b) in enumerate(rows,start=2):
    ws.cell(i,1,a).font=F(b=True,color=NAVY); ws.cell(i,1).fill=PatternFill("solid",fgColor=LBL); ws.cell(i,1).alignment=Alignment(vertical="top")
    c=ws.cell(i,2,b); c.alignment=Alignment(wrap_text=True,vertical="top"); c.font=F()
W(ws,{"A":27,"B":120}); ws.freeze_panes="A2"

# ---------- Holdings (back-test)
wh=S["Holdings"]; wh.sheet_properties.tabColor="5B9BD5"
hdr(wh,1,["Company / ETF","Ticker","Sector","Target Budget (€)","Entry Price 02/01 (€)","Whole Shares","Invested (€)","Residual Cash (€)","Weight on €50,000","Investment thesis / notes"])
for i,h in enumerate(H):
    r=i+2
    wh.cell(r,1,h[0]); wh.cell(r,2,h[2]); wh.cell(r,3,h[4])
    c=wh.cell(r,4,f"=ROUND(Settings_Capital*'Live Positions'!J{r},2)"); c.number_format='#,##0.00'
    wh.cell(r,5,f"=IFERROR('Daily Prices'!{PC[i]}2,\"\")").number_format='#,##0.000'
    wh.cell(r,6,f'=IFERROR(INT(D{r}/E{r}),"")'); wh.cell(r,7,f'=IFERROR(E{r}*F{r},"")').number_format='#,##0.00'
    wh.cell(r,8,f'=IFERROR(D{r}-G{r},"")').number_format='#,##0.00'; wh.cell(r,9,f'=IFERROR(G{r}/Settings_Capital,"")').number_format='0.00%'
    wh.cell(r,10,"1 free share + 2 bought 23/10" if h[1]=="OR" else {"UNA":"Bought 19/10/2026 (Amsterdam)","AD":"Bought 22/10/2026 (Amsterdam), replaces Carrefour","WKL":"Bought 23/10/2026 (Amsterdam), funded by 95 ETZ"}.get(h[1],""))
TR=N+2
wh.cell(TR,1,"TOTAL")
for cc,f,fm in [(4,f"=SUM(D2:D{N+1})",'#,##0.00'),(7,f"=SUM(G2:G{N+1})",'#,##0.00'),(8,f"=SUM(H2:H{N+1})",'#,##0.00'),(9,f"=SUM(I2:I{N+1})",'0.00%')]:
    wh.cell(TR,cc,f).number_format=fm
wh.cell(TR+1,1,"Cash (capital − invested)"); wh.cell(TR+1,7,f"=Settings_Capital-G{TR}").number_format='#,##0.00'; wh.cell(TR+1,9,f"=G{TR+1}/Settings_Capital").number_format='0.00%'
for rr in (TR,TR+1):
    for cc in range(1,11): wh.cell(rr,cc).font=F(b=True); wh.cell(rr,cc).fill=PatternFill("solid",fgColor=GREEN)
W(wh,{"A":34,"B":10,"C":28,"D":15,"E":15,"F":11,"G":13,"H":14,"I":13,"J":28}); wh.freeze_panes="A2"

# ---------- Daily Prices / Returns / Drawdowns
wp=S["Daily Prices"]; wp.sheet_properties.tabColor="5B9BD5"
hdr(wp,1,["Date"]+tick+["CAC 40","Data source / notes"])
for t in range(T):
    r=t+2; wp.cell(r,1,dates[t]).number_format="dd/mm/yyyy"
    for i,h in enumerate(H): wp.cell(r,2+i,P[h[1]][t][1]).number_format='#,##0.000'
    wp.cell(r,2+N,cac[t][1]).number_format='#,##0.00'
NC=L(3+N); wp[f"{NC}2"]="Euronext official closes (EUR), corporate-action adjusted, not dividend-adjusted. live.euronext.com, retrieved 16–17/10/2026."; wp[f"{NC}2"].alignment=Alignment(wrap_text=True,vertical="top")
W(wp,{"A":12,NC:44}); [W(wp,{c:9}) for c in PC+[CACC]]; wp.freeze_panes="B2"
wr=S["Daily Returns"]; wr.sheet_properties.tabColor="5B9BD5"; hdr(wr,1,["Date"]+tick+["CAC 40"])
wd=S["Stock Drawdowns"]; wd.sheet_properties.tabColor="5B9BD5"; hdr(wd,1,["Date"]+tick)
for t in range(T):
    r=t+2
    wr.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"; wd.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    for col in PC+[CACC]:
        if t>0: c=wr[f"{col}{r}"]; c.value=f"=IFERROR('Daily Prices'!{col}{r}/'Daily Prices'!{col}{r-1}-1,\"\")"; c.number_format='0.00%'
    for col in PC:
        c=wd[f"{col}{r}"]; c.value=f"=IFERROR('Daily Prices'!{col}{r}/MAX('Daily Prices'!${col}$2:{col}{r})-1,\"\")"; c.number_format='0.00%'
for w_ in (wr,wd): W(w_,{"A":12}); [W(w_,{c:9}) for c in PC+[CACC]]; w_.freeze_panes="B2"

# ---------- Portfolio
wo=S["Portfolio"]; wo.sheet_properties.tabColor="5B9BD5"
hdr(wo,1,["Date","Invested Stock Value (€)","Cash (€)","Total Portfolio Value (€)","Portfolio Daily Return","CAC 40 Daily Return","CAC 40 Cumulative Return","Running Peak (€)","Drawdown","Portfolio Cumulative Return","Portfolio Index (base 100)","CAC 40 Index (base 100)","Active Return","CAC 40 Drawdown"])
for t in range(T):
    r=t+2
    wo.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    wo.cell(r,2,f"=IF(COUNT('Daily Prices'!B{r}:{PCL}{r})<{N},\"\",MMULT('Daily Prices'!B{r}:{PCL}{r},Holdings!$F$2:$F${N+1}))")
    wo.cell(r,3,f"=Holdings!$G${TR+1}"); wo.cell(r,4,f'=IF(OR(B{r}="",C{r}=""),"",B{r}+C{r})')
    if t==0: wo.cell(r,7,0)
    else:
        wo.cell(r,5,f'=IFERROR(D{r}/D{r-1}-1,"")'); wo.cell(r,6,f"=IFERROR('Daily Returns'!{CACC}{r},\"\")")
        wo.cell(r,7,f'=IF(OR(G{r-1}="",F{r}=""),"",(1+G{r-1})*(1+F{r})-1)'); wo.cell(r,13,f'=IFERROR(E{r}-F{r},"")')
    wo.cell(r,8,f'=IF(D{r}="","",MAX($D$2:D{r}))'); wo.cell(r,9,f'=IFERROR(D{r}/H{r}-1,"")')
    wo.cell(r,10,f'=IFERROR(D{r}/Settings_Capital-1,"")'); wo.cell(r,11,f'=IFERROR(100*(1+J{r}),"")'); wo.cell(r,12,f'=IFERROR(100*(1+G{r}),"")')
    wo.cell(r,14,f"=IFERROR('Daily Prices'!{CACC}{r}/MAX('Daily Prices'!${CACC}$2:{CACC}{r})-1,\"\")")
    for cc in (2,3,4,8): wo.cell(r,cc).number_format='#,##0.00'
    for cc in (5,6,7,9,10,13,14): wo.cell(r,cc).number_format='0.00%'
    for cc in (11,12): wo.cell(r,cc).number_format='0.0'
W(wo,{"A":12,"B":18,"C":11,"D":18,"E":13,"F":13,"G":14,"H":14,"I":10,"J":14,"K":13,"L":13,"M":11,"N":11}); wo.freeze_panes="B2"
def lch(title,h=9,w=20):
    ch=LineChart(); ch.title=title; ch.height=h; ch.width=w
    ch.add_data(Reference(wo,min_col=11,max_col=12,min_row=1,max_row=LR_),titles_from_data=True)
    ch.set_categories(Reference(wo,min_col=1,min_row=2,max_row=LR_)); ch.x_axis.number_format="mmm"; ch.y_axis.majorGridlines=None
    ch.series[0].graphicalProperties.line.solidFill="17365D"; ch.series[1].graphicalProperties.line.solidFill="ED7D31"
    return ch
wo.add_chart(lch("Portfolio vs CAC 40 (base 100 = 02/01/2026)"),"P2")
PR=f"Portfolio!$E$3:$E${LR_}"; MR=f"Portfolio!$F$3:$F${LR_}"

# ---------- Stock Risk
wk=S["Stock Risk"]; wk.sheet_properties.tabColor="5B9BD5"
hdr(wk,1,["Company / ETF","Ticker","Sector","Period Return","Daily Volatility","Annualized Volatility","Beta vs CAC 40","Max Drawdown","Invested (€)","Contribution to P&L (€)","Annualized Sharpe","Correlation vs CAC 40","Risk contribution","Risk ÷ weight"])
mk=f"'Daily Returns'!${CACC}$3:${CACC}${LR_}"
for i,h in enumerate(H):
    r=i+2; col=PC[i]; rg=f"'Daily Returns'!{col}3:{col}{LR_}"
    wk.cell(r,1,h[0]); wk.cell(r,2,h[2]); wk.cell(r,3,h[4])
    wk.cell(r,4,f"=IFERROR('Daily Prices'!{col}{LR_}/'Daily Prices'!{col}2-1,\"\")"); wk.cell(r,5,f'=IFERROR(_xlfn.STDEV.S({rg}),"")'); wk.cell(r,6,f'=IFERROR(E{r}*SQRT(252),"")')
    wk.cell(r,7,f'=IFERROR(_xlfn.COVARIANCE.S({rg},{mk})/_xlfn.VAR.S({mk}),"")'); wk.cell(r,8,f"=IFERROR(MIN('Stock Drawdowns'!{col}2:{col}{LR_}),\"\")")
    wk.cell(r,9,f"=Holdings!G{r}"); wk.cell(r,10,f"=IFERROR(('Daily Prices'!{col}{LR_}-'Daily Prices'!{col}2)*Holdings!F{r},\"\")")
    wk.cell(r,11,f"=IFERROR((AVERAGE({rg})-((1+Settings_RF)^(1/252)-1))*SQRT(252)/E{r},\"\")"); wk.cell(r,12,f'=IFERROR(CORREL({rg},{mk}),"")')
    wk.cell(r,13,f"=IFERROR(Holdings!I{r}*_xlfn.COVARIANCE.S({rg},{PR})/_xlfn.VAR.S({PR}),\"\")"); wk.cell(r,14,f'=IFERROR(M{r}/Holdings!I{r},"")')
    for cc in (4,5,6,8,13): wk.cell(r,cc).number_format='0.00%'
    for cc in (7,11,12,14): wk.cell(r,cc).number_format='0.00'
    for cc in (9,10): wk.cell(r,cc).number_format='#,##0.00'
SR=N+2
wk.cell(SR,1,"TOTAL / AVERAGE")
for cc,f,fm in [(4,f"=AVERAGE(D2:D{N+1})",'0.00%'),(6,f"=AVERAGE(F2:F{N+1})",'0.00%'),(7,f"=AVERAGE(G2:G{N+1})",'0.00'),(9,f"=SUM(I2:I{N+1})",'#,##0.00'),(10,f"=SUM(J2:J{N+1})",'#,##0.00'),(13,f"=SUM(M2:M{N+1})",'0.00%')]: wk.cell(SR,cc,f).number_format=fm
wk.cell(SR+1,1,"Weighted average annualized volatility"); wk.cell(SR+1,6,f"=SUMPRODUCT(F2:F{N+1},Holdings!I2:I{N+1})").number_format='0.00%'
for cc in range(1,15): wk.cell(SR,cc).font=F(b=True); wk.cell(SR,cc).fill=PatternFill("solid",fgColor=GREEN)
for colL in ("D","J"):
    wk.conditional_formatting.add(f"{colL}2:{colL}{N+1}",CellIsRule(operator="lessThan",formula=["0"],fill=red))
    wk.conditional_formatting.add(f"{colL}2:{colL}{N+1}",CellIsRule(operator="greaterThan",formula=["0"],fill=grn))
wk.conditional_formatting.add(f"N2:N{N+1}",CellIsRule(operator="greaterThan",formula=["1.5"],fill=yel))
W(wk,{"A":34,"B":10,"C":28,"D":11,"E":11,"F":12,"G":10,"H":11,"I":12,"J":14,"K":10,"L":11,"M":12,"N":10}); wk.freeze_panes="C2"

# ---------- Correlation
wc=S["Correlation"]; wc.sheet_properties.tabColor="5B9BD5"
allc=PC+[CACC]; labs=tick+["CAC 40"]; hdr(wc,1,["Correlation"]+labs)
for i,a in enumerate(allc):
    r=i+2; c=wc.cell(r,1,labs[i]); c.font=F(b=True,color="FFFFFF"); c.fill=HF
    for j,b in enumerate(allc):
        x=wc.cell(r,2+j,f"=IFERROR(CORREL('Daily Returns'!{a}$3:{a}${LR_},'Daily Returns'!{b}$3:{b}${LR_}),\"\")"); x.number_format='0.00'; x.font=F(size=9)
wc.conditional_formatting.add(f"B2:{L(1+len(allc))}{len(allc)+1}",ColorScaleRule(start_type='num',start_value=-0.4,start_color='5B9BD5',mid_type='num',mid_value=0.2,mid_color='FFFFFF',end_type='num',end_value=1,end_color='F8696B'))
AVR=len(allc)+3; wc.cell(AVR,1,"Average pairwise correlation (20 holdings, excl. diagonal)").font=F(b=True)
wc.cell(AVR,9,f"=(SUM(B2:{PCL}{N+1})-{N})/({N}*{N}-{N})").number_format='0.00'
W(wc,{"A":11}); [W(wc,{c:7.5}) for c in allc]; wc.freeze_panes="B2"

# ---------- Live Positions
wl=S["Live Positions"]; wl.sheet_properties.tabColor="00B050"
hdr(wl,1,["Company / ETF","Ticker","Type","Sector","Quantity","Avg cost (€)","Current price (€)","Market value (€)","P&L (€)","Weight (of total)","P&L %","Status"])
for i,h in enumerate(H):
    r=i+2
    for col,v in [(1,h[0]),(2,h[2]),(3,h[3]),(4,h[4])]: wl.cell(r,col,v)
    for col,v,fm in [(5,h[5],'0'),(6,h[6],'#,##0.000'),(7,h[7],'#,##0.000')]:
        c=wl.cell(r,col,v); inp(c); c.number_format=fm
    wl.cell(r,8,f"=E{r}*G{r}").number_format='#,##0.00'; wl.cell(r,9,f"=E{r}*(G{r}-F{r})").number_format='#,##0.00;[Red]-#,##0.00'
    wl.cell(r,10,f"=H{r}/Live_Total").number_format='0.00%'; wl.cell(r,11,f"=G{r}/F{r}-1").number_format='0.00%;[Red]-0.00%'
    wl.cell(r,12,f'=IF(J{r}>0.098,"TRIM (near 10%)",IF(AND(J{r}>0.049,J{r}<=0.05),"TRIM (near 5%)",IF(J{r}>0.05,"Large line","OK")))')
LT=N+2
wl.cell(LT,1,"TOTAL INVESTED"); wl.cell(LT,8,f"=SUM(H2:H{N+1})").number_format='#,##0.00'; wl.cell(LT,9,f"=SUM(I2:I{N+1})").number_format='#,##0.00;[Red]-#,##0.00'
wl.cell(LT+1,1,"CASH (from NextWise)"); c=wl.cell(LT+1,8,CASH_LIVE); inp(c,YEL); c.number_format='#,##0.00'; wl.cell(LT+1,10,f"=H{LT+1}/Live_Total").number_format='0.00%'
wl.cell(LT+2,1,"TOTAL PORTFOLIO"); wl.cell(LT+2,8,f"=H{LT}+H{LT+1}").number_format='#,##0.00'; wl.cell(LT+3,1,"STARTING VALUE (NextWise basis: €50,000 + free shares at grant value)"); c=wl.cell(LT+3,8,LIVE_BASE); inp(c,YEL); c.number_format='#,##0.00'
wl.cell(LT+2,11,f"=H{LT+2}/H{LT+3}-1").number_format='0.00%;[Red]-0.00%'
for rr in (LT,LT+1,LT+2):
    for cc in range(1,13): wl.cell(rr,cc).font=F(b=True); wl.cell(rr,cc).fill=PatternFill("solid",fgColor=GREEN)
wl.cell(LT+5,1,"Prices: Euronext closes 23/10/2026. Cash = €1,243.57 (from executed orders, reconciled to NextWise). NextWise total on 23/10 = €50,799.89 (−0.29%). Update prices (col F) to refresh.").font=F(i=True,color="7F7F7F")
wl.conditional_formatting.add(f"L2:L{N+1}",FormulaRule(formula=['LEFT(L2,4)="TRIM"'],fill=red)); wl.conditional_formatting.add(f"L2:L{N+1}",FormulaRule(formula=['L2="OK"'],fill=grn))
W(wl,{"A":34,"B":10,"C":7,"D":28,"E":9,"F":12,"G":13,"H":14,"I":11,"J":12,"K":9,"L":16}); wl.freeze_panes="C2"
nm("Live_Total",f"'Live Positions'!$H${LT+2}"); nm("Live_Base",f"'Live Positions'!$H${LT+3}")

# ---------- Rules Check
wq=S["Rules Check"]; wq.sheet_properties.tabColor="C00000"
hdr(wq,1,["Rule","Limit","Current","Status","Note"])
WR=f"'Live Positions'!$J$2:$J${N+1}"; TY=f"'Live Positions'!$C$2:$C${N+1}"; SE=f"'Live Positions'!$D$2:$D${N+1}"
rules=[("Individual stocks","≥ 10",f'=COUNTIF({TY},"Stock")',">=10","0","Contest rule"),
("Distinct sectors","≥ 4",f"=SUMPRODUCT(1/COUNTIF({SE},{SE}))",">=4","0","Contest rule"),
("Largest line","≤ 15%",f"=MAX({WR})","<=0.15","0.00%","Contest rule"),
("UCITS: largest line","≤ 10%",f"=MAX({WR})","<=0.10","0.00%","5/10/40 (scored)"),
("UCITS: Σ lines > 5%","≤ 40%",f'=SUMIF({WR},">0.05")',"<=0.40","0.00%","5/10/40 (scored)"),
("HHI (Σ weight²)","lower = better",f"=SUMPRODUCT({WR},{WR})",None,"0.0000","Scored"),
("Lines flagged TRIM","0",f"=COUNTIF('Live Positions'!L2:L{N+1},\"TRIM*\")","=0","0","See Live Positions")]
for k,(a,lim,f,cond,fm,note) in enumerate(rules):
    r=k+2; wq.cell(r,1,a).font=F(b=True,color=NAVY); wq.cell(r,2,lim); c=wq.cell(r,3,f); c.number_format=fm
    if cond: wq.cell(r,4,f'=IF(C{r}{cond},"OK","BREACH")')
    wq.cell(r,5,note).font=F(color="404040")
wq.conditional_formatting.add("D2:D8",CellIsRule(operator="equal",formula=['"OK"'],fill=grn)); wq.conditional_formatting.add("D2:D8",CellIsRule(operator="equal",formula=['"BREACH"'],fill=red))
W(wq,{"A":28,"B":15,"C":12,"D":11,"E":24})

# ---------- Risk Analysis (template rows 2–12 preserved, extended)
wa=S["Risk Analysis"]; wa.sheet_properties.tabColor=NAVY
hdr(wa,1,["Metric","Value","How to interpret / notes"])
ra=[("Initial capital (€)",CAP,'#,##0.00',"Back-test capital (input)."),
("Ending portfolio value (€)",f'=IFERROR(LOOKUP(2,1/(Portfolio!D2:D{LR_}<>""),Portfolio!D2:D{LR_}),"")','#,##0.00',"Value on 30/09/2026."),
("Portfolio period return",'=IFERROR(B3/B2-1,"")','0.00%',"Ending value / capital − 1."),
("CAC 40 period return",f'=IFERROR(LOOKUP(2,1/(Portfolio!G2:G{LR_}<>""),Portfolio!G2:G{LR_}),"")','0.00%',"Benchmark."),
("Portfolio daily volatility",f'=IFERROR(_xlfn.STDEV.S({PR}),"")','0.00%',"Sample std. dev. of daily returns."),
("Portfolio annualized volatility",'=IFERROR(B6*SQRT(252),"")','0.00%',"Daily volatility × √252."),
("Maximum drawdown",f'=IFERROR(MIN(Portfolio!I2:I{LR_}),"")','0.00%',"Worst peak-to-trough decline."),
("Portfolio beta vs CAC 40",f'=IFERROR(_xlfn.COVARIANCE.S({PR},{MR})/_xlfn.VAR.S({MR}),"")','0.00',"Cov / Var(CAC 40)."),
("Annualized Sharpe ratio",f'=IFERROR((AVERAGE({PR})-((1+B11)^(1/252)-1))*SQRT(252)/B6,"")','0.00',"Contest metric."),
("Annual risk-free rate (input)",0.02,'0.00%',"Yellow input."),
("Number of daily observations",f'=COUNT({PR})','0',f"Should be {T-1}."),
("Excess return vs CAC 40",'=IFERROR(B4-B5,"")','+0.00%;-0.00%',""),
("CAC 40 annualized volatility",f'=IFERROR(_xlfn.STDEV.S({MR})*SQRT(252),"")','0.00%',""),
("CAC 40 maximum drawdown",f'=IFERROR(MIN(Portfolio!N2:N{LR_}),"")','0.00%',""),
("CAC 40 Sharpe",f'=IFERROR((AVERAGE({MR})-((1+B11)^(1/252)-1))/_xlfn.STDEV.S({MR})*SQRT(252),"")','0.00',""),
("Correlation with CAC 40",f'=IFERROR(CORREL({PR},{MR}),"")','0.00',""),
("Tracking error (annualized)",f'=IFERROR(_xlfn.STDEV.S(Portfolio!M3:M{LR_})*SQRT(252),"")','0.00%',""),
("1-day VaR 95% (€, on back-test end value)",f'=-PERCENTILE({PR},0.05)*B3','#,##0',"A bad day (1 in 20)."),
("Diversification ratio",f"='Stock Risk'!F{SR+1}/B7",'0.00',"Σ wᵢσᵢ ÷ σ portfolio (scored)."),
("HHI (back-test weights)",f"=SUMPRODUCT(Holdings!I2:I{N+1},Holdings!I2:I{N+1})",'0.0000',"Lower = less concentrated (scored)."),
("Average pairwise correlation",f"=Correlation!I{AVR}",'0.00',""),
]
for i,(a,v,fm,n) in enumerate(ra,start=2):
    wa.cell(i,1,a).font=F(b=True,color=NAVY); c=wa.cell(i,2,v); c.number_format=fm; c.font=F(); wa.cell(i,3,n).font=F(); wa.cell(i,3).alignment=Alignment(wrap_text=True)
inp(wa["B2"],YEL); inp(wa["B11"],YEL)
nm("Settings_Capital","'Risk Analysis'!$B$2"); nm("Settings_RF","'Risk Analysis'!$B$11")
W(wa,{"A":44,"B":18,"C":60}); wa.freeze_panes="A2"

# ---------- Forward Outlook
fo=S["Forward Outlook"]; fo.sheet_properties.tabColor="7030A0"
fo.merge_cells("A1:M1"); fo["A1"]="FORWARD OUTLOOK — expected return to contest end (09/04/2027) and 3-portfolio comparison"; fo["A1"].font=F(b=True,color="FFFFFF",size=12); fo["A1"].fill=HF
fo["A2"]="Horizon (years)"; c=fo["B2"]; c.value=0.46; inp(c,YEL); c.number_format='0.00'; fo["C2"]="23/10/2026 → 09/04/2027 ≈ 0.46 year"
fo["A3"]="Equity risk premium (annual)"; c=fo["B3"]; c.value=0.055; inp(c,YEL); c.number_format='0.0%'; fo["C3"]="Assumption for Method 1 (CAPM)"
fo["A4"]="Risk-free rate (annual)"; fo["B4"]="=Settings_RF"; fo["B4"].number_format='0.00%'
for r in (2,3,4): fo.cell(r,1).font=F(b=True,color=NAVY); fo.cell(r,3).font=F(i=True,color="7F7F7F")
hdr(fo,6,["Company / ETF","Ticker","Price 23/10 (€)","Beta (hist.)","Method 1a: CAPM E[r] (horizon)","Method 1b: my own estimate (horizon, optional)","Method 2: analyst avg. target price (12m)","Method 2: implied E[r] (horizon)","Combined E[r] (avg. of methods)","Expected price 09/04/2027","Hist. vol (annual)","Weight A: current","Weight B: min-variance","Weight C: equal-weight","Method 2 source"])
FR0=7
TGT={"AI":(198.18,"Zonebourse 16/10/26 · 20 analysts · Buy"),"TTE":(88.26,"Zonebourse 16/10/26 · 22 an. · Accumulate · USD target 98.26 vs 89.86 → +9.35% applied to EUR price"),
"CS":(52.15,"Zonebourse 16/10/26 · 18 an. · Buy"),"CAP":(141.98,"Zonebourse 16/10/26 · 17 an. · Buy"),"CA":(16.87,"Zonebourse 16/10/26 · 15 an. · Accumulate"),
"ACA":(21.00,"Zonebourse 16/10/26 · 17 an. · Accumulate"),"BN":(78.52,"Zonebourse 16/10/26 · 22 an. · Accumulate"),"ENGI":(30.54,"Zonebourse 16/10/26 · 19 an. · Buy"),
"ENX":(167.94,"Zonebourse (page 09/10/26) · 17 an. · Accumulate"),"LR":(169.22,"Zonebourse 16/10/26 · 18 an. · Accumulate"),"ML":(35.61,"Zonebourse 15–16/10/26 · 14 an. · Accumulate"),
"ORA":(18.99,"Zonebourse 16/10/26 · 16 an. · Accumulate"),"SAN":(93.35,"Zonebourse 16/10/26 · 25 an. · Accumulate"),"HO":(293.61,"Zonebourse 16/10/26 · 18 an. · Accumulate"),
"OR":(418.00,"Zonebourse 16/10/26 · 24 an. · Accumulate"),"GLE":(89.41,"Zonebourse (page 09/10/26) · 20 an. · Accumulate"),"THEP":(92.67,"Zonebourse 16/10/26 · only 3 an. · Buy"),"UNA":(61.42,"MarketScreener (mid-Oct 2026) · 15 an. · Outperform · Q3 results 28/10/26"),"AD":(37.77,"Zonebourse 21/10/26 · 19 an. · Accumulate · Q3 04/11/26"),"WKL":(100.00,"JPMorgan (19/10) & Bernstein (07/10) targets, not a full consensus · results ~04/11/26")}
for i,h in enumerate(H):
    r=FR0+i
    fo.cell(r,1,h[0]); fo.cell(r,2,h[2])
    fo.cell(r,3,f"='Live Positions'!G{i+2}").number_format='#,##0.000'
    fo.cell(r,4,f"='Stock Risk'!G{i+2}").number_format='0.00'
    fo.cell(r,5,f"=(1+$B$4+D{r}*$B$3)^$B$2-1").number_format='0.00%'
    c=fo.cell(r,6); inp(c,YEL); c.number_format='0.00%'
    c=fo.cell(r,7); inp(c,YEL); c.number_format='#,##0.00'
    if h[1] in TGT: c.value=TGT[h[1]][0]
    if h[1] in TGT: fo.cell(r,15,TGT[h[1]][1]).font=F(size=8,color="404040")
    fo.cell(r,8,f'=IF(G{r}="","",(G{r}/C{r})^$B$2-1)').number_format='0.00%;[Red]-0.00%'
    fo.cell(r,9,f'=AVERAGE(IF(F{r}="",E{r},F{r}),IF(H{r}="",IF(F{r}="",E{r},F{r}),H{r}))').number_format='0.00%;[Red]-0.00%'
    fo.cell(r,10,f"=C{r}*(1+I{r})").number_format='#,##0.00'
    fo.cell(r,11,f"='Stock Risk'!F{i+2}").number_format='0.0%'
    fo.cell(r,12,f"='Live Positions'!J{i+2}").number_format='0.00%'
    c=fo.cell(r,13,h[8]); c.number_format='0.00%'
    fo.cell(r,14,f"=0.95/{N}").number_format='0.00%'
FRL=FR0+N-1
fo.cell(FRL+1,1,"Total invested weight").font=F(b=True)
for col in ("L","M","N"): fo[f"{col}{FRL+1}"]=f"=SUM({col}{FR0}:{col}{FRL})"; fo[f"{col}{FRL+1}"].number_format='0.00%'
fo.cell(FRL+2,1,"Method 2: mean analyst target prices from Zonebourse consensus pages (retrieved 17/10/2026; usually 12-month targets). ETFs have no target → CAPM only. Analyst targets are historically optimistic — that is why they are averaged with Method 1.").font=F(i=True,color="7F7F7F")
fo.cell(FRL+3,1,"Combined E[r] = average of (own estimate if given, else CAPM) and (analyst-implied if given). Cash earns the risk-free rate.").font=F(i=True,color="7F7F7F")
fo.cell(FRL+4,1,"Weights B (minimum variance under 5/10/40, cash 5%) were optimised on Jan–Sep 2026 returns — illustrative only (e.g., 5% Thermador is not practical given its liquidity).").font=F(i=True,color="7F7F7F")
# portfolio daily return series for 3 weight sets (historical risk)
hb=FRL+7
hdr(fo,hb-1,["Date","Return A (current)","Return B (min-var)","Return C (equal)"])
for t in range(1,T):
    r=hb+t-1; src=t+2
    fo.cell(r,1,f"='Daily Returns'!A{src}").number_format="dd/mm/yyyy"
    for j,col in enumerate(("L","M","N")):
        fo.cell(r,2+j,f"=SUMPRODUCT(TRANSPOSE('Daily Returns'!B{src}:{PCL}{src}),{col}${FR0}:{col}${FRL})" if False else f"=MMULT('Daily Returns'!B{src}:{PCL}{src},{col}${FR0}:{col}${FRL})").number_format='0.00%'
he=hb+T-2
# comparison table (placed to the right, rows 6..)
cmp0=FRL+2
X=17  # column Q
hdr(fo,6,["Comparison","A: Current","B: Min-variance","C: Equal-weight"],start=X)
crow=[("Expected return (to 09/04/2027)",lambda col,ser:f"=SUMPRODUCT({col}{FR0}:{col}{FRL},$I${FR0}:$I${FRL})+(1-{col}{FRL+1})*((1+$B$4)^$B$2-1)",'0.00%'),
("Expected volatility (horizon)",lambda col,ser:f"=_xlfn.STDEV.S({ser}{hb}:{ser}{he})*SQRT(252*$B$2)",'0.00%'),
("Expected Sharpe (horizon)",None,'0.00'),
("Probability of loss at horizon",None,'0.0%'),
("Hist. annualized volatility (Jan–Sep)",lambda col,ser:f"=_xlfn.STDEV.S({ser}{hb}:{ser}{he})*SQRT(252)",'0.00%'),
("Hist. max daily loss",lambda col,ser:f"=MIN({ser}{hb}:{ser}{he})",'0.00%'),
("Largest line",lambda col,ser:f"=MAX({col}{FR0}:{col}{FRL})",'0.00%'),
("Σ lines > 5% (UCITS ≤ 40%)",lambda col,ser:f'=SUMIF({col}{FR0}:{col}{FRL},">0.05")','0.00%'),
("HHI",lambda col,ser:f"=SUMPRODUCT({col}{FR0}:{col}{FRL},{col}{FR0}:{col}{FRL})",'0.0000'),
("Rank by expected Sharpe",None,'0')]
for k,(lab,fn,fm) in enumerate(crow):
    r=7+k; fo.cell(r,X,lab).font=F(b=True,color=NAVY)
    for j,(col,ser) in enumerate((("L","B"),("M","C"),("N","D"))):
        cc=X+1+j; CL=L(cc)
        if lab.startswith("Expected Sharpe"): f=f"=({CL}7-((1+$B$4)^$B$2-1))/{CL}8"
        elif lab.startswith("Probability"): f=f"=_xlfn.NORM.DIST(0,{CL}7,{CL}8,TRUE)"
        elif lab.startswith("Rank"): f=f"=RANK({CL}9,${L(X+1)}$9:${L(X+3)}$9,0)"
        else: f=fn(col,ser)
        c=fo.cell(r,cc,f); c.number_format=fm
fo.cell(18,X,"Reading: with the default CAPM assumptions, higher-beta portfolios get higher expected returns by construction — fill Method 1b / Method 2 to express your own views.").font=F(i=True,color="7F7F7F",size=9)
fo.conditional_formatting.add(f"{L(X+1)}16:{L(X+3)}16",CellIsRule(operator="equal",formula=["1"],fill=grn))
fo.conditional_formatting.add(f"I{FR0}:I{FRL}",CellIsRule(operator="lessThan",formula=["0"],fill=red))
W(fo,{"A":34,"B":12,"C":12,"D":9,"E":13,"F":15,"G":15,"H":13,"I":13,"J":14,"K":10,"L":11,"M":11,"N":11,"O":3,"P":3,"O":40,"P":3,"Q":34,"R":13,"S":14,"T":14})
fo.freeze_panes="C7"

# ---------- Dashboard (template rows + extras)
wdb=S["Dashboard"]; wdb.sheet_properties.tabColor=NAVY
hdr(wdb,1,["PORTFOLIO DASHBOARD","Value","Status / note"])
db=[("Initial capital (€)","='Risk Analysis'!B2",'#,##0.00',"Back-test assumption (current weights × €50,000)"),
("Ending portfolio value (€)","='Risk Analysis'!B3",'#,##0.00',"Back-test, 30/09/2026"),
("Portfolio return","='Risk Analysis'!B4",'0.00%',"Compare with CAC 40"),
("CAC 40 return","='Risk Analysis'!B5",'0.00%',"Benchmark"),
("Annualized portfolio volatility","='Risk Analysis'!B7",'0.00%',"CAC 40: see Risk Analysis"),
("Maximum drawdown","='Risk Analysis'!B8",'0.00%',"Worst peak-to-trough decline"),
("Beta vs CAC 40","='Risk Analysis'!B9",'0.00',"Market sensitivity"),
("Annualized Sharpe ratio","='Risk Analysis'!B10",'0.00',"Uses risk-free rate input"),
("Diversification ratio","='Risk Analysis'!B20",'0.00',"Contest metric"),
("Daily prices complete?",f"=IF(COUNT('Daily Prices'!B2:{PCL}{LR_})=COUNT('Daily Prices'!A2:A{LR_})*{N},\"Complete\",\"Incomplete\")",'@',f"All {N} lines × {T} sessions"),
("— LIVE (23/10/2026 close) —",None,'@',""),
("Live portfolio value (€)","=Live_Total",'#,##0.00',"Live Positions"),
("Live return (NextWise basis)","=Live_Total/Live_Base-1",'0.00%',"Base = €50,000 + free shares at grant value"),
("Rules status (contest + UCITS)",f"=IF(COUNTIF('Rules Check'!D2:D8,\"BREACH\")=0,\"All OK\",\"Check Rules\")",'@',"Rules Check"),
("— FORWARD (to 09/04/2027) —",None,'@',""),
("Expected return – current portfolio","='Forward Outlook'!R7",'0.00%',"Forward Outlook (assumption-based)"),
("Probability of loss – current portfolio","='Forward Outlook'!R10",'0.0%',""),
("Best portfolio by expected Sharpe",f"=INDEX('Forward Outlook'!R6:T6,MATCH(1,'Forward Outlook'!R16:T16,0))",'@',"A / B / C"),
]
for i,(a,v,fm,n) in enumerate(db,start=2):
    c=wdb.cell(i,1,a); c.font=F(b=True,color=NAVY if v else "7F7F7F")
    if v: x=wdb.cell(i,2,v); x.number_format=fm; x.alignment=Alignment(horizontal="right"); x.font=F()
    wdb.cell(i,3,n).font=F()
W(wdb,{"A":40,"B":20,"C":44}); wdb.freeze_panes="A2"
wdb.add_chart(lch("Portfolio vs CAC 40 (base 100)",8,18),"E2")
pc=PieChart(); pc.title="Live allocation"; pc.height=9; pc.width=12
pc.add_data(Reference(wl,min_col=8,min_row=1,max_row=N+1),titles_from_data=True); pc.set_categories(Reference(wl,min_col=2,min_row=2,max_row=N+1))
wdb.add_chart(pc,"E19")

for w_ in wb:
    for row in w_.iter_rows():
        for c in row:
            f=c.font
            if f is None or f.name!="Arial": c.font=Font(name="Arial",size=10,b=f.b if f else None,i=f.i if f else None,color=f.color if f else None)
wb.save("actual_analysis.xlsx"); print("ok")
