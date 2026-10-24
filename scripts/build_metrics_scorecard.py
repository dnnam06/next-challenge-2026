import openpyxl, datetime as dt
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule
from openpyxl.chart import LineChart, Reference, BarChart, PieChart
from openpyxl.utils import get_column_letter as L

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
def sec_fill(ws,r,text):
    c=ws.cell(r,1,text); c.font=F(b=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="5B9BD5")
    for col in range(2,8): ws.cell(r,col).fill=PatternFill("solid",fgColor="5B9BD5")

# name, datakey, ticker, type, sector, qty, avg cost, of which free, price 23/10
H=[
('Air Liquide', 'AI', 'AI.PA', 'Stock', 'Industrial Gases', 27, 170.8481, 1, 174.68),
('TotalEnergies', 'TTE', 'TTE.PA', 'Stock', 'Energy', 57, 80.8614, 1, 83.45),
('iShares MSCI World Swap PEA', 'WPEA', 'WPEA', 'ETF', 'Global equities (ETF)', 625, 7.13, 0, 7.118),
('BNP Paribas Easy STOXX Europe 600', 'ETZ', 'ETZ', 'ETF', 'European equities (ETF)', 117, 21.02, 0, 20.975),
('AXA', 'CS', 'CS.PA', 'Stock', 'Insurance', 52, 43.01, 0, 41.71),
('Capgemini', 'CAP', 'CAP.PA', 'Stock', 'IT Services', 19, 117.95, 0, 123.95),
('Crédit Agricole', 'ACA', 'ACA.PA', 'Stock', 'Banking', 143, 15.85, 0, 14.92),
('Danone', 'BN', 'BN.PA', 'Stock', 'Food & Beverages', 37, 60.82, 0, 62.24),
('Engie', 'ENGI', 'ENGI.PA', 'Stock', 'Utilities', 96, 23.5808, 1, 22.81),
('Euronext', 'ENX', 'ENX.PA', 'Stock', 'Financial Services / Exchanges', 14, 168.0143, 1, 177.7),
('Legrand', 'LR', 'LR.PA', 'Stock', 'Electrical Equipment', 16, 130.0, 0, 124.1),
('Michelin', 'ML', 'ML.PA', 'Stock', 'Tyres / Automotive', 66, 33.99, 0, 31.27),
('Orange', 'ORA', 'ORA.PA', 'Stock', 'Telecommunications', 156, 14.379, 1, 14.205),
('Sanofi', 'SAN', 'SAN.PA', 'Stock', 'Healthcare / Pharmaceuticals', 31, 72.31, 0, 74.12),
('Thales', 'HO', 'HO.PA', 'Stock', 'Aerospace / Defense', 10, 227.8, 0, 228.0),
('iShares Core EUR Govt Bond', 'IEGA', 'IEGA', 'ETF', 'Euro government bonds (ETF)', 21, 105.19, 0, 104.79),
("L'Oréal", 'OR', 'OR.PA', 'Stock', 'Cosmetics / Consumer Goods', 3, 410.8167, 1, 436.3),
('Unilever', 'UNA', 'UNA.AS', 'Stock', 'Consumer Staples (Home & Personal Care, NL/UK)', 38, 58.36, 0, 59.02),
('Ahold Delhaize', 'AD', 'AD.AS', 'Stock', 'Food Retail (US/Benelux)', 57, 32.49, 0, 33.14),
('Wolters Kluwer', 'WKL', 'WKL.AS', 'Stock', 'Professional Information & Software', 12, 86.0, 0, 88.18),
]
N=len(H); CAP=50000; CASH=1243.57
def load(k):
    rows=[[f"{d[8:10]}/{d[5:7]}",c] for d,c in (l.strip().split(',') for l in open(f'data/prices/{k}.csv').readlines()[1:] if l.strip())]
    return [(dt.datetime(2026,int(r[0][3:5]),int(r[0][:2])),float(r[1])) for r in rows]
cac=load('CAC40'); dates=[d for d,_ in cac]; T=len(dates); LR=T+1
P={h[1]:load(h[1]) for h in H}
for h in H: assert [d for d,_ in P[h[1]]]==dates, h[1]
tick=[h[2] for h in H]; PC=[L(2+i) for i in range(N)]; PCL=PC[-1]; CACC=L(2+N)

wb=openpyxl.Workbook(); wb.remove(wb.active)
ws0=wb.create_sheet("Start Here"); sc=wb.create_sheet("Contest Scorecard"); wh=wb.create_sheet("Holdings")
lm=wb.create_sheet("Line Metrics"); se=wb.create_sheet("Sectors"); pf=wb.create_sheet("Pro-forma Risk")
dp=wb.create_sheet("Daily Prices"); dr=wb.create_sheet("Daily Returns"); co=wb.create_sheet("Correlation")

# ---------- Start Here
ws0.sheet_properties.tabColor="5B9BD5"
ws0.merge_cells("A1:B1"); ws0["A1"]="NEXT CHALLENGE — PORTFOLIO METRICS (all contest indicators)"; ws0["A1"].font=F(b=True,color="FFFFFF",size=13); ws0["A1"].fill=HF
rows=[("Purpose","Computes every quantitative indicator named in the Next Challenge rules (gross performance, Sharpe, HHI, line & sector diversification, diversification ratio, UCITS 5/10/40) plus supporting risk metrics, for the ACTUAL portfolio held on 23/10/2026."),
("Two kinds of numbers","LIVE = from current holdings and prices (performance, weights, HHI, rules).  PRO-FORMA = the current weights applied to Jan–Sep 2026 daily returns (191 sessions) to estimate risk: volatility, Sharpe, beta, drawdown, VaR, diversification ratio. Pro-forma is an estimate of how this portfolio behaves, not its realised track record."),
("Inputs","Holdings: quantity, average cost, free-share count, current price (green) · Contest Scorecard: capital, cash, CAC 40 reference levels, risk-free rate (yellow). Update prices before each monthly ranking."),
("Scores /5","The rules do NOT publish weights or point scales. The 'Indicative score' column uses thresholds chosen for illustration (shown next to each metric) to highlight strengths and weaknesses. Real points may differ."),
("Data","Euronext official closes (live.euronext.com), corporate-action adjusted, not dividend-adjusted, retrieved 24/10/2026; current prices = closes of 23/10/2026. Cash = €1,243.57 from executed orders (matches NextWise total €50,799.89)."),
("Not investment advice","Educational analysis for a simulated competition.")]
for i,(a,b) in enumerate(rows,start=2):
    ws0.cell(i,1,a).font=F(b=True,color=NAVY); ws0.cell(i,1).fill=PatternFill("solid",fgColor=LBL); ws0.cell(i,1).alignment=Alignment(vertical="top")
    c=ws0.cell(i,2,b); c.alignment=Alignment(wrap_text=True,vertical="top"); c.font=F()
W(ws0,{"A":22,"B":120})

# ---------- Holdings
wh.sheet_properties.tabColor="00B050"
hdr(wh,1,["Company / ETF","Ticker","Type","Sector","Quantity","Avg cost (€)","of which free shares","Current price (€)","Market value (€)","Cost (€)","P&L (€)","P&L %","Weight (of total)","Weight (of invested)"])
for i,h in enumerate(H):
    r=i+2
    for col,v in [(1,h[0]),(2,h[2]),(3,h[3]),(4,h[4])]: wh.cell(r,col,v)
    for col,v,fm in [(5,h[5],'0'),(6,h[6],'#,##0.000'),(7,h[7],'0'),(8,h[8],'#,##0.000')]:
        c=wh.cell(r,col,v); inp(c); c.number_format=fm
    wh.cell(r,9,f"=E{r}*H{r}").number_format='#,##0.00'
    wh.cell(r,10,f"=E{r}*F{r}").number_format='#,##0.00'
    wh.cell(r,11,f"=I{r}-J{r}").number_format='#,##0.00;[Red]-#,##0.00'
    wh.cell(r,12,f"=H{r}/F{r}-1").number_format='0.00%;[Red]-0.00%'
    wh.cell(r,13,f"=I{r}/'Contest Scorecard'!$C$7").number_format='0.00%'
    wh.cell(r,14,f"=I{r}/$I${N+2}").number_format='0.00%'
TR=N+2
wh.cell(TR,1,"TOTAL INVESTED"); wh.cell(TR,9,f"=SUM(I2:I{N+1})").number_format='#,##0.00'; wh.cell(TR,10,f"=SUM(J2:J{N+1})").number_format='#,##0.00'
wh.cell(TR,11,f"=SUM(K2:K{N+1})").number_format='#,##0.00;[Red]-#,##0.00'; wh.cell(TR,13,f"=SUM(M2:M{N+1})").number_format='0.00%'
wh.cell(TR+1,1,"Value of free shares at grant (€) — fixed: 8 free shares granted 05/10 (some since sold)"); wh.cell(TR+1,10,945.71).number_format='#,##0.00'
for col in range(1,15): wh.cell(TR,col).font=F(b=True); wh.cell(TR,col).fill=PatternFill("solid",fgColor=GREEN)
wh.conditional_formatting.add(f"M2:M{N+1}",CellIsRule(operator="greaterThan",formula=["0.098"],fill=red))
wh.conditional_formatting.add(f"M2:M{N+1}",CellIsRule(operator="between",formula=["0.049","0.05"],fill=yel))
W(wh,{"A":32,"B":10,"C":7,"D":28,"E":9,"F":12,"G":10,"H":12,"I":13,"J":12,"K":11,"L":9,"M":11,"N":11}); wh.freeze_panes="C2"

# ---------- Daily Prices / Returns
dp.sheet_properties.tabColor="5B9BD5"; dr.sheet_properties.tabColor="5B9BD5"
hdr(dp,1,["Date"]+tick+["CAC 40"]); hdr(dr,1,["Date"]+tick+["CAC 40"])
for t in range(T):
    r=t+2; dp.cell(r,1,dates[t]).number_format="dd/mm/yyyy"
    for i,h in enumerate(H): dp.cell(r,2+i,P[h[1]][t][1]).number_format='#,##0.000'
    dp.cell(r,2+N,cac[t][1]).number_format='#,##0.00'
    dr.cell(r,1,f"='Daily Prices'!A{r}").number_format="dd/mm/yyyy"
    if t>0:
        for col in PC+[CACC]:
            c=dr[f"{col}{r}"]; c.value=f"='Daily Prices'!{col}{r}/'Daily Prices'!{col}{r-1}-1"; c.number_format='0.00%'
for w_ in (dp,dr):
    W(w_,{"A":12}); [W(w_,{c:9}) for c in PC+[CACC]]; w_.freeze_panes="B2"

# ---------- Pro-forma Risk
pf.sheet_properties.tabColor="5B9BD5"
pf["A1"]="Current weights (of total, cash = 0 return) →"; pf["A1"].font=F(b=True)
for i in range(N):
    col=L(10+i); pf[f"{col}1"]=tick[i]; pf[f"{col}1"].font=F(b=True)
    pf[f"{col}2"]=f"=Holdings!M{i+2}"; pf[f"{col}2"].number_format='0.00%'
WROW=f"$J$2:${L(9+N)}$2"
hdr(pf,4,["Date","Portfolio daily return (pro-forma)","CAC 40 daily return","Portfolio index (base 100)","Running peak","Drawdown","Active return","CAC 40 index"])
for t in range(T):
    r=t+5; src=t+2
    pf.cell(r,1,f"='Daily Returns'!A{src}").number_format="dd/mm/yyyy"
    if t==0:
        pf.cell(r,4,100); pf.cell(r,8,100)
    else:
        pf.cell(r,2,f"=SUMPRODUCT('Daily Returns'!B{src}:{PCL}{src},{WROW})").number_format='0.00%'
        pf.cell(r,3,f"='Daily Returns'!{CACC}{src}").number_format='0.00%'
        pf.cell(r,4,f"=D{r-1}*(1+B{r})"); pf.cell(r,8,f"=H{r-1}*(1+C{r})")
        pf.cell(r,7,f"=B{r}-C{r}").number_format='0.00%'
    pf.cell(r,5,f"=MAX($D$5:D{r})"); pf.cell(r,6,f"=D{r}/E{r}-1").number_format='0.00%'
    for col in (4,5,8): pf.cell(r,col).number_format='0.00'
PL=T+4; RP=f"'Pro-forma Risk'!$B$6:$B${PL}"; RM=f"'Pro-forma Risk'!$C$6:$C${PL}"
W(pf,{"A":12,"B":16,"C":14,"D":14,"E":12,"F":11,"G":12,"H":13}); pf.freeze_panes="B5"
ch=LineChart(); ch.title="Pro-forma: current portfolio vs CAC 40 (Jan–Sep 2026, base 100)"; ch.height=8; ch.width=20
ch.add_data(Reference(pf,min_col=4,min_row=4,max_row=PL),titles_from_data=True); ch.add_data(Reference(pf,min_col=8,min_row=4,max_row=PL),titles_from_data=True)
ch.set_categories(Reference(pf,min_col=1,min_row=5,max_row=PL)); ch.x_axis.number_format="mmm"; ch.y_axis.majorGridlines=None
ch.series[0].graphicalProperties.line.solidFill="17365D"; ch.series[1].graphicalProperties.line.solidFill="ED7D31"
pf.add_chart(ch,"J4")

# ---------- Line Metrics
lm.sheet_properties.tabColor="5B9BD5"
hdr(lm,1,["Company / ETF","Ticker","Sector","Weight","Return Jan–Sep","Ann. volatility","Beta vs CAC 40","Correlation vs CAC 40","Max drawdown","Ann. Sharpe","Risk contribution","Risk share ÷ weight","Avg corr. with other holdings"])
for i,h in enumerate(H):
    r=i+2; col=PC[i]; rg=f"'Daily Returns'!{col}3:{col}{LR}"; mk=f"'Daily Returns'!${CACC}$3:${CACC}${LR}"
    lm.cell(r,1,h[0]); lm.cell(r,2,h[2]); lm.cell(r,3,h[4])
    lm.cell(r,4,f"=Holdings!M{r}").number_format='0.00%'
    lm.cell(r,5,f"='Daily Prices'!{col}{LR}/'Daily Prices'!{col}2-1").number_format='0.0%;[Red]-0.0%'
    lm.cell(r,6,f"=_xlfn.STDEV.S({rg})*SQRT(252)").number_format='0.0%'
    lm.cell(r,7,f"=_xlfn.COVARIANCE.S({rg},{mk})/_xlfn.VAR.S({mk})").number_format='0.00'
    lm.cell(r,8,f"=CORREL({rg},{mk})").number_format='0.00'
    lm.cell(r,9,f"=MIN('Daily Prices'!{col}2:{col}{LR}/SUBTOTAL(4,OFFSET('Daily Prices'!{col}2,0,0,ROW('Daily Prices'!{col}2:{col}{LR})-1)))-1")
    # replace with helper-free formula below (computed in python-safe way)
    lm.cell(r,10,f"=(AVERAGE({rg})-((1+'Contest Scorecard'!$C$11)^(1/252)-1))/_xlfn.STDEV.S({rg})*SQRT(252)").number_format='0.00'
    lm.cell(r,11,f"=D{r}*_xlfn.COVARIANCE.S({rg},{RP})/_xlfn.VAR.S({RP})").number_format='0.0%'
    lm.cell(r,12,f"=IFERROR(K{r}/D{r},\"\")").number_format='0.00'
    lm.cell(r,13,f"=(SUM(Correlation!{L(2+i)}2:{L(2+i)}{N+1})-1)/({N}-1)").number_format='0.00'
lm.cell(N+2,1,"TOTAL / weighted").font=F(b=True)
lm.cell(N+2,4,f"=SUM(D2:D{N+1})").number_format='0.00%'
lm.cell(N+2,6,f"=SUMPRODUCT(D2:D{N+1},F2:F{N+1})").number_format='0.0%'
lm.cell(N+2,7,f"=SUMPRODUCT(D2:D{N+1},G2:G{N+1})").number_format='0.00'
lm.cell(N+2,11,f"=SUM(K2:K{N+1})").number_format='0.0%'
lm.cell(N+3,1,"Risk contribution = weight × Cov(line, portfolio) / Var(portfolio); sums to 100%. 'Risk share ÷ weight' > 1.5 = the line adds clearly more risk than its size.").font=F(i=True,color="7F7F7F")
lm.conditional_formatting.add(f"L2:L{N+1}",CellIsRule(operator="greaterThan",formula=["1.5"],fill=yel))
lm.conditional_formatting.add(f"E2:E{N+1}",CellIsRule(operator="lessThan",formula=["0"],fill=red))
W(lm,{"A":32,"B":10,"C":28,"D":9,"E":12,"F":11,"G":10,"H":11,"I":11,"J":10,"K":11,"L":11,"M":12}); lm.freeze_panes="C2"

# max drawdown per line: use Drawdown helper columns on Daily Prices to the right (simpler & LibreOffice-safe)
base=2+N+2  # leave a gap column
dp.cell(1,base-1,"Drawdown helpers →").font=F(i=True,color="7F7F7F")
for i in range(N):
    col=PC[i]; hc=L(base+i); dp.cell(1,base+i,f"DD {tick[i]}").font=F(b=True)
    for t in range(T):
        r=t+2; c=dp.cell(r,base+i,f"={col}{r}/MAX(${col}$2:{col}{r})-1"); c.number_format='0.0%'
    lm.cell(i+2,9,f"=MIN('Daily Prices'!{hc}2:{hc}{LR})").number_format='0.0%'

# ---------- Correlation
co.sheet_properties.tabColor="5B9BD5"
hdr(co,1,["Correlation"]+tick)
for i in range(N):
    r=i+2; c=co.cell(r,1,tick[i]); c.font=F(b=True,color="FFFFFF"); c.fill=HF
    for j in range(N):
        a,b=PC[i],PC[j]
        x=co.cell(r,2+j,f"=CORREL('Daily Returns'!{a}$3:{a}${LR},'Daily Returns'!{b}$3:{b}${LR})"); x.number_format='0.00'; x.font=F(size=9)
co.conditional_formatting.add(f"B2:{PCL}{N+1}",ColorScaleRule(start_type='num',start_value=-0.4,start_color='5B9BD5',mid_type='num',mid_value=0.2,mid_color='FFFFFF',end_type='num',end_value=1,end_color='F8696B'))
W(co,{"A":10}); [W(co,{c:8}) for c in PC]; co.freeze_panes="B2"

# ---------- Sectors
se.sheet_properties.tabColor="5B9BD5"
hdr(se,1,["Sector","Weight (of total)","Lines","Weight²"])
secs=sorted(set(h[4] for h in H))
for k,s in enumerate(secs):
    r=k+2; se.cell(r,1,s)
    se.cell(r,2,f"=SUMIF(Holdings!$D$2:$D${N+1},A{r},Holdings!$M$2:$M${N+1})").number_format='0.00%'
    se.cell(r,3,f'=COUNTIF(Holdings!$D$2:$D${N+1},A{r})')
    se.cell(r,4,f"=B{r}^2").number_format='0.0000'
SE=len(secs)+1
se.cell(SE+1,1,"Cash"); se.cell(SE+1,2,"='Contest Scorecard'!C8").number_format='0.00%'
se.cell(SE+2,1,"Check: total"); se.cell(SE+2,2,f"=SUM(B2:B{SE+1})").number_format='0.00%'
W(se,{"A":34,"B":16,"C":8,"D":10}); se.freeze_panes="A2"
pc=PieChart(); pc.title="Sector allocation"; pc.height=10; pc.width=14
pc.add_data(Reference(se,min_col=2,min_row=1,max_row=SE+1),titles_from_data=True); pc.set_categories(Reference(se,min_col=1,min_row=2,max_row=SE+1))
se.add_chart(pc,"F2")

# ---------- Contest Scorecard
sc.sheet_properties.tabColor=NAVY
sc.merge_cells("A1:G1"); sc["A1"]="CONTEST SCORECARD — actual portfolio, close of 23/10/2026"; sc["A1"].font=F(b=True,color="FFFFFF",size=12); sc["A1"].fill=HF
hdr(sc,2,["Metric","How it is computed","Value","Indicative score /5","Thresholds used for the score (illustrative)","Comment",""])
r=3; sec_fill(sc,r,"INPUTS")
inputs=[("Capital (€)","Next Challenge individual allocation",CAP,'#,##0.00'),
("Cash (€)","From executed orders, 23/10/2026",CASH,'#,##0.00'),
("CAC 40 at contest start (05/10/2026 open)","Euronext",7847.91,'#,##0.00'),
("CAC 40 now (23/10/2026 close)","Euronext",7782.82,'#,##0.00')]
# rows: 4 capital,5 cash,6,7 -> but C7 used as total in Holdings; restructure: put total at C7
# Use explicit layout
layout={}
rr=4
for a,b,v,fm in inputs:
    sc.cell(rr,1,a).font=F(b=True,color=NAVY); sc.cell(rr,2,b).font=F(color="404040"); c=sc.cell(rr,3,v); c.number_format=fm; inp(c,YEL); layout[a]=rr; rr+=1
sc.cell(rr,1,"Annual risk-free rate").font=F(b=True,color=NAVY); sc.cell(rr,2,"Placeholder (≈ ECB deposit rate); used in Sharpe").font=F(color="404040")
c=sc.cell(rr,3,0.02); c.number_format='0.00%'; inp(c,YEL); RF=rr; rr+=1
CAPR,CASHR,CAC0,CAC1=4,5,6,7
from openpyxl.workbook.defined_name import DefinedName
def name(n,ref): wb.defined_names[n]=DefinedName(n,attr_text=ref)
name("SC_Capital",f"'Contest Scorecard'!$C${CAPR}"); name("SC_Cash",f"'Contest Scorecard'!$C${CASHR}"); name("SC_RF",f"'Contest Scorecard'!$C${RF}")
M=f"Holdings!$M$2:$M${N+1}"; NW=f"Holdings!$N$2:$N${N+1}"; QQ=f"Holdings!$E$2:$E${N+1}"; TY=f"Holdings!$C$2:$C${N+1}"
def hi(t): return lambda c: f'=IF({c}="","",IF({c}>={t[3]},5,IF({c}>={t[2]},4,IF({c}>={t[1]},3,IF({c}>={t[0]},2,1)))))'
def lo(t): return lambda c: f'=IF({c}="","",IF({c}<={t[3]},5,IF({c}<={t[2]},4,IF({c}<={t[1]},3,IF({c}<={t[0]},2,1)))))'
def pf_(cond): return lambda c: f'=IF({c}{cond},5,1)'
rows_spec=[]
def block(title): rows_spec.append(("__",title))
def m(metric,how,formula,fm,score=None,thr="",comment="",key=None): rows_spec.append((metric,how,formula,fm,score,thr,comment,key))
block("1 · GROSS PERFORMANCE (live)")
m("Total portfolio value (€)","Σ quantity × current price + cash",f"=Holdings!I{TR}+SC_Cash",'#,##0.00',key="TOT")
m("Gross return (NextWise basis)","Total value ÷ (€50,000 + free shares at grant value) − 1 — NextWise counts free shares as starting capital",f"=TOT/(SC_Capital+Holdings!J{TR+1})-1",'0.00%;[Red]-0.00%')
m("Return vs €50,000 only","Total value ÷ €50,000 − 1 (treats free shares as gains; NOT the NextWise figure)","=TOT/SC_Capital-1",'0.00%;[Red]-0.00%')
m("CAC 40 return since contest start","CAC now ÷ CAC at 05/10 − 1",f"=C{CAC1}/C{CAC0}-1",'0.00%;[Red]-0.00%')
m("Excess return vs CAC 40","Gross return − CAC 40 return","=GR-CR",'+0.00%;[Red]-0.00%',hi((-0.02,0,0.01,0.03)),"≥+3% → 5 · ≥+1% → 4 · ≥0 → 3 · ≥−2% → 2","Only 2 days invested: not meaningful yet",key=None)
block("2 · RISK-ADJUSTED PERFORMANCE (pro-forma, current weights on Jan–Sep 2026)")
m("Pro-forma return Jan–Sep","Current weights × daily returns, compounded",f"='Pro-forma Risk'!D{PL}/100-1",'0.00%;[Red]-0.00%')
m("CAC 40 return Jan–Sep","Benchmark, same period",f"='Pro-forma Risk'!H{PL}/100-1",'0.00%;[Red]-0.00%')
m("Annualized volatility","STDEV(daily returns) × √252",f"=_xlfn.STDEV.S({RP})*SQRT(252)",'0.00%',lo((0.18,0.14,0.11,0.08)),"≤8% → 5 · ≤11% → 4 · ≤14% → 3 · ≤18% → 2","CAC 40 ≈ 14.8%",key="VOL")
m("Sharpe ratio (annualized)","(mean daily return − daily rf) ÷ σ × √252  ← scored by the contest",f"=(AVERAGE({RP})-((1+SC_RF)^(1/252)-1))/_xlfn.STDEV.S({RP})*SQRT(252)",'0.00',hi((0,0.3,0.6,1)),"≥1 → 5 · ≥0.6 → 4 · ≥0.3 → 3 · ≥0 → 2","Pro-forma, in-sample: real Sharpe will be lower")
m("CAC 40 Sharpe (same period)","Benchmark",f"=(AVERAGE({RM})-((1+SC_RF)^(1/252)-1))/_xlfn.STDEV.S({RM})*SQRT(252)",'0.00')
m("Beta vs CAC 40","Cov(portfolio, CAC) ÷ Var(CAC)",f"=_xlfn.COVARIANCE.S({RP},{RM})/_xlfn.VAR.S({RM})",'0.00',comment="0.45 = moves ~45% as much as the index")
m("Correlation with CAC 40","CORREL(portfolio, CAC)",f"=CORREL({RP},{RM})",'0.00')
m("Tracking error","STDEV(portfolio − CAC) × √252",f"=_xlfn.STDEV.S('Pro-forma Risk'!G6:G{PL})*SQRT(252)",'0.00%')
m("Maximum drawdown","Worst fall from a previous peak",f"=MIN('Pro-forma Risk'!F5:F{PL})",'0.00%',hi((-0.16,-0.12,-0.09,-0.06)),"≥−6% → 5 · ≥−9% → 4 · ≥−12% → 3 · ≥−16% → 2","CAC 40 Jan–Sep: −11.1%")
m("1-day VaR 95% (€)","5th percentile of daily returns × total value",f"=-PERCENTILE({RP},0.05)*TOT",'#,##0',comment="A 'bad day' (1 in 20) costs about this much")
m("Worst day (€)","Minimum daily return × total value",f"=-MIN({RP})*TOT",'#,##0')
block("3 · DIVERSIFICATION (live weights)")
m("Number of lines held","Count of positions with quantity > 0",f'=COUNTIF({QQ},">0")','0',hi((10,12,16,20)),"≥20 → 5 · ≥16 → 4 · ≥12 → 3 · ≥10 → 2","Line diversification is scored")
m("Number of individual stocks","Type = Stock",f'=COUNTIFS({TY},"Stock",{QQ},">0")','0')
m("Number of sectors","Distinct sectors with weight > 0",f'=COUNTIF(Sectors!B2:B{SE},">0")','0',hi((4,6,9,12)),"≥12 → 5 · ≥9 → 4 · ≥6 → 3 · ≥4 → 2","Sector diversification is scored")
m("Largest sector weight","MAX of sector weights",f"=MAX(Sectors!B2:B{SE})",'0.00%',lo((0.35,0.25,0.20,0.15)),"≤15% → 5 · ≤20% → 4 · ≤25% → 3 · ≤35% → 2")
m("HHI (lines)","Σ weight² (weights of total, cash excluded)  ← scored",f"=SUMPRODUCT({M},{M})",'0.0000',lo((0.15,0.10,0.07,0.05)),"≤0.05 → 5 · ≤0.07 → 4 · ≤0.10 → 3 · ≤0.15 → 2","Lower = less concentrated")
m("Effective number of lines","1 ÷ HHI of invested weights",f"=1/SUMPRODUCT({NW},{NW})",'0.0')
m("HHI (sectors)","Σ sector weight²",f"=SUM(Sectors!D2:D{SE})",'0.0000')
m("Top-5 lines weight","Sum of the 5 largest weights",f"=LARGE({M},1)+LARGE({M},2)+LARGE({M},3)+LARGE({M},4)+LARGE({M},5)",'0.00%')
m("Diversification ratio","Σ wᵢσᵢ ÷ σ portfolio  ← scored",f"='Line Metrics'!F{N+2}/VOL",'0.00',hi((1.3,1.6,2.0,2.5)),"≥2.5 → 5 · ≥2.0 → 4 · ≥1.6 → 3 · ≥1.3 → 2","Higher = diversification works")
m("Average pairwise correlation","Mean of off-diagonal correlations",f"=(SUM(Correlation!B2:{PCL}{N+1})-{N})/({N}*{N}-{N})",'0.00',lo((0.5,0.4,0.3,0.2)),"≤0.2 → 5 · ≤0.3 → 4 · ≤0.4 → 3 · ≤0.5 → 2")
block("4 · RULES (pass = 5, fail = 1)")
m("≥ 10 individual stocks","Contest rule (individual)",f'=COUNTIFS({TY},"Stock",{QQ},">0")','0',pf_(">=10"),"Pass if ≥10")
m("≥ 4 sectors","Contest rule (individual)",f'=COUNTIF(Sectors!B2:B{SE},">0")','0',pf_(">=4"),"Pass if ≥4")
m("Largest line ≤ 15%","Contest rule (individual)",f"=MAX({M})",'0.00%',pf_("<=0.15"),"Pass if ≤15%")
m("UCITS: largest line ≤ 10%","5/10/40 rule (scored)",f"=MAX({M})",'0.00%',pf_("<=0.10"),"Pass if ≤10%")
m("UCITS: Σ lines > 5% ≤ 40%","5/10/40 rule (scored)",f'=SUMIF({M},">0.05")','0.00%',pf_("<=0.40"),"Pass if ≤40%")
m("Cash weight","Cash ÷ total value","=SC_Cash/TOT",'0.00%',comment="Target 3–6%")

r=rr+1; keyrow={}; score_cells=[]
for spec in rows_spec:
    if spec[0]=="__":
        sec_fill(sc,r,spec[1]); r+=1; continue
    metric,how,formula,fm,score,thr,comment,key=spec
    if metric=="Gross return (NextWise basis)": keyrow["GR"]=r
    if metric=="CAC 40 return since contest start": keyrow["CR"]=r
    if key: keyrow[key]=r
    sc.cell(r,1,metric).font=F(b=True,color=NAVY); sc.cell(r,2,how).font=F(color="404040"); sc.cell(r,2).alignment=Alignment(wrap_text=True)
    c=sc.cell(r,3,formula); c.number_format=fm
    if score:
        s=sc.cell(r,4,score(f"C{r}")); s.alignment=Alignment(horizontal="center"); score_cells.append(f"D{r}")
    sc.cell(r,5,thr).font=F(size=9,color="404040"); sc.cell(r,6,comment).font=F(size=9,i=True,color="404040")
    r+=1
# substitute placeholders
for row in sc.iter_rows(min_row=1,max_row=r,min_col=3,max_col=3):
    c=row[0]
    if isinstance(c.value,str):
        v=c.value
        for k,rowi in keyrow.items(): v=v.replace(k if k in ("TOT","VOL") else f"={k}" if False else k, f"$C${rowi}") if k in ("TOT","VOL") else v
        v=v.replace("=GR-CR",f"=C{keyrow['GR']}-C{keyrow['CR']}")
        c.value=v
name("SC_Total",f"'Contest Scorecard'!$C${keyrow['TOT']}")
r+=1
sec_fill(sc,r,"OVERALL (quantitative, indicative)"); r+=1
sc.cell(r,1,"Average score /5").font=F(b=True,color=NAVY); sc.cell(r,3,f"=AVERAGE({','.join(score_cells)})").number_format='0.00'
sc.cell(r,2,f"Mean of the {len(score_cells)} scored metrics (equal weights — assumption)").font=F(color="404040"); AV=r; r+=1
sc.cell(r,1,"Indicative score /100").font=F(b=True,color=NAVY); c=sc.cell(r,3,f"=C{AV}/5*100"); c.number_format='0'; c.font=F(b=True,size=12); r+=2
sec_fill(sc,r,"5 · QUALITATIVE CRITERIA — self-check (type Yes / No)"); r+=1
hdr(sc,r,["Criterion (Art. 6)","What to do","Done this period?","","Tip","",""]); r+=1
QS=r
qual=[("Information sources & NextWise tools","Read news/analysis pages for your holdings; use the platform's research tools weekly","Log what you read and how it changed (or did not change) a decision"),
("Dashboard use","Open your NextWise Dashboard regularly (performance, allocation)","Check weights vs 5/10/40 before each Friday ranking"),
("Quizzes","Complete every quiz published","Easy points — do them as soon as they appear"),
("Chat communication (individual)","Post relevant, personal comments on the public chat (e.g., why you hold TotalEnergies as a hedge)","Write in your own words: Art. 7 may lower generic/automated content"),
("Investment rationale log","Keep 2–3 lines of reasoning for every buy/sell","Useful for any jury questions and for your own review")]
for a,b,tip in qual:
    sc.cell(r,1,a).font=F(b=True,color=NAVY); sc.cell(r,2,b).font=F(color="404040"); sc.cell(r,2).alignment=Alignment(wrap_text=True)
    c=sc.cell(r,3,"No"); inp(c,YEL); sc.cell(r,5,tip).font=F(size=9,i=True,color="404040"); sc.row_dimensions[r].height=28; r+=1
sc.cell(r,1,"Qualitative checklist completed").font=F(b=True); sc.cell(r,3,f'=COUNTIF(C{QS}:C{r-1},"Yes")&" / {len(qual)}"')
from openpyxl.worksheet.datavalidation import DataValidation
dv=DataValidation(type="list",formula1='"Yes,No"',allow_blank=True); sc.add_data_validation(dv); dv.add(f"C{QS}:C{r-1}")
for cl in score_cells:
    pass
sc.conditional_formatting.add(f"D4:D{r}",CellIsRule(operator="greaterThanOrEqual",formula=["4"],fill=grn))
sc.conditional_formatting.add(f"D4:D{r}",CellIsRule(operator="equal",formula=["3"],fill=yel))
sc.conditional_formatting.add(f"D4:D{r}",CellIsRule(operator="lessThanOrEqual",formula=["2"],fill=red))
W(sc,{"A":38,"B":52,"C":14,"D":11,"E":38,"F":36,"G":2}); sc.freeze_panes="A3"

# fix references to scorecard cells used elsewhere
for w_ in (wh,lm,se):
    for row in w_.iter_rows():
        for c in row:
            if isinstance(c.value,str):
                c.value=c.value.replace("'Contest Scorecard'!$C$7","SC_Total").replace("'Contest Scorecard'!$C$11","SC_RF").replace("'Contest Scorecard'!C8","SC_Cash/SC_Total")

for w_ in wb:
    for row in w_.iter_rows():
        for c in row:
            f=c.font
            if f is None or f.name!="Arial": c.font=Font(name="Arial",size=10,b=f.b if f else None,i=f.i if f else None,color=f.color if f else None)
wb.save("metrics.xlsx"); print("ok",keyrow)
