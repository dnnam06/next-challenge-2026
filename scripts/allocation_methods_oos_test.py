import pandas as pd, numpy as np
from scipy.optimize import minimize
dp=pd.read_excel('out.xlsx',sheet_name='Daily Prices',index_col=0).iloc[:,:41]
px=dp.iloc[:,:40]; R=px.pct_change().dropna(); cac=dp.iloc[:,40].pct_change().dropna()
sect=pd.read_excel('out.xlsx',sheet_name='Holdings').iloc[:40].set_index('Ticker')['Sector']
def stats(w,R,m):
    p=R@w; v=(1+p).prod()-1; vol=p.std()*np.sqrt(252); nav=(1+p).cumprod(); dd=(nav/nav.cummax()-1).min()
    return f"ret {v:+.1%} vol {vol:.1%} mdd {dd:.1%} beta {np.cov(p,m)[0,1]/m.var():.2f}"
def minvar(R,cap=0.08):
    S=R.cov().values*1e4; n=S.shape[0]
    r=minimize(lambda w:w@S@w,np.ones(n)/n,bounds=[(0,cap)]*n,constraints={'type':'eq','fun':lambda w:w.sum()-1},method='SLSQP')
    return r.x
def maxsh(R,cap=0.08):
    mu=R.mean().values*1e2; S=R.cov().values*1e4;n=len(mu)
    r=minimize(lambda w:-(w@mu)/np.sqrt(w@S@w),np.ones(n)/n,bounds=[(0,cap)]*n,constraints={'type':'eq','fun':lambda w:w.sum()-1},method='SLSQP')
    return r.x
n=40; ew=np.ones(n)/n; iv=1/R.std().values; iv/=iv.sum()
mv=minvar(R); ms=maxsh(R)
print("CAC40     ",stats(np.array([1.0]),cac.to_frame(),cac))
for nm,w in [('EqualW',ew),('InvVol',iv),('MinVar',mv),('MaxSharpe',ms)]: print(f"{nm:10s}",stats(w,R,cac), f"n>0.5%:{(w>0.005).sum()}")
# out-of-sample: fit on Jan-Jun, test Jul-Sep
tr=R[R.index<'2026-07-01']; te=R[R.index>='2026-07-01']; mte=cac[cac.index>='2026-07-01']
print("\nOOS Jul-Sep  CAC", f"{(1+mte).prod()-1:+.1%}")
iv2=1/tr.std().values; iv2/=iv2.sum()
for nm,w in [('EqualW',ew),('InvVol',iv2),('MinVar',minvar(tr)),('MaxSharpe',maxsh(tr))]: print(f"{nm:10s}",stats(w,te,mte))
# momentum check: top10 H1 performers, return in Q3
h1=(1+tr).prod()-1; top=h1.nlargest(10).index; bot=h1.nsmallest(10).index
print("top10 H1 -> Q3", f"{((1+te[top]).prod()-1).mean():+.1%}", " bottom10 H1 -> Q3", f"{((1+te[bot]).prod()-1).mean():+.1%}")
w=pd.Series(mv,index=R.columns); print("\nMinVar weights:",(w[w>0.005].sort_values(ascending=False)*100).round(1).to_dict()); print("MaxSh:",(pd.Series(ms,index=R.columns)[lambda s:s>0.005].sort_values(ascending=False)*100).round(1).to_dict())
print("\nMinVar by sector:\n",(w.groupby(sect).sum()[lambda s:s>0.005].sort_values(ascending=False)*100).round(1).to_string())
w2=pd.Series(iv,index=R.columns); print("\nInvVol top/bottom:",(w2.sort_values()*100).round(1).iloc[[0,1,2,-3,-2,-1]].to_dict())
