"""Runs the base case, both bounds, one-way DSA, scenarios and PSA with engine.py.
Writes results.json, which build.py pastes into the DSA, Scenarios and PSA sheets.
Run: python analyses.py"""
import json, numpy as np, sys
from pathlib import Path
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from engine import run, lfs_er, BAEK_AGE
NORM=BAEK_AGE  # age- and sex-specific paid-work norms (Baek et al. 2026, Table 3)
A0=(56*6.9+611*6.0+41*10.0)/708/100; P0=(56*17.3+611*14.0+41*11.0)/708/100
UB={'A':A0,'P':P0}                                   # base case = upper bound (comparator index 1)
LB={**UB,'comp_norm':NORM,'ap_attrib':'caregiving'}  # lower bound = population-norm baseline
keys=['paly_lost_disc','qaly_lost_disc','cost_disc','paly_lost_undisc']
er,_=lfs_er()
def R(extra,b=UB): return run({**b,**extra})
ub=run(UB); lb=run(LB)
# age-consistent L reference: model mothers' employment ratio
Lw=1-(166/297)/ub['erw_F']
dsa=[
 ("Presenteeism (7–21%)",{'P':0.07},{'P':0.21}),
 ("Absenteeism (3–10%)",{'A':0.03},{'A':0.10}),
 ("Secondary caregiver's share of the effect (0–1)",{'sec_effect':0.0},{'sec_effect':1.0}),
 ("Mothers' labour force participation reduction (5–31%)",{'L_mother_override':0.05},{'L_mother_override':0.31}),
 ("Fathers' labour force participation reduction (0–5%)",{'L_father':0.0},{'L_father':0.05}),
 ("Caregiver utility ratio (0.86–0.80)",{'util_ratio':0.79/0.92},{'util_ratio':0.74/0.92}),
 ("Value of a PALY (±10%)",{'va_emp':102672*0.9},{'va_emp':102672*1.1}),
 ("Mothers' mean age at birth (28.3–31.5 y)",{'mab_shift':-2.2},{'mab_shift':1.0}),
 ("Fathers' age gap (2–5 y)",{'father_gap':2},{'father_gap':5}),
 ("Mothers' share of primary caregiving (69.8–79.6%)",{'primary_female':0.698},{'primary_female':0.796}),
 ("Discount rate (5%–0%)",{'disc':0.05},{'disc':0.0}),
 ("Registered autistic children 0–18 (47,431–53,353)",{'cohort_scale':47431/47848.94},{'cohort_scale':53353/47848.94}),
]
dsa_out=[[lab]+[R(lo)[k] for k in keys]+[R(hi)[k] for k in keys] for lab,lo,hi in dsa]
dsa_out.sort(key=lambda r: -abs(r[7]-r[3]))
mild={'mild_A':0.6*A0,'mild_P':0.6*P0}
scen=[
 ('Base case (upper bound: comparator productivity index 1)',{},UB),
 ('Lower bound: comparator at age-specific population paid-work norms (women 0.810–0.827, men 0.845–0.856)',{},LB),
 ('Independent route: own-health caregiver WPAI (absenteeism 10.8%, presenteeism 29.4%) minus population norms',{'A':0.108,'P':0.294,'comp_norm':NORM,'ap_attrib':'allcause'},UB),
 ('Inputs from WPAI:CG only (absenteeism 6.9%, presenteeism 17.3%)',{'A':0.069,'P':0.173},UB),
 ('Inputs pooled by simple mean (absenteeism 7.6%, presenteeism 14.1%)',{'A':0.0763,'P':0.141},UB),
 ('Inputs excluding systemic JIA (absenteeism 6.1%, presenteeism 14.3%)',{'A':(56*6.9+611*6)/667/100,'P':(56*17.3+611*14)/667/100},UB),
 ('Chronic-disease caregiver meta-analysis, mixed instruments (absenteeism 14%, presenteeism 32%)',{'A':0.14,'P':0.32},UB),
 ('Lower bound, all-ages norms (women 0.815, men 0.847)',{'comp_norm':{'F':0.815,'M':0.847}},LB),
 ('Lower bound with Finnish weighted paid + unpaid norms (women 0.76, men 0.78)',{'comp_norm':{'F':0.76,'M':0.78}},LB),
 ('Lower bound with baseline productivity 0.95 (Canadian presenteeism norm, absenteeism not included)',{'comp_norm':{'F':0.951,'M':0.951}},LB),
 ('Secondary caregiver bears no effect (s = 0)',{'sec_effect':0.0},UB),
 ('Both parents bear the full effect (s = 1)',{'sec_effect':1.0},UB),
 ('Household unit of analysis (1.10 children per household, 7% single-parent)',{'hh_based':True},UB),
 ('Household unit of analysis (1.05 children per household, 3% single-parent)',{'hh_based':True,'children_per_hh':1.05,'sp_share':0.03},UB),
 ('Household unit of analysis (1.20 children per household, 13% single-parent)',{'hh_based':True,'children_per_hh':1.20,'sp_share':0.13},UB),
 ('Lifelong caregiving (registered autistic adults aged 19–59 included)',{'lifelong':True},UB),
 ('10-year horizon (2026–2035)',{'horizon':10},UB),
 ('20-year horizon (2026–2045)',{'horizon':20},UB),
 ('Registration grows 23.5% a year, tapering to 0 by 2031',{'reg_g0':0.235,'reg_taper':5},UB),
 ('Prevalence-based denominator (school census)',{'prev_based':True},UB),
 ("Mothers' labour force participation reduction 31%",{'L_mother_override':0.31},UB),
 ("Mothers' reduction referenced to modelled mothers' age mix (%.1f%%)"%(Lw*100),{'L_mother_override':Lw},UB),
 ('Additive productivity index',{'additive_PI':True},UB),
 ('Utility ratio for all intellectual-disability caregivers (0.87)',{'util_ratio':0.80/0.92},UB),
 ('25% of children with lower support needs (inputs × 0.6)',{'mild_share':0.25,**mild},UB),
 ('50% of children with lower support needs (inputs × 0.6)',{'mild_share':0.50,**mild},UB),
 ('Wage-based valuation (median wage RM2,940 a month)',{'valuation':'wage'},UB),
 ('Constant 2015 prices',{'prices':'constant'},UB),
 ('Live births fall 2% a year',{'births_growth':-0.02},UB),
 ('Real productivity growth 2% a year',{'va_growth':0.02},UB),
 ('Discount rate 0%',{'disc':0.0},UB),
 ('Discount rate 5%',{'disc':0.05},UB),
]
scen_out=[]
for lab,pp,b in scen:
    r=R(pp,b); scen_out.append([lab]+[r[k] for k in keys]+[r['pct_lost_F'],r['pct_lost_M'],r['pct_lost_all'],r['paly_lost_F_disc']/r['paly_lost_disc'],r['exit_disc']/r['paly_lost_disc'],r['abs_disc']/r['paly_lost_disc'],r['pres_disc']/r['paly_lost_disc']])
# Sansom basis: comparator 1, full effect on both parents, 10 years, 5%
sb=R({'sec_effect':1.0,'horizon':10,'disc':0.05})
# PSA
def beta_ms(m,s):
    k=m*(1-m)/s**2-1; return m*k,(1-m)*k
aA,bA=beta_ms(A0,(0.10-0.03)/3.92); aP,bP=beta_ms(P0,(0.21-0.07)/3.92)
aU,bU=beta_ms(0.77/0.92,(0.79-0.74)/0.92/3.92); aL,bL=beta_ms(0.178,(0.31-0.05)/3.92)
gk=(1.96/0.1)**2; gth=102672/gk
pk=['paly_lost_F_disc','paly_lost_M_disc','paly_lost_disc','paly_lost_F_undisc','paly_lost_M_undisc','paly_lost_undisc','pct_lost_F','pct_lost_M','pct_lost_all',
    'qaly_lost_F_disc','qaly_lost_M_disc','qaly_lost_disc','qaly_lost_undisc','cost_F_disc','cost_M_disc','cost_disc','cost_F_undisc','cost_M_undisc','cost_undisc',
    'pi_F','pi_M','pi_overall','paly_per_parent_year','paly_per_parent_year_disc','cost_per_parent_year','exit_disc','abs_disc','pres_disc']
def psa(bound,sdist='beta22',N=1000):
    rng=np.random.default_rng(20261112); rngU=np.random.default_rng(20261113); rngS=np.random.default_rng(20261117)
    out=[]; dr=[]
    for i in range(N):
        s_=rngS.beta(2,2) if sdist=='beta22' else rngS.uniform(0,1)
        d=dict(L_mother_override=rng.beta(aL,bL),primary_female=rng.beta(222,75),L_father=rng.uniform(0,0.05),A=rng.beta(aA,bA),P=rng.beta(aP,bP),
               util_ratio=rngU.beta(aU,bU),va_emp=rng.gamma(gk,gth),mab_shift=rng.uniform(-2.2,1.0),father_gap=rng.uniform(2,5),
               cohort_scale=rng.uniform(47431/47848.94,53353/47848.94),sec_effect=s_)
        r=run({**bound,**d}); out.append([r[k] for k in pk]); dr.append([d[k] for k in ['L_mother_override','primary_female','L_father','A','P','util_ratio','va_emp','mab_shift','father_gap','cohort_scale','sec_effect']]+[r['paly_lost_disc'],r['qaly_lost_disc'],r['cost_disc'],r['paly_lost_undisc']])
    a=np.array(out)
    res={k:dict(mean=float(a[:,j].mean()),lo=float(np.percentile(a[:,j],2.5)),hi=float(np.percentile(a[:,j],97.5))) for j,k in enumerate(pk)}
    res['_draws']=dr; return res
P_UB=psa(UB); P_LB=psa(LB); P_UBu=psa(UB,'unif')
def det(r): return {k:float(r[k]) for k in pk+['parent_years','pi_emp_F','pi_emp_M','emp_rel_F','emp_rel_M','py_F','py_M','w_F','w_M']}
ann={}
for nm,b in (('ub',UB),('lb',LB)):
    r=run(b,detail=True); a=r['annual']
    ann[nm]=dict(years=r['years'],paly=a['paly_lost'].tolist(),qaly=a['qaly_lost'].tolist(),parents=a['parents'].tolist())
json.dump(dict(inputs=dict(A=A0,P=P0,Lw=Lw,beta_A=(aA,bA),beta_P=(aP,bP),beta_L=(aL,bL),beta_U=(aU,bU),gamma=(gk,gth)),ub=det(ub),lb=det(lb),dsa=dsa_out,scen=scen_out,
               sansom=dict(pct_all=sb['pct_lost_all'],pct_F=sb['pct_lost_F'],pct_M=sb['pct_lost_M']),
               psa_ub=P_UB,psa_lb=P_LB,psa_ub_unif=P_UBu,annual=ann),open(HERE / 'results.json','w'),indent=1)
print('done')
