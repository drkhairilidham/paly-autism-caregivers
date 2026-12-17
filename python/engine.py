"""Reference engine for the PALY caregiver model.
Mirrors the Excel workbook equations exactly; used for verification, DSA, scenarios and PSA."""
import json, math, copy
import numpy as np

from pathlib import Path
HERE = Path(__file__).resolve().parent
LFS = json.load(open(HERE / 'lfs.json'))

DATA = {
    # DOSM 2025 population ('000) by 5-yr group, PWD Statistics 2025 Table 1.2
    'pop2025': {'M': [1169.6, 1295.0, 1350.5, 1415.4], 'F': [1092.4, 1241.4, 1258.3, 1289.3]},
    # Autism (ASD): JKM registered autism, all ages, Dec 2025 = 83,585 (Dewan Negara reply, 31 Jul 2026).
    # JKM publishes age/sex only for the learning-disability category (which contains autism), Table 9.6 (Active) 2025:
    # all ages 326,387; 0-18 186,843. Autism is distributed on that structure: count x 83,585/326,387.
    'aut_total': 83585, 'ldcat_total': 326387,
    'ldcat2025': {'M': [12264, 73791, 50155], 'F': [17339 - 12264, 99883 - 73791, 69621 - 50155]},
    'ldcat_adult': {'M': [18054, 51099, 10824, 6751],
                 'F': [25774 - 18054, 77069 - 51099, 19275 - 10824, 12584 - 6751]},
    # Shair et al. 2024 (MOE school census 2022), prevalence per 1,000 by age: 5-6, 7-12, 13-17 (18 takes the 13-17 rate)
    'shair': {5: 5.95, 6: 5.95, **{a: 13.13 for a in range(7, 13)}, **{a: 5.01 for a in range(13, 19)}},
    'adult_bands': [(19, 21), (22, 35), (36, 45), (46, 59)],
    # DOSM abridged life table 2025e
    'lt_ages': [0, 1, 5, 10, 15, 20, 25, 30, 35, 40, 45, 50, 55, 60, 65, 70, 75, 80],
    'lx': {'M': [100000, 99280, 99153, 99061, 98909, 98480, 98041, 97558, 96890, 95890, 94424, 92041, 88433, 82850, 75719, 66482, 55190, 41157],
           'F': [100000, 99377, 99262, 99192, 99087, 98936, 98745, 98488, 98127, 97600, 96789, 95451, 93363, 90063, 85386, 78816, 69437, 56382]},
    'm80': {'M': 0.1588, 'F': 0.13795},
    'L0': {'M': 99325, 'F': 99419},
    'band_lo': [0, 15, 25, 35, 45, 55, 65],
    'util_lo': [0, 25, 35, 45, 55, 65],
    'util': [0.938, 0.935, 0.914, 0.927, 0.901, 0.868],
    'mab_births': [2435, 45828, 52124, 4640], 'mab_share': [x/105027 for x in [2435, 45828, 52124, 4640]],   # DOSM Q4 2024 births by mother's age group
    'mab_age': [18, 25, 35, 42],
    'births2025': 396175, 'male_birth_share': 0.516,
}
_k = DATA['aut_total'] / DATA['ldcat_total']
DATA['ld2025'] = {s_: [x * _k for x in DATA['ldcat2025'][s_]] for s_ in 'MF'}
DATA['ld_adult'] = {s_: [x * _k for x in DATA['ldcat_adult'][s_]] for s_ in 'MF'}


def lfs_er():
    er = {}
    ur = [sum(q[i] for q in LFS['ur']) / 4 / 100 for i in range(5)]
    for s in 'MF':
        lf = [sum(q[i] for q in LFS['lfpr_' + s]) / 4 / 100 for i in range(5)]
        er[s] = [0] + [lf[i] * (1 - ur[i]) for i in range(5)] + [0]
    return er, ur

BASE = {
    'p_emp_mothers': 166 / 297,   # Hamis 2026
    'L_father': 0.0, 'A': 0.10, 'P': 0.20,
    'primary_female': 0.747,      # Hamis 2026: main caregivers 74.7% female
    'sec_effect': 0.5,            # secondary caregiver bears this fraction of the measured effect
    'mother_AP_factor': None, 'father_AP_factor': None,   # None = primary-caregiver allocation
    'mother_U_factor': None, 'father_U_factor': None,
    'additive_PI': False, 'mild_share': 0.0, 'mild_A': 0.06, 'mild_P': 0.12, 'mild_L_factor': 0.5,
    'valuation': 'gdp', 'wage_monthly': 2940, 'wage_year': 2024, 'wage_uprate': 0.015,
    'util_ratio': 0.77 / 0.92,   # Arora 2020: ASD subgroup EQ-5D-5L 0.77 (95% CI 0.74-0.79) vs norm 0.92
    'va_emp': 102672, 'va_hour': 44.5, 'fte_hours': 2340, 'prices': 'current', 'comp_norm': None, 'deflator2025': 2025.4 / 1737.0, 'infl2026': 0.015, 'va_growth': 0.0,
    'disc': 0.03, 'horizon': 30, 'mab_shift': 0.0, 'father_gap': 3.0, 'ppc': 2.0,
    'births_growth': 0.0, 'reg_g0': 0.0, 'reg_taper': 10, 'lifelong': False, 'cohort_scale': 1.0, 'prev_based': False,
    'L_mother_override': None,
    'ap_attrib': 'caregiving',  # 'caregiving' = WPAI items ask about the child's condition (already attributable); 'allcause' = own-health WPAI, norm subtracted
    # Household structure. Scenario only; base case keeps one mother + one father per child.
    'hh_based': False,
    'children_per_hh': 1.10,   # expected registered autistic children per affected household
    'sp_share': 0.07,          # share of affected households headed by a single parent
    'sp_mother_share': 0.90,   # of single-parent households, share headed by the mother
}

def lx_at(x, s):
    a, l = DATA['lt_ages'], DATA['lx'][s]
    if x >= 80:
        return l[-1] * math.exp(-DATA['m80'][s] * (x - 80))
    i = max(j for j in range(len(a)) if a[j] <= x)
    return l[i] * (l[i + 1] / l[i]) ** ((x - a[i]) / (a[i + 1] - a[i]))

def band(x, lo):
    return max(j for j in range(len(lo)) if lo[j] <= x)


# Baek et al. 2026 (Soc Sci Med 411:118847), Table 3: paid-work productivity index among employed people,
# by sex and five-year age group (15-19 ... 70+). Used for the lower-bound comparator.
BAEK_AGE = {'F': dict(zip(range(15, 75, 5), [0.827, 0.818, 0.811, 0.813, 0.813, 0.812, 0.814, 0.813, 0.814, 0.813, 0.810, 0.818])),
            'M': dict(zip(range(15, 75, 5), [0.856, 0.850, 0.845, 0.845, 0.846, 0.848, 0.845, 0.846, 0.847, 0.845, 0.851, 0.853]))}

def _norm(CN, ps, age):
    v = CN[ps]
    if isinstance(v, dict):
        lo = min(max(int(age)//5*5, 15), 70)
        return v[lo]
    return v

def run(p=None, detail=False):
    p = {**BASE, **(p or {})}
    er, ur = lfs_er()
    L_m = p['L_mother_override'] if p['L_mother_override'] is not None else 1 - p['p_emp_mothers'] / er['F'][3]
    Lsex = {'M': p['L_father'], 'F': L_m}           # parent sex: F = mother
    pf = p['primary_female']
    sf = p['sec_effect']
    wF, wM = pf + (1 - pf) * sf, (1 - pf) + pf * sf   # P(primary) x full + P(secondary) x s x full
    AP = {'F': wF if p['mother_AP_factor'] is None else p['mother_AP_factor'],
          'M': wM if p['father_AP_factor'] is None else p['father_AP_factor']}
    UF = {'F': wF if p['mother_U_factor'] is None else p['mother_U_factor'],
          'M': wM if p['father_U_factor'] is None else p['father_U_factor']}
    CN = p['comp_norm'] or {'F': 1.0, 'M': 1.0}
    def pmult(L, A, P_):
        return (1 - L) * (1 - A - P_) if p['additive_PI'] else (1 - L) * (1 - A) * (1 - P_)
    years = list(range(2025, 2056))
    maxage = 59 if p['lifelong'] else 18
    # children population P[s][age][t]
    P = {s: np.zeros((19, len(years))) for s in 'MF'}
    for s in 'MF':
        g = DATA['pop2025'][s]
        for a in range(19):
            P[s][a, 0] = g[a // 5] * 1000 / 5
        for ti in range(1, len(years)):
            births = DATA['births2025'] * (1 + p['births_growth']) ** (years[ti] - 2025)
            share = DATA['male_birth_share'] if s == 'M' else 1 - DATA['male_birth_share']
            P[s][0, ti] = births * share * DATA['L0'][s] / 100000
            for a in range(1, 19):
                P[s][a, ti] = P[s][a - 1, ti - 1] * lx_at(a, s) / lx_at(a - 1, s)
    # registration rates
    bands = [(0, 5), (6, 12), (13, 18)]
    rate = {s: [DATA['ld2025'][s][b] / P[s][lo:hi + 1, 0].sum() for b, (lo, hi) in enumerate(bands)] for s in 'MF'}
    regmult = [1.0]
    for t in years[1:]:
        g = p['reg_g0'] * max(0, 1 - (t - 2026) / p['reg_taper'])
        regmult.append(regmult[-1] * (1 + g))
    N = {s: np.zeros((maxage + 1, len(years))) for s in 'MF'}
    for s in 'MF':
        for a in range(19):
            b = 0 if a <= 5 else (1 if a <= 12 else 2)
            if p['prev_based']:
                N[s][a, :] = P[s][a, :] * DATA['shair'].get(a, 0.0) / 1000 * np.array(regmult)
            else:
                N[s][a, :] = P[s][a, :] * rate[s][b] * np.array(regmult) * p['cohort_scale']
        if p['lifelong']:
            for bi, (lo, hi) in enumerate(DATA['adult_bands']):
                for a in range(lo, hi + 1):
                    N[s][a, 0] = DATA['ld_adult'][s][bi] / (hi - lo + 1) * p['cohort_scale']
            for ti in range(1, len(years)):
                for a in range(19, maxage + 1):
                    N[s][a, ti] = N[s][a - 1, ti - 1] * lx_at(a, s) / lx_at(a - 1, s)
    Ntot = N['M'] + N['F']
    # parent rows
    rows = []
    kph, spw, spm = p['children_per_hh'], p['sp_share'], p['sp_mother_share']
    for ps in ['F', 'M']:
      for grp in ('couple', 'lone'):
        # count of this parent type per registered child
        if not p['hh_based']:
            cm = p['ppc'] / 2 if grp == 'couple' else 0.0
        elif grp == 'couple':
            cm = (1 - spw) / kph
        else:
            cm = spw * (spm if ps == 'F' else 1 - spm) / kph
        if cm == 0.0:
            continue
        for a in range(maxage + 1):
            for k in range(4):
                ab = DATA['mab_age'][k] + p['mab_shift'] + (p['father_gap'] if ps == 'M' else 0)
                age = ab + a
                surv = lx_at(age, ps) / lx_at(ab, ps)
                e = er[ps][band(age, DATA['band_lo'])]
                u = DATA['util'][band(age, DATA['util_lo'])]
                # a lone parent carries the full measured effect, not a share of it
                f = AP[ps] if grp == 'couple' else 1.0
                uf_ = UF[ps] if grp == 'couple' else 1.0
                ms = p['mild_share']
                Lm_ = Lsex[ps] * p['mild_L_factor']
                n = _norm(CN, ps, age)
                def emp_idx(A_, P_):
                    # index of an employed caregiver relative to comparator n
                    if p['comp_norm'] is None or p['ap_attrib'] == 'caregiving':
                        return pmult(0.0, A_ * f, P_ * f)
                    # population-norm comparator: measured WPAI is total impairment, so caregiving-attributable
                    # excess = f x (n - measured caregiver index); caregiver index = n - excess (expressed / n)
                    meas = pmult(0.0, A_, P_)
                    return (n - f * max(n - meas, 0.0)) / n
                e_b, e_m = emp_idx(p['A'], p['P']), emp_idx(p['mild_A'], p['mild_P'])
                mult = (1 - ms) * (1 - Lsex[ps]) * e_b + ms * (1 - Lm_) * e_m
                ch_exit = (1 - ms) * Lsex[ps] + ms * Lm_
                def split(A_, P_, e_):
                    loss = 1 - e_
                    if p['comp_norm'] is None or p['ap_attrib'] == 'caregiving':
                        a_ = A_ * f; return a_, loss - a_
                    sa = A_ / (A_ + P_); return loss * sa, loss * (1 - sa)
                ab_b, pr_b = split(p['A'], p['P'], e_b); ab_m, pr_m = split(p['mild_A'], p['mild_P'], e_m)
                ch_abs = (1 - ms) * (1 - Lsex[ps]) * ab_b + ms * (1 - Lm_) * ab_m
                ch_pres = (1 - ms) * (1 - Lsex[ps]) * pr_b + ms * (1 - Lm_) * pr_m
                rows.append(dict(ps=ps, a=a, k=k, grp=grp, cm=cm, share=DATA['mab_share'][k], age=age, surv=surv, er=e, u=u,
                                 L=Lsex[ps], Af=p['A'] * f, Pf=p['P'] * f, mult=mult, uf=uf_,
                                 ch_exit=ch_exit, ch_abs=ch_abs, ch_pres=ch_pres))
    T = [y for y in years[1:] if y <= 2025 + p['horizon']]
    ti = [years.index(y) for y in T]
    # base = 2025 current prices. Constant-2015 values x GDP deflator 2025 (2,025.4 / 1,737.0)
    dfl = p['deflator2025'] if p['prices'] == 'current' else 1.0
    if p['valuation'] == 'wage':
        va = p['wage_monthly'] * 12 * (1.0 if p['prices'] == 'current' else 1 / p['deflator2025'])
    elif p['valuation'] == 'fte':
        # GDP per equivalent full-time worker: VA per hour worked x full-time hours (45 h x 52 wk)
        va = p['va_hour'] * p['fte_hours'] * dfl
    else:
        va = p['va_emp'] * dfl
    res = {k: np.zeros(len(T)) for k in ['parents_F', 'parents_M', 'paly_comp_F', 'paly_comp_M', 'paly_car_F', 'paly_car_M',
                                          'qaly_comp', 'qaly_car', 'exit', 'abs', 'pres', 'qaly_lost_F', 'qaly_lost_M',
                                          'emp_car_F', 'emp_car_M', 'emp_comp_F', 'emp_comp_M']}
    for r in rows:
        cnt = Ntot[r['a'], ti] * r['share'] * r['surv'] * r['cm']
        res['parents_' + r['ps']] += cnt
        nn = _norm(CN, r['ps'], r['age'])
        res['paly_comp_' + r['ps']] += cnt * r['er'] * nn
        res['paly_car_' + r['ps']] += cnt * r['er'] * r['mult'] * nn
        res['emp_car_' + r['ps']] += cnt * r['er'] * (1 - r['L'])
        res['qaly_comp'] += cnt * r['u']
        res['qaly_car'] += cnt * r['u'] * (1 - (1 - p['util_ratio']) * r['uf'])
        res['qaly_lost_' + r['ps']] += cnt * r['u'] * (1 - p['util_ratio']) * r['uf']
        res['exit'] += cnt * r['er'] * r['ch_exit'] * nn
        res['abs'] += cnt * r['er'] * r['ch_abs'] * nn
        res['pres'] += cnt * r['er'] * r['ch_pres'] * nn
        res['emp_comp_' + r['ps']] += cnt * r['er']
    df = np.array([1 / (1 + p['disc']) ** (y - 2026) for y in T])
    vat = np.array([va * (1 + p['va_growth']) ** (y - 2026) for y in T])
    paly_lost_F = res['paly_comp_F'] - res['paly_car_F']
    paly_lost_M = res['paly_comp_M'] - res['paly_car_M']
    paly_lost = paly_lost_F + paly_lost_M
    qaly_lost = res['qaly_comp'] - res['qaly_car']
    out = dict(
        L_mother=L_m, va_fte=va, va_used=va, years=T,
        paly_lost_undisc=paly_lost.sum(), paly_lost_disc=(paly_lost * df).sum(),
        paly_lost_F_disc=(paly_lost_F * df).sum(), paly_lost_M_disc=(paly_lost_M * df).sum(),
        qaly_lost_undisc=qaly_lost.sum(), qaly_lost_disc=(qaly_lost * df).sum(),
        cost_undisc=(paly_lost * vat).sum(), cost_disc=(paly_lost * vat * df).sum(),
        parent_years=(res['parents_F'] + res['parents_M']).sum(), mothers_years=res['parents_F'].sum(),
        exit_disc=(res['exit'] * df).sum(), abs_disc=(res['abs'] * df).sum(), pres_disc=(res['pres'] * df).sum(),
        ld_2025=Ntot[:19, 0].sum(),
        paly_lost_F_undisc=paly_lost_F.sum(), paly_lost_M_undisc=paly_lost_M.sum(),
        pct_lost_F=paly_lost_F.sum() / res['paly_comp_F'].sum(), pct_lost_M=paly_lost_M.sum() / res['paly_comp_M'].sum(),
        pct_lost_all=paly_lost.sum() / (res['paly_comp_F'] + res['paly_comp_M']).sum(),
        paly_per_parent_year_disc=(paly_lost * df).sum() / ((res['parents_F'] + res['parents_M']) * df).sum(),
        qaly_per_parent_year=qaly_lost.sum() / (res['parents_F'] + res['parents_M']).sum(),
        cost_per_parent_year=(paly_lost * vat).sum() / (res['parents_F'] + res['parents_M']).sum(),
    )
    for sx in 'FM':
        out['qaly_lost_%s_disc' % sx] = (res['qaly_lost_' + sx] * df).sum(); out['qaly_lost_%s_undisc' % sx] = res['qaly_lost_' + sx].sum()
        out['cost_%s_disc' % sx] = ((res['paly_comp_' + sx] - res['paly_car_' + sx]) * vat * df).sum()
        out['cost_%s_undisc' % sx] = ((res['paly_comp_' + sx] - res['paly_car_' + sx]) * vat).sum()
        out['py_%s' % sx] = res['parents_' + sx].sum()
    # Productivity index (Ademi et al. 2021). Comparator index = 1.
    #  pi_emp_*  : among employed parents, absenteeism and presenteeism only = (1 - wA)(1 - wP)
    #  pi_*      : including labour force exit, population-weighted = caregiver PALYs / comparator PALYs
    #              (pi_emp uses base-severity inputs; pi_* and pi_overall reflect any severity mix)
    #  pi_overall: population-weighted across both parents = caregiver PALYs / comparator PALYs
    for sx in 'FM':
        wq = AP[sx]
        out['pi_emp_%s' % sx] = pmult(0.0, p['A'] * wq, p['P'] * wq)
        out['pi_emp_lone_%s' % sx] = pmult(0.0, p['A'], p['P'])
        out['pi_%s' % sx] = res['paly_car_' + sx].sum() / res['paly_comp_' + sx].sum()
        # employment reported separately from the productivity index
        out['emp_rel_%s' % sx] = res['emp_car_' + sx].sum() / res['emp_comp_' + sx].sum()
        out['w_%s' % sx] = wq
    out['erw_F'] = res['emp_comp_F'].sum() / res['parents_F'].sum()
    out['pi_overall'] = (res['paly_car_F'] + res['paly_car_M']).sum() / (res['paly_comp_F'] + res['paly_comp_M']).sum()
    out['parents_per_child'] = sum(r['cm'] for r in rows if r['a'] == 0 and r['k'] == 0)
    out['qaly_paly_ratio'] = out['qaly_lost_disc'] / out['paly_lost_disc']
    out['paly_per_parent_year'] = out['paly_lost_undisc'] / out['parent_years']
    if detail:
        out.update(annual=dict(paly_lost=paly_lost, qaly_lost=qaly_lost, df=df, parents=res['parents_F'] + res['parents_M'],
                               paly_comp=res['paly_comp_F'] + res['paly_comp_M'], exit=res['exit'], abs=res['abs'], pres=res['pres']), rows=rows, rate=rate, P=P, N=N, er=er)
    return out

if __name__ == '__main__':
    r = run()
    for k, v in r.items():
        if k != 'years': print(k, round(v, 4) if isinstance(v, float) else v)
