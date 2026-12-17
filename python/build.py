"""Builds the Excel workbook (live formulas) and pastes the analyses from results.json.
Writes output/PALY_ASD_Caregivers_Malaysia_KI.xlsx. Open it in Excel (or recalculate it) to see values.
Run: python analyses.py && python build.py"""
import json, sys
from pathlib import Path
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.comments import Comment
from openpyxl.chart import LineChart, BarChart, Reference, ScatterChart, Series
from engine import DATA, LFS, BASE

(HERE / 'output').mkdir(exist_ok=True)
OUT = HERE / 'output' / 'PALY_ASD_Caregivers_Malaysia_KI.xlsx'
wb = Workbook()
F = 'Arial'
fN = Font(name=F, size=10); fB = Font(name=F, size=10, bold=True)
fIn = Font(name=F, size=10, color='0000FF'); fLink = Font(name=F, size=10, color='008000')
fT = Font(name=F, size=14, bold=True); fH = Font(name=F, size=10, bold=True, color='FFFFFF')
fillH = PatternFill('solid', fgColor='1F3864'); fillKey = PatternFill('solid', fgColor='FFFF00')
fillSub = PatternFill('solid', fgColor='D9E1F2'); fillOut = PatternFill('solid', fgColor='E2EFDA')
thin = Side(style='thin', color='BFBFBF'); box = Border(top=thin, bottom=thin, left=thin, right=thin)
YEARS = list(range(2026, 2056))

def ws_new(name, title, sub=None):
    ws = wb.create_sheet(name)
    ws['A1'] = title; ws['A1'].font = fT
    if sub: ws['A2'] = sub; ws['A2'].font = Font(name=F, size=9, italic=True)
    ws.sheet_view.showGridLines = False
    return ws

def put(ws, ref, v, font=fN, fmt=None, fill=None, comment=None):
    c = ws[ref]; c.value = v; c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if comment: c.comment = Comment(comment, 'Model')
    return c

def header(ws, row, cols, start=1):
    for i, h in enumerate(cols):
        c = ws.cell(row=row, column=start + i, value=h); c.font = fH; c.fill = fillH
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')

wb.remove(wb.active)
# ---------------------------------------------------------------- Cover
cv = ws_new('Cover', 'Health and productivity burden of caregivers of children with autism spectrum disorder (ASD), Malaysia')
# ---------------------------------------------------------------- Inputs
inp = ws_new('Inputs', 'Inputs and assumptions', 'Blue = editable input; black = formula; green = link to another sheet; yellow fill = key assumption')
header(inp, 4, ['Ref', 'Parameter', 'Value', 'Unit', 'Source / note'])
I = {}
def irow(r, key, label, val, unit, src, fmt='0.000', key_assump=False, formula=False, link=False):
    I[key] = f'Inputs!$C${r}'
    put(inp, f'A{r}', key, Font(name=F, size=8, color='808080'))
    put(inp, f'B{r}', label)
    font = fLink if link else (fN if formula else fIn)
    put(inp, f'C{r}', val, font, fmt, fillKey if key_assump else None)
    put(inp, f'D{r}', unit); put(inp, f'E{r}', src, Font(name=F, size=9))
R = 5
rows = [
 ('sec', 'Caregiving effects — labour force participation (LFP)'),
 ('emp_n', 'Mothers of children with ASD employed (n)', 166, 'persons', 'Hamis et al. 2026, Med & Health 21(1):350-366, Table 1 (employed mothers/female caregivers)', '0'),
 ('emp_d', 'Mothers in sample (n)', 297, 'persons', 'Hamis et al. 2026 (n = 297 caregiver households)', '0'),
 ('emp_p', 'Employment proportion, mothers of children with ASD', '=C6/C7', 'proportion', 'Derived', '0.0%', False, True),
 ('er_f3544', 'Comparator employment ratio, women 35–44', '=Data!C64', 'proportion', 'DOSM LFS 2025 (avg of 4 quarters): LFPR × (1 − unemployment rate)', '0.0%', False, True, True),
 ('L_m_calc', 'Relative reduction in mothers\' LFP (derived)', '=1-C8/C9', 'proportion', 'Derived: 1 − employment proportion ÷ comparator. 95% CI 9.5–26.1% (binomial CI on 166/297)', '0.0%', False, True),
 ('L_m_ovr', 'Override for mothers\' LFP reduction (leave blank for derived)', None, 'proportion', 'DSA/scenario lever (e.g. 0.31 = Japan ID mothers scenario)', '0.0%'),
 ('L_m', 'Mothers\' LFP reduction used in model', '=IF(C11="",C10,C11)', 'proportion', 'Used by Parents sheet', '0.0%', True, True),
 ('L_f', 'Relative reduction in fathers\' LFP', 0, 'proportion', 'Base 0 (Hamis 2026 fathers 95.6% employed; China ASD fathers 96.7%; Cidav 2012). Range 0–5%', '0.0%', True),
 ('sec', 'Caregiving effects — absenteeism and presenteeism (employed caregivers)'),
 ('A', 'Absenteeism, primary caregiver (% of work time missed because of the child\'s condition)', '=(C55*C56+C58*C59+C61*C62)/(C55+C58+C61)', 'proportion', 'employed-sample-weighted mean of caregiving-attributable WPAI sources (rows 55–63; items ask about the child\'s condition). DSA 3–10%; PSA beta', '0.0%', True, True),
 ('P', 'Presenteeism, primary caregiver (% impairment while working because of the child\'s condition)', '=(C55*C57+C58*C60+C61*C63)/(C55+C58+C61)', 'proportion', 'employed-sample-weighted mean (rows 55–63). DSA 7–21%; PSA beta', '0.0%', True, True),
 ('pcf', 'Share of primary caregivers who are mothers', 0.747, 'proportion', 'Hamis et al. 2026 (main caregivers 74.7% female, n = 297). Probability that a mother is the primary caregiver; used with the secondary-caregiver effect (rows 40–43). 95% CI 69.8–79.6%', '0.0%', True),
 ('sec', 'Health-related quality of life'),
 ('U', 'Caregiver utility ratio (caregiver ÷ population norm)', '=0.77/0.92', 'ratio', 'Arora et al. 2020 J Intellect Disabil Res: caregivers of children with intellectual disability and autism, EQ-5D-5L 0.77 (95% CI 0.74–0.79) vs age-equivalent norm 0.92. Range 0.80–0.86. All-ID caregivers: 0.80 (ratio 0.87)', '0.000', True),
 ('sec', 'Valuation'),
 ('vah', 'Value added per employment, 2025 (constant 2015 prices, as published)', 102672, 'RM/person', 'DOSM Labour Productivity 2025: VA per employment RM102,672 (2024: RM99,265)', '#,##0'),
 ('hrs', 'Value added per hour worked, 2025 (cross-check only)', 44.5, 'RM/hour', 'DOSM Labour Productivity 2025 (2024: RM42.9); 102,672 ÷ 44.5 ≈ 2,308 hours', '0.0'),
 ('gdpn', 'GDP 2025, current prices', 2025.4, 'RM billion', 'DOSM GDP 2025 (RM2,025.4 bn)', '#,##0.0'),
 ('gdpr', 'GDP 2025, constant 2015 prices', 1737.0, 'RM billion', 'DOSM GDP by State 2025 (RM1,737.0 bn)', '#,##0.0'),
 ('defl', 'Implicit GDP deflator 2025 (2015 = 1)', '=C23/C24', 'index', 'Derived: current ÷ constant GDP. Rebases value added to 2025 current prices', '0.000', False, True),
 ('infl', 'Price change 2025→2026 (context only)', 0.015, 'proportion', 'Not applied; results reported in 2025 ringgit (current prices of 2025)', '0.0%'),
 ('vafte', 'Value of one PALY = value added per employment, 2025 current prices', '=C21*C25', 'RM', 'Human-capital approach (Ademi 2021): DOSM value added per employment 2025 × implicit GDP deflator = RM119,719. Constant 2015 prices (RM102,672) tested as a scenario', '#,##0', True, True),
 ('vag', 'Real growth in value added per FTE', 0.0, 'proportion/yr', 'Base 0 (conservative). Scenario 2%', '0.0%'),
 ('disc', 'Discount rate (costs and outcomes)', 0.03, 'proportion/yr', 'Pharmacoeconomic Guideline for Malaysia 2019 (3%; 0% and 5% in sensitivity)', '0.0%', True),
 ('hor', 'Time horizon', 30, 'years', '2026–2055 base; scenarios 10 and 20', '0'),
 ('sec', 'Population and cohort'),
 ('mab', 'Shift in mothers\' age at birth (added to bin ages)', 0, 'years', 'Base 0 → mean 30.5 y (DOSM Q4 2024 births by mother\'s age group). DSA −2.2 (28.3 = mean at first birth) to +1.0', '0.0'),
 ('gap', 'Fathers\' age gap over mothers', 3, 'years', 'Assumption ⚑ (DOSM does not publish paternal age). Range 2–5', '0.0'),
 ('ppc', 'Parents per child', 2, 'persons', 'One mother + one father (Sansom et al. 2023). Scenario 1.85', '0.00'),
 ('births', 'Live births 2025', 396175, 'births', 'DOSM Vital Statistics 2026 release (2024: 414,918; −4.5%)', '#,##0'),
 ('bg', 'Annual change in live births after 2025', 0.0, 'proportion/yr', 'Base 0 (held at 2025 level). Scenario −2%/yr', '0.0%'),
 ('msh', 'Male share of live births', 0.516, 'proportion', 'DOSM Vital Statistics 2025 (2024 births: 51.6% male)', '0.0%'),
 ('rg0', 'Initial annual growth in registration rate', 0.0, 'proportion/yr', 'Base 0 (constant 2025 rate). Scenario 23.5%/yr (observed Jun 2025–Jun 2026), tapering to zero by 2031', '0.0%'),
 ('rgT', 'Years for registration growth to taper to zero', 10, 'years', 'Scenario only', '0'),
 ('sec', 'Allocation of caregiving effects between parents '),
 ('sf', 'Secondary caregiver\'s effect, as a fraction of the primary caregiver\'s', 0.5, 'proportion', 'Assumption ⚑: primary caregiver bears the full measured effect, secondary a reduced effect. No published estimate; 0 = one effect per child, 1 = both parents full effect (Sansom et al. 2023). DSA 0–1; PSA Beta(2,2) (Uniform(0,1) as sensitivity)', '0.00', True),
 ('wF', 'Effect weight applied to mothers', '=C17+(1-C17)*C41', 'proportion', 'P(mother primary) × 1 + P(mother secondary) × secondary effect', '0.000', False, True),
 ('wM', 'Effect weight applied to fathers', '=(1-C17)+C17*C41', 'proportion', 'P(father primary) × 1 + P(father secondary) × secondary effect', '0.000', False, True),
 ('sec', 'Household structure — scenario levers, computed in the engine only'),
 ('kph', 'Registered autistic children per affected household', 1.10, 'children', 'No Malaysian source. Derived from international sibling recurrence in later-born siblings (Ozonoff et al. 2011: 18.7%; Baby Siblings Research Consortium 2024: 20.2%) allowing for completed family size. Range 1.05–1.20', '0.00'),
 ('spw', 'Share of affected households headed by a single parent', 0.07, 'proportion', 'DOSM Census 2020 does not report single parents. KPWKM-based counts imply ~2.9% (2010 streamlined definition) to ~11.1% (910,091 single mothers ÷ 8.2 m households, 2020) ; single fathers not published. Range 3–13%', '0.0%'),
 ('spm', 'Of single-parent households, share headed by the mother', 0.90, 'proportion', 'Assumption ⚑ (OECD: ~88% of single-parent households are female-headed; Malaysian statistics cover single mothers only)', '0.0%'),
 ('sec', 'Comparator productivity index n — applied to comparator and caregivers alike'),
 ('bsel', 'Bound: 1 = upper bound, n = 1 (base case); 2 = lower bound, n = age-specific population norm; 3 = lower bound with all-ages norm (scenario)', 1, 'switch', 'Set to 2 to reproduce the lower bound (age- and sex-specific norms, Data rows 94–105, applied in Parents column N) or 3 for the all-ages scenario. Inputs are caregiving-attributable, so the norm only sets baseline productivity; nothing is subtracted', '0', True),
 ('nFn', 'Population paid-work productivity norm, women, all ages (C49 = 3)', 0.815, 'index', 'Baek et al. 2026, Soc Sci Med 118847, Table 3 (Australia, HILDA): paid-work index among employed people, actual ÷ typical paid hours. Age-specific values on Data rows 94–105. Scenarios: 0.76 (Finland, weighted paid + unpaid); 0.951 (Canada, presenteeism only)', '0.000'),
 ('nMn', 'Population paid-work productivity norm, men, all ages (C49 = 3)', 0.847, 'index', 'Baek et al. 2026, Table 3', '0.000'),
 ('nF', 'Comparator productivity index, women (1 or all-ages norm; display only)', '=IF(C49=1,1,C50)', 'index', 'The index actually applied, by parent age, is Parents column N', '0.000', False, True),
 ('nM', 'Comparator productivity index, men (1 or all-ages norm; display only)', '=IF(C49=1,1,C51)', 'index', 'The index actually applied, by parent age, is Parents column N', '0.000', False, True),
 ('sec', 'Absenteeism and presenteeism sources: employed parents; WPAI items ask about the child\'s condition'),
 ('y_n', 'Yang et al. 2022 (NF1-PN, WPAI:CG): employed caregivers', 56, 'persons', 'Neurol Ther; caregiving-attributable by design', '0'),
 ('y_A', '   absenteeism', 0.069, 'proportion', 'Mean', '0.0%'),
 ('y_P', '   presenteeism', 0.173, 'proportion', 'Mean', '0.0%'),
 ('m_n', 'Marshall et al. 2026 (JIA parents, WPAI-SHP): employed parents', '=ROUND(0.81*754,0)', 'persons', 'ACR Open Rheumatol 8(10):e90157; 754 parents, 81% employed; GEE 12-month adjusted means; items refer to the child\'s disease', '0', False, True),
 ('m_A', '   absenteeism', 0.06, 'proportion', 'Adjusted mean (SD 4%)', '0.0%'),
 ('m_P', '   presenteeism', 0.14, 'proportion', 'Adjusted mean (SD 6%)', '0.0%'),
 ('s_n', 'Shenoi et al. 2018 (systemic JIA, WPAI:SHP): employed caregivers', 41, 'persons', 'Clin Exp Rheumatol 36:920-8; n = 42 (absenteeism) and 41 (presenteeism); items refer to the child\'s SJIA', '0'),
 ('s_A', '   absenteeism', 0.10, 'proportion', 'Mean (SD 23%)', '0.0%'),
 ('s_P', '   presenteeism', 0.11, 'proportion', 'Mean (SD 22%)', '0.0%'),
]
for row in rows:
    if row[0] == 'sec':
        put(inp, f'B{R}', row[1], fB, fill=fillSub)
        for c in 'ACDE': inp[f'{c}{R}'].fill = fillSub
    else:
        key, label, val, unit, src, fmt = row[:6]
        ka = row[6] if len(row) > 6 else False
        fo = row[7] if len(row) > 7 else False
        li = row[8] if len(row) > 8 else False
        irow(R, key, label, val, unit, src, fmt, ka, fo, li)
    R += 1
inp.column_dimensions['A'].width = 8; inp.column_dimensions['B'].width = 58; inp.column_dimensions['C'].width = 13
inp.column_dimensions['D'].width = 13; inp.column_dimensions['E'].width = 110
assert I['bsel']=='Inputs!$C$49' and I['nF']=='Inputs!$C$52' and I['y_n']=='Inputs!$C$55' and I['s_P']=='Inputs!$C$63', I
assert I['emp_n'] == 'Inputs!$C$6' and I['L_m'] == 'Inputs!$C$12' and I['vafte'] == 'Inputs!$C$27' and I['defl']=='Inputs!$C$25' and I['rgT'] == 'Inputs!$C$39' and I['pcf'] == 'Inputs!$C$17' and I['sf'] == 'Inputs!$C$41' and I['wM'] == 'Inputs!$C$43' and I['spm'] == 'Inputs!$C$47', I
# ---------------------------------------------------------------- Data
d = ws_new('Data', 'Source data (hardcoded from official statistics)', 'All values blue = transcribed source data; formulas black')
header(d, 4, ['Age group', 'Male (\'000)', 'Female (\'000)'])
for i, g in enumerate(['0–4', '5–9', '10–14', '15–19']):
    put(d, f'A{5+i}', g); put(d, f'B{5+i}', DATA['pop2025']['M'][i], fIn, '#,##0.0'); put(d, f'C{5+i}', DATA['pop2025']['F'][i], fIn, '#,##0.0')
put(d, 'E5', 'Source: DOSM population estimates 2025, reproduced in Person with Disability Statistics Malaysia 2025, Table 1.2', Font(name=F, size=9))
header(d, 11, ['Child age band', 'Male', 'Female', 'Total'])
ld_tot = [DATA['ld2025']['M'][i] + DATA['ld2025']['F'][i] for i in range(3)]
for i, b in enumerate(['<6', '6–12', '13–18']):
    r = 12 + i
    put(d, f'A{r}', b); put(d, f'B{r}', DATA['ld2025']['M'][i], fIn, '#,##0'); put(d, f'C{r}', f'=D{r}-B{r}', fN, '#,##0'); put(d, f'D{r}', ld_tot[i], fIn, '#,##0')
put(d, 'E12', 'Registered autism 0–18, 2025, derived: JKM autism total 83,585 (Dec 2025) × learning-disability category count ÷ 326,387 (JKM Statistical Report 2025, Table 9.6, Active). JKM does not publish autism by age. Female = total − male', Font(name=F, size=9))
put(d, 'A15', 'Total 0–18'); put(d, 'D15', '=SUM(D12:D14)', fB, '#,##0')
header(d, 17, ['Age x', 'lx Male', 'lx Female'])
for i, a in enumerate(DATA['lt_ages']):
    r = 18 + i
    put(d, f'A{r}', a, fIn, '0'); put(d, f'B{r}', DATA['lx']['M'][i], fIn, '#,##0'); put(d, f'C{r}', DATA['lx']['F'][i], fIn, '#,##0')
put(d, 'A36', 'm(80+)'); put(d, 'B36', DATA['m80']['M'], fIn, '0.00000'); put(d, 'C36', DATA['m80']['F'], fIn, '0.00000')
put(d, 'A37', 'L0 (1L0)'); put(d, 'B37', DATA['L0']['M'], fIn, '#,##0'); put(d, 'C37', DATA['L0']['F'], fIn, '#,##0')
put(d, 'E18', 'DOSM Abridged Life Tables, Malaysia 2025e (Table 2.3). Single-year values interpolated geometrically within bands; 80+ uses constant m(80+)', Font(name=F, size=9))
bands = ['15–24', '25–34', '35–44', '45–54', '55–64']
def qtab(r0, title, qs):
    put(d, f'A{r0-1}', title, fB)
    header(d, r0, ['Quarter'] + bands)
    for i, q in enumerate(qs):
        put(d, f'A{r0+1+i}', ['Q1', 'Q2', 'Q3', 'Q4'][i] + ' 2025')
        for j in range(5): put(d, f'{CL(2+j)}{r0+1+i}', q[j] / 100, fIn, '0.0%')
    put(d, f'A{r0+5}', 'Average 2025', fB)
    for j in range(5): put(d, f'{CL(2+j)}{r0+5}', f'=AVERAGE({CL(2+j)}{r0+1}:{CL(2+j)}{r0+4})', fB, '0.0%')
qtab(40, 'LFPR, male (DOSM LFS, JAD 2)', LFS['lfpr_M'])      # rows 40-45
qtab(48, 'LFPR, female (DOSM LFS, JAD 2)', LFS['lfpr_F'])    # rows 48-53
qtab(56, 'Unemployment rate, both sexes (DOSM LFS, JAD 16)', LFS['ur'])  # rows 56-61
# ER table rows 63-69  (A lo, B male, C female)
put(d, 'A62', 'Employment ratio = LFPR × (1 − UR) by age band (lower bound)', fB)
header(d, 63, ['Age from', 'ER male', 'ER female'])
# NOTE: header at 63 -> data rows 64..70
lo = DATA['band_lo']
for i, a in enumerate(lo):
    r = 64 + i
    put(d, f'A{r}', a, fIn, '0')
    if 1 <= i <= 5:
        col = CL(1 + i)
        put(d, f'B{r}', f'={col}45*(1-{col}61)', fN, '0.0%'); put(d, f'C{r}', f'={col}53*(1-{col}61)', fN, '0.0%')
    else:
        put(d, f'B{r}', 0, fIn, '0.0%'); put(d, f'C{r}', 0, fIn, '0.0%')
# util rows 73-78
put(d, 'A72', 'EQ-5D-5L population norms by age (Vasan Thakumar et al. 2026, Qual Life Res 35:122, Table 2)', fB)
header(d, 73, ['Age from', 'Utility'])
for i, a in enumerate(DATA['util_lo']):
    put(d, f'A{74+i}', a, fIn, '0'); put(d, f'B{74+i}', DATA['util'][i], fIn, '0.000')
put(d, 'C74', 'Age <25 uses the 18–24 norm', Font(name=F, size=9))
# maternal age bins rows 82-85
put(d, 'A81', 'Mother\'s age at birth (DOSM Demographic Statistics Q4 2024, births by mother\'s age group, n = 105,027)', fB)
header(d, 82, ['Group', 'Share', 'Representative age'])
for i, (g, s, a) in enumerate(zip(['<20', '20–29', '30–39', '40+'], DATA['mab_births'], DATA['mab_age'])):
    put(d, f'A{83+i}', g); put(d, f'D{83+i}', s, fIn, '#,##0'); put(d, f'B{83+i}', f'=D{83+i}/SUM($D$83:$D$86)', fN, '0.0%'); put(d, f'C{83+i}', a, fIn, '0.0')
put(d, 'D82', 'Births (n)', fH, fill=fillH)
put(d, 'A87', 'Mean'); put(d, 'B87', '=SUM(B83:B86)', fN, '0.0%'); put(d, 'C87', '=SUMPRODUCT(B83:B86,C83:C86)', fN, '0.00')
put(d, 'A89', 'Reference: JKM learning-disability category 0–18, 2023 (context only)'); put(d, 'D89', 134478, fIn, '#,##0')
put(d, 'A90', 'Implied annual growth 2023–2025'); put(d, 'D90', '=(D15/D89)^(1/2)-1', fN, '0.0%')
put(d, 'A92', 'Paid-work productivity index among employed people, by age (Baek et al. 2026, Soc Sci Med 411:118847, Table 3; lower-bound comparator)', fB)
header(d, 93, ['Age from', 'Men', 'Women'])
from engine import BAEK_AGE
for i, a in enumerate(range(15, 75, 5)):
    put(d, f'A{94+i}', a, fIn, '0'); put(d, f'B{94+i}', BAEK_AGE['M'][a], fIn, '0.000'); put(d, f'C{94+i}', BAEK_AGE['F'][a], fIn, '0.000')
put(d, 'D94', 'Row for 70 covers 70+', Font(name=F, size=9))
d.column_dimensions['A'].width = 30
for c in 'BCDEF': d.column_dimensions[c].width = 12
# fix Inputs link to ER women 35-44 (row 67 = band 35)
inp['C9'] = '=Data!C67'; inp['C9'].font = fLink; inp['C9'].number_format = '0.0%'

# lx formula generator
def LX(x, sex):
    c = 'B' if sex == 'M' else 'C'
    rng = f'Data!${c}$18:${c}$35'; ag = 'Data!$A$18:$A$35'
    m = f'MATCH({x},{ag},1)'
    return (f'IF({x}>=80,Data!${c}$35*EXP(-Data!${c}$36*({x}-80)),'
            f'INDEX({rng},{m})*(INDEX({rng},{m}+1)/INDEX({rng},{m}))^(({x}-INDEX({ag},{m}))/(INDEX({ag},{m}+1)-INDEX({ag},{m}))))')
# ---------------------------------------------------------------- LifeTable (children)
lt = ws_new('LifeTable', 'Single-year survival for children (from abridged life table)')
header(lt, 4, ['Age', 'lx Male', 'lx Female', 'p(x→x+1) Male', 'p(x→x+1) Female'])
for a in range(0, 21):
    r = 5 + a
    put(lt, f'A{r}', a, fN, '0')
    put(lt, f'B{r}', '=' + LX(f'A{r}', 'M'), fN, '#,##0.0'); put(lt, f'C{r}', '=' + LX(f'A{r}', 'F'), fN, '#,##0.0')
    if a < 20:
        put(lt, f'D{r}', f'=B{r+1}/B{r}', fN, '0.00000'); put(lt, f'E{r}', f'=C{r+1}/C{r}', fN, '0.00000')
# ---------------------------------------------------------------- Children
ch = ws_new('Children', 'Child population projection by single year of age and sex (cohort ageing)',
            '2025 = DOSM 5-year groups split evenly; each later year: age 0 = births × sex share × L0/l0; age a = previous year age a−1 × survival')
yrs_all = list(range(2025, 2056))
header(ch, 4, ['Sex', 'Age'] + [str(y) for y in yrs_all])
for j, y in enumerate(yrs_all): ch.cell(row=4, column=3 + j).value = y; ch.cell(row=4, column=3 + j).number_format = '0'
for si, s in enumerate('MF'):
    r0 = 5 if s == 'M' else 26
    for a in range(19):
        r = r0 + a
        put(ch, f'A{r}', 'Male' if s == 'M' else 'Female'); put(ch, f'B{r}', a, fN, '0')
        pc = 'B' if s == 'M' else 'C'
        put(ch, f'C{r}', f'=INDEX(Data!${pc}$5:${pc}$8,INT($B{r}/5)+1)*1000/5', fN, '#,##0')
        for j in range(1, len(yrs_all)):
            col = CL(3 + j); prev = CL(2 + j)
            if a == 0:
                sh = I['msh'] if s == 'M' else f'(1-{I["msh"]})'
                L0 = 'Data!$B$37' if s == 'M' else 'Data!$C$37'
                f = f'={I["births"]}*(1+{I["bg"]})^({col}$4-2025)*{sh}*{L0}/100000'
            else:
                pcol = 'D' if s == 'M' else 'E'
                f = f'={prev}{r-1}*LifeTable!${pcol}${5+a-1}'
            put(ch, f'{col}{r}', f, fN, '#,##0')
    put(ch, f'A{r0+19}', 'Total 0–18', fB)
    for j in range(len(yrs_all)):
        col = CL(3 + j); put(ch, f'{col}{r0+19}', f'=SUM({col}{r0}:{col}{r0+18})', fB, '#,##0')
ch.freeze_panes = 'C5'
# ---------------------------------------------------------------- LD_Children
ld = ws_new('LD_Children', 'Children registered with autism (JKM), projected',
            'Registration rate (2025) = JKM count ÷ projected 2025 population in the age band; held constant unless registration growth is set on Inputs')
header(ld, 4, ['Band', 'Age from', 'Age to', 'Rate male', 'Rate female'])
for i, (b, lo_, hi_) in enumerate([('<6', 0, 5), ('6–12', 6, 12), ('13–18', 13, 18)]):
    r = 5 + i
    put(ld, f'A{r}', b); put(ld, f'B{r}', lo_, fN, '0'); put(ld, f'C{r}', hi_, fN, '0')
    put(ld, f'D{r}', f'=Data!B{12+i}/SUM(Children!C{5+lo_}:C{5+hi_})', fN, '0.00000')
    put(ld, f'E{r}', f'=Data!C{12+i}/SUM(Children!C{26+lo_}:C{26+hi_})', fN, '0.00000')
put(ld, 'A9', 'Registration multiplier', fB)
header(ld, 10, ['', ''] + [str(y) for y in yrs_all])
for j, y in enumerate(yrs_all): ld.cell(row=10, column=3 + j).value = y; ld.cell(row=10, column=3 + j).number_format = '0'
put(ld, 'C11', 1, fN, '0.000')
for j in range(1, len(yrs_all)):
    col = CL(3 + j); prev = CL(2 + j)
    put(ld, f'{col}11', f'={prev}11*(1+{I["rg0"]}*MAX(0,1-({col}$10-2026)/{I["rgT"]}))', fN, '0.000')
header(ld, 13, ['Sex', 'Age'] + [str(y) for y in yrs_all])
for j, y in enumerate(yrs_all): ld.cell(row=13, column=3 + j).value = y; ld.cell(row=13, column=3 + j).number_format = '0'
for s in 'MF':
    r0 = 14 if s == 'M' else 35; c0 = 5 if s == 'M' else 26; rc = 'D' if s == 'M' else 'E'
    for a in range(19):
        r = r0 + a; bi = 0 if a <= 5 else (1 if a <= 12 else 2)
        put(ld, f'A{r}', 'Male' if s == 'M' else 'Female'); put(ld, f'B{r}', a, fN, '0')
        for j in range(len(yrs_all)):
            col = CL(3 + j)
            put(ld, f'{col}{r}', f'=Children!{col}{c0+a}*${rc}${5+bi}*{col}$11', fN, '#,##0')
    put(ld, f'A{r0+19}', 'Total', fB)
    for j in range(len(yrs_all)):
        col = CL(3 + j); put(ld, f'{col}{r0+19}', f'=SUM({col}{r0}:{col}{r0+18})', fB, '#,##0')
put(ld, 'A56', 'Total both sexes', fB)
for j in range(len(yrs_all)):
    col = CL(3 + j); put(ld, f'{col}56', f'={col}33+{col}54', fB, '#,##0')
ld.freeze_panes = 'C14'
# ---------------------------------------------------------------- Parents
pa = ws_new('Parents', 'Parents of registered children: counts and per-person outcome weights',
            'One row per parent sex × child age × mother\'s-age-at-birth group. Count = (male + female autistic children of that age) × group share × parent survival since the birth × parents-per-child/2')
cols = ['Parent', 'Child age', 'Age-at-birth group', 'Group share', 'Parent age at birth', 'Parent age now', 'Survival since birth',
        'Comparator employment ratio', 'Utility norm', 'LFP reduction', 'Absenteeism', 'Presenteeism', 'Caregiver productivity multiplier', 'Comparator productivity index n']
header(pa, 4, cols + [str(y) for y in YEARS])
for j, y in enumerate(YEARS): pa.cell(row=4, column=15 + j).value = y; pa.cell(row=4, column=15 + j).number_format = '0'
r = 5
for ps in ['Mother', 'Father']:
    sx = 'F' if ps == 'Mother' else 'M'
    for a in range(19):
        for k in range(4):
            put(pa, f'A{r}', ps); put(pa, f'B{r}', a, fN, '0'); put(pa, f'C{r}', k + 1, fN, '0')
            put(pa, f'D{r}', f'=Data!$B${83+k}', fLink, '0.0%')
            ab = f'=Data!$C${83+k}+{I["mab"]}' + (f'+{I["gap"]}' if ps == 'Father' else '')
            put(pa, f'E{r}', ab, fN, '0.0'); put(pa, f'F{r}', f'=E{r}+B{r}', fN, '0.0')
            put(pa, f'G{r}', f'=({LX(f"F{r}", sx)})/({LX(f"E{r}", sx)})', fN, '0.0000')
            ec = 'C' if sx == 'F' else 'B'
            put(pa, f'H{r}', f'=INDEX(Data!${ec}$64:${ec}$70,MATCH(F{r},Data!$A$64:$A$70,1))', fN, '0.0%')
            put(pa, f'I{r}', f'=INDEX(Data!$B$74:$B$79,MATCH(F{r},Data!$A$74:$A$79,1))', fN, '0.000')
            put(pa, f'J{r}', f'={I["L_m"]}' if ps == 'Mother' else f'={I["L_f"]}', fLink, '0.0%')
            fac = f'*{I["wF"]}' if ps == 'Mother' else f'*{I["wM"]}'
            put(pa, f'K{r}', f'={I["A"]}{fac}', fLink, '0.0%'); put(pa, f'L{r}', f'={I["P"]}{fac}', fLink, '0.0%')
            put(pa, f'M{r}', f'=(1-J{r})*(1-K{r})*(1-L{r})', fN, '0.000')
            nc = 'C' if sx == 'F' else 'B'; nn = I['nFn'] if sx == 'F' else I['nMn']
            put(pa, f'N{r}', f'=IF({I["bsel"]}=1,1,IF({I["bsel"]}=3,{nn},INDEX(Data!${nc}$94:${nc}$105,MATCH(F{r},Data!$A$94:$A$105,1))))', fN, '0.000')
            for j, y in enumerate(YEARS):
                col = CL(15 + j); lc = CL(4 + j)  # LD column for year y (C=2025 -> D=2026)
                put(pa, f'{col}{r}', f'=(INDEX(LD_Children!{lc}$14:{lc}$32,$B{r}+1)+INDEX(LD_Children!{lc}$35:{lc}$53,$B{r}+1))*$D{r}*$G{r}*{I["ppc"]}/2', fN, '#,##0')
            r += 1
PL = r - 1  # last parent row (156)
assert PL == 156
pa.freeze_panes = 'O5'
for c in range(1, 15): pa.column_dimensions[CL(c)].width = 11
# ---------------------------------------------------------------- Results_Annual
ra = ws_new('Results_Annual', 'Annual results (2026–2055)', 'Burden = comparator (same parents without caregiving) − caregivers')
header(ra, 4, ['Item', 'Unit'] + [str(y) for y in YEARS])
for j, y in enumerate(YEARS): ra.cell(row=4, column=3 + j).value = y; ra.cell(row=4, column=3 + j).number_format = '0'
def rng(col): return f'Parents!{col}$5:{col}${PL}'
A_ = f'Parents!$A$5:$A${PL}'; Hc = f'Parents!$H$5:$H${PL}'; Ic = f'Parents!$I$5:$I${PL}'; Jc = f'Parents!$J$5:$J${PL}'
Kc = f'Parents!$K$5:$K${PL}'; Lc = f'Parents!$L$5:$L${PL}'; Mc = f'Parents!$M$5:$M${PL}'
Nc = f'Parents!$N$5:$N${PL}'; NF = Nc
spec = [
 (5, 'Within time horizon (1/0)', 'flag', lambda c, pc: f'=IF({c}$4<=2025+{I["hor"]},1,0)', '0'),
 (6, 'Discount factor', 'factor', lambda c, pc: f'=1/(1+{I["disc"]})^({c}$4-2026)', '0.0000'),
 (7, 'Value of one PALY (value added per employed person)', 'RM', lambda c, pc: f'={I["vafte"]}*(1+{I["vag"]})^({c}$4-2026)', '#,##0'),
 (9, 'Mothers', 'persons', lambda c, pc: f'=SUMIF({A_},"Mother",{rng(pc)})', '#,##0'),
 (10, 'Fathers', 'persons', lambda c, pc: f'=SUMIF({A_},"Father",{rng(pc)})', '#,##0'),
 (11, 'Total parents (person-years)', 'persons', lambda c, pc: f'={c}9+{c}10', '#,##0'),
 (13, 'PALYs, comparator — mothers', 'PALY', lambda c, pc: f'=SUMPRODUCT(({A_}="Mother")*{rng(pc)}*{Hc}*{Nc})', '#,##0'),
 (14, 'PALYs, comparator — fathers', 'PALY', lambda c, pc: f'=SUMPRODUCT(({A_}="Father")*{rng(pc)}*{Hc}*{Nc})', '#,##0'),
 (15, 'PALYs, caregivers — mothers', 'PALY', lambda c, pc: f'=SUMPRODUCT(({A_}="Mother")*{rng(pc)}*{Hc}*{Mc}*{Nc})', '#,##0'),
 (16, 'PALYs, caregivers — fathers', 'PALY', lambda c, pc: f'=SUMPRODUCT(({A_}="Father")*{rng(pc)}*{Hc}*{Mc}*{Nc})', '#,##0'),
 (17, 'PALYs lost — mothers', 'PALY', lambda c, pc: f'={c}13-{c}15', '#,##0'),
 (18, 'PALYs lost — fathers', 'PALY', lambda c, pc: f'={c}14-{c}16', '#,##0'),
 (19, 'PALYs lost — total', 'PALY', lambda c, pc: f'={c}17+{c}18', '#,##0'),
 (21, 'QALYs, comparator', 'QALY', lambda c, pc: f'=SUMPRODUCT({rng(pc)},{Ic})', '#,##0'),
 (22, 'QALYs, caregivers', 'QALY', lambda c, pc: f'={c}21-(1-{I["U"]})*({I["wF"]}*SUMPRODUCT(({A_}="Mother")*{rng(pc)}*{Ic})+{I["wM"]}*SUMPRODUCT(({A_}="Father")*{rng(pc)}*{Ic}))', '#,##0'),
 (23, 'QALYs lost', 'QALY', lambda c, pc: f'={c}21-{c}22', '#,##0'),
 (25, 'PALYs lost from leaving the labour force', 'PALY', lambda c, pc: f'=SUMPRODUCT({rng(pc)}*{Hc}*{Jc}*{NF})', '#,##0'),
 (26, 'PALYs lost from absenteeism', 'PALY', lambda c, pc: f'=SUMPRODUCT({rng(pc)}*{Hc}*(1-{Jc})*{Kc}*{NF})', '#,##0'),
 (27, 'PALYs lost from presenteeism', 'PALY', lambda c, pc: f'=SUMPRODUCT({rng(pc)}*{Hc}*(1-{Jc})*(1-{Kc})*{Lc}*{NF})', '#,##0'),
 (29, 'Cost of PALYs lost (undiscounted)', 'RM', lambda c, pc: f'={c}19*{c}7', '#,##0'),
 (31, 'PALYs lost — total (discounted)', 'PALY', lambda c, pc: f'={c}19*{c}6', '#,##0'),
 (32, 'PALYs lost — mothers (discounted)', 'PALY', lambda c, pc: f'={c}17*{c}6', '#,##0'),
 (33, 'PALYs lost — fathers (discounted)', 'PALY', lambda c, pc: f'={c}18*{c}6', '#,##0'),
 (34, 'QALYs lost (discounted)', 'QALY', lambda c, pc: f'={c}23*{c}6', '#,##0'),
 (35, 'Cost of PALYs lost (discounted)', 'RM', lambda c, pc: f'={c}29*{c}6', '#,##0'),
 (36, 'Leaving labour force (discounted)', 'PALY', lambda c, pc: f'={c}25*{c}6', '#,##0'),
 (37, 'Absenteeism (discounted)', 'PALY', lambda c, pc: f'={c}26*{c}6', '#,##0'),
 (38, 'Presenteeism (discounted)', 'PALY', lambda c, pc: f'={c}27*{c}6', '#,##0'),
]
for rr, label, unit, fn, fmt in spec:
    put(ra, f'A{rr}', label, fB if rr in (19, 23, 29, 31, 34, 35) else fN); put(ra, f'B{rr}', unit)
    for j in range(len(YEARS)):
        c = CL(3 + j); pc = CL(15 + j)
        put(ra, f'{c}{rr}', fn(c, pc), fN, fmt)
ra.column_dimensions['A'].width = 42; ra.column_dimensions['B'].width = 9
for j in range(len(YEARS)): ra.column_dimensions[CL(3 + j)].width = 12
ra.freeze_panes = 'C5'
# ---------------------------------------------------------------- Results
rs = ws_new('Results', 'Base-case results', 'Totals over the time horizon set on Inputs; discounting at the Inputs rate from 2026')
def tot(row): return f'SUMPRODUCT(Results_Annual!$C${row}:$AF${row},Results_Annual!$C$5:$AF$5)'
header(rs, 4, ['Outcome', 'Undiscounted', 'Discounted', 'Unit'])
out_rows = [
 ('PALYs lost — total', tot(19), tot(31), 'PALY'),
 ('   mothers', tot(17), tot(32), 'PALY'),
 ('   fathers', tot(18), tot(33), 'PALY'),
 ('QALYs lost', tot(23), tot(34), 'QALY'),
 ('Cost of PALYs lost', tot(29), tot(35), 'RM'),
 ('Cost of PALYs lost', f'{tot(29)}/1000000000', f'{tot(35)}/1000000000', 'RM billion'),
 ('Parent person-years in model', tot(11), None, 'person-years'),
 ('Average annual PALYs lost', f'B5/{I["hor"]}', f'C5/{I["hor"]}', 'PALY/year'),
 ('Average annual cost', f'B9/{I["hor"]}', f'C9/{I["hor"]}', 'RM/year'),
 ('PALYs lost per parent-year', 'B5/B11', None, 'PALY'),
 ('QALYs lost per parent-year', 'B8/B11', None, 'QALY'),
 ('Cost per parent-year', 'B9/B11', None, 'RM'),
]
for i, (lab, u, dsc, unit) in enumerate(out_rows):
    r = 5 + i
    fmt = '#,##0.00' if 'RM billion' in unit else ('0.000' if 'per parent-year' in lab and unit != 'RM' else '#,##0')
    put(rs, f'A{r}', lab, fB if not lab.startswith('   ') else fN)
    put(rs, f'B{r}', '=' + u, fN, fmt, fillOut); put(rs, f'C{r}', ('=' + dsc) if dsc else None, fN, fmt, fillOut if dsc else None); put(rs, f'D{r}', unit)
put(rs, 'A19', 'Where the PALY loss comes from (discounted)', fB)
header(rs, 20, ['Channel', 'PALYs lost', 'Share', ''])
for i, (lab, row) in enumerate([('Leaving the labour force', 36), ('Absenteeism', 37), ('Presenteeism', 38)]):
    r = 21 + i
    put(rs, f'A{r}', lab); put(rs, f'B{r}', '=' + tot(row), fN, '#,##0'); put(rs, f'C{r}', f'=B{r}/SUM($B$21:$B$23)', fN, '0.0%')
put(rs, 'A24', 'Total (check = PALYs lost discounted)', fB); put(rs, 'B24', '=SUM(B21:B23)', fB, '#,##0')
put(rs, 'A26', 'Illustrative per-parent loss over a full caregiving period (child aged 0–18, registered from birth, undiscounted)', fB)
header(rs, 27, ['Parent', 'PALYs lost', 'Value (RM)', 'QALYs lost'])
for i, ps in enumerate(['Mother', 'Father']):
    r = 28 + i
    put(rs, f'A{r}', ps)
    put(rs, f'B{r}', f'=SUMPRODUCT((Parents!$A$5:$A${PL}="{ps}")*Parents!$D$5:$D${PL}*Parents!$G$5:$G${PL}*Parents!$H$5:$H${PL}*(1-Parents!$M$5:$M${PL})*Parents!$N$5:$N${PL})', fN, '0.00')
    put(rs, f'C{r}', f'=B{r}*{I["vafte"]}', fN, '#,##0')
    put(rs, f'D{r}', f'=SUMPRODUCT((Parents!$A$5:$A${PL}="{ps}")*Parents!$D$5:$D${PL}*Parents!$G$5:$G${PL}*Parents!$I$5:$I${PL})*(1-{I["U"]})*' + (I["wF"] if ps == 'Mother' else I["wM"]), fN, '0.00')
put(rs, 'A31', 'Key inputs echoed', fB)
for i, (lab, key, fmt) in enumerate([('Mothers\' LFP reduction', 'L_m', '0.0%'), ('Absenteeism', 'A', '0.0%'), ('Presenteeism', 'P', '0.0%'),
                                     ('Caregiver utility ratio', 'U', '0.000'), ('Secondary caregiver effect', 'sf', '0.00'), ('Value of one PALY (2025 current prices)', 'vafte', '#,##0'), ('Discount rate', 'disc', '0.0%'), ('Time horizon (years)', 'hor', '0')]):
    put(rs, f'A{32+i}', lab); put(rs, f'B{32+i}', '=' + I[key], fLink, fmt)
put(rs, 'A41', 'Employment, productivity index and comparison metrics (comparable with Sansom et al. 2023, Das 2026, Alemu 2026)', fB)
header(rs, 42, ['Metric', 'Value', 'Comparator range', ''])
cvm = [
 ('% of comparator PALYs lost — mothers', f'={tot(17)}/{tot(13)}', '0.0%', 'Sansom (n = 1, s = 1, 10 y, 5%): 53.1%; this model on that basis 33.9% (Scenarios)'),
 ('% of comparator PALYs lost — fathers', f'={tot(18)}/{tot(14)}', '0.0%', 'Sansom: 25.2%; this model on that basis 19.5%'),
 ('% of comparator PALYs lost — all parents', f'={tot(19)}/({tot(13)}+{tot(14)})', '0.0%', 'Sansom: 38.4%; this model on that basis 25.5%'),
 ('PALYs lost per parent-year (undiscounted)', '=B14', '0.000', 'Not compared numerically: other studies differ in horizon and discounting'),
 ('Employment relative to comparator — mothers', f'=1-{I["L_m"]}', '0.000', 'Reported separately from the productivity index'),
 ('Employment relative to comparator — fathers', f'=1-{I["L_f"]}', '0.000', ''),
 ('Productivity index — employed mothers (A and P only)', f'=(1-{I["A"]}*{I["wF"]})*(1-{I["P"]}*{I["wF"]})', '0.000', 'Relative to the comparator index'),
 ('Productivity index — employed fathers (A and P only)', f'=(1-{I["A"]}*{I["wM"]})*(1-{I["P"]}*{I["wM"]})', '0.000', 'Relative to the comparator index'),
 ('Productivity index — mothers (incl. labour force exit)', f'=1-{tot(17)}/{tot(13)}', '0.000', ''),
 ('Productivity index — fathers (incl. labour force exit)', f'=1-{tot(18)}/{tot(14)}', '0.000', ''),
 ('Productivity index — all parents', f'=1-{tot(19)}/({tot(13)}+{tot(14)})', '0.000', ''),
 ('Cost per parent-year ÷ value of one PALY', '=B16/' + I['vafte'], '0.00', ''),
]
for i, (lab, f, fmt, cmp_) in enumerate(cvm):
    put(rs, f'A{43+i}', lab); put(rs, f'B{43+i}', f, fN, fmt, fillOut); put(rs, f'C{43+i}', cmp_, Font(name=F, size=9))
rs.column_dimensions['A'].width = 62
for c in 'BCD': rs.column_dimensions[c].width = 18
# charts
lc = LineChart(); lc.title = 'Annual PALYs and QALYs lost (undiscounted)'; lc.height = 8; lc.width = 18
lc.y_axis.title = 'Life-years'; lc.x_axis.title = 'Year'
for row in (19, 23):
    s = Series(Reference(ra, min_col=3, max_col=32, min_row=row), title=ra[f'A{row}'].value); lc.series.append(s)
lc.set_categories(Reference(ra, min_col=3, max_col=32, min_row=4))
rs.add_chart(lc, 'F4')
bc = BarChart(); bc.title = 'Annual cost of PALYs lost (RM, undiscounted vs discounted)'; bc.height = 8; bc.width = 18
for row in (29, 35):
    bc.series.append(Series(Reference(ra, min_col=3, max_col=32, min_row=row), title=ra[f'A{row}'].value))
bc.set_categories(Reference(ra, min_col=3, max_col=32, min_row=4))
rs.add_chart(bc, 'F22')
wb.save(OUT)
print('saved', OUT)

# ================================================================ analyses sheets
A = json.load(open(HERE / 'results.json'))
note = Font(name=F, size=9, italic=True)
UBd = A['ub']; LBd = A['lb']
base = [UBd['paly_lost_disc'], A['scen'][0][2], UBd['cost_disc'], UBd['paly_lost_undisc']]
# DSA
ds = ws_new('DSA', 'One-way deterministic sensitivity analysis (upper bound, base case)',
            'Generated by the Python reference engine, which uses the same equations as this workbook (see Checks). Values are fixed; re-run the engine if inputs change.')
header(ds, 4, ['Parameter (low – high)', 'PALYs lost low', 'PALYs lost high', 'QALYs lost low', 'QALYs lost high', 'Cost low (RM bn)', 'Cost high (RM bn)', 'Cost Δ low vs base (RM bn)', 'Cost Δ high vs base (RM bn)', 'Range (RM bn)'])
put(ds, 'A5', 'Base case', fB); put(ds, 'B5', base[0], fIn, '#,##0'); put(ds, 'D5', base[1], fIn, '#,##0'); put(ds, 'F5', base[2] / 1e9, fIn, '#,##0.0')
for i, r in enumerate(A['dsa']):
    rr = 6 + i
    put(ds, f'A{rr}', r[0])
    put(ds, f'B{rr}', r[1], fIn, '#,##0'); put(ds, f'C{rr}', r[5], fIn, '#,##0')
    put(ds, f'D{rr}', r[2], fIn, '#,##0'); put(ds, f'E{rr}', r[6], fIn, '#,##0')
    put(ds, f'F{rr}', r[3] / 1e9, fIn, '#,##0.0'); put(ds, f'G{rr}', r[7] / 1e9, fIn, '#,##0.0')
    put(ds, f'H{rr}', f'=F{rr}-$F$5', fN, '#,##0.0;(#,##0.0);-'); put(ds, f'I{rr}', f'=G{rr}-$F$5', fN, '#,##0.0;(#,##0.0);-')
    put(ds, f'J{rr}', f'=ABS(G{rr}-F{rr})', fN, '#,##0.0')
last = 5 + len(A['dsa'])
put(ds, f'A{last+2}', 'Sorted by effect on the discounted value. Utility ratio affects QALYs only; value of a PALY affects value only.', note)
tc = BarChart(); tc.type = 'bar'; tc.grouping = 'clustered'; tc.overlap = 100
tc.title = 'Tornado: discounted value of PALYs lost, change from base (RM bn)'; tc.height = 10; tc.width = 22
tc.add_data(Reference(ds, min_col=8, max_col=9, min_row=4, max_row=last), titles_from_data=True)
tc.set_categories(Reference(ds, min_col=1, min_row=6, max_row=last)); tc.y_axis.title = 'RM billion'
tc.x_axis.scaling.orientation = 'maxMin'; tc.x_axis.tickLblPos = 'low'
ds.add_chart(tc, f'A{last+4}')
ds.column_dimensions['A'].width = 52
for c in 'BCDEFGHIJ': ds.column_dimensions[c].width = 14
# Scenarios
sc = ws_new('Scenarios', 'Scenario analyses', 'Household, lifelong and growth scenarios are computed in the engine only. Rows marked "Lower bound" use the population-norm comparator (Inputs C49 = 2, age-specific; C49 = 3, all-ages).')
header(sc, 4, ['Scenario', 'PALYs lost (disc.)', 'QALYs lost (disc.)', 'Value (RM bn, disc.)', 'PALYs lost (undisc.)', 'Value vs base', '% potential PALYs lost, mothers', '% potential PALYs lost, fathers', "Mothers' share of PALYs lost"])
for i, r in enumerate(A['scen']):
    rr = 5 + i
    put(sc, f'A{rr}', r[0], fB if i == 0 else fN)
    put(sc, f'B{rr}', r[1], fIn, '#,##0'); put(sc, f'C{rr}', r[2], fIn, '#,##0'); put(sc, f'D{rr}', r[3] / 1e9, fIn, '#,##0.0')
    put(sc, f'E{rr}', r[4], fIn, '#,##0'); put(sc, f'F{rr}', f'=D{rr}/$D$5-1', fN, '+0.0%;-0.0%;0.0%')
    put(sc, f'G{rr}', r[5], fIn, '0.0%'); put(sc, f'H{rr}', r[6], fIn, '0.0%'); put(sc, f'I{rr}', r[8], fIn, '0.0%')
rr = 6 + len(A['scen'])
put(sc, f'A{rr}', 'Comparison basis of Sansom et al. 2023 (n = 1, full effect on both parents, 10 years, 5%): share of potential PALYs lost', fB)
put(sc, f'G{rr}', A['sansom']['pct_F'], fIn, '0.0%'); put(sc, f'H{rr}', A['sansom']['pct_M'], fIn, '0.0%'); put(sc, f'I{rr}', A['sansom']['pct_all'], fIn, '0.0%')
put(sc, f'A{rr+1}', 'Columns G–I on this row: mothers, fathers, all parents. Sansom et al. report 53.1%, 25.2% and 38.4%.', note)
sc.column_dimensions['A'].width = 70
for c in 'BCDEFGHI': sc.column_dimensions[c].width = 17
# PSA
ps_ = ws_new('PSA', 'Probabilistic sensitivity analysis (1,000 Monte Carlo iterations, both bounds)')
header(ps_, 3, ['Outcome', 'Base case', 'PSA mean', '2.5th percentile', '97.5th percentile', 'Base within 95% interval?'])
labs = ['Upper bound: PALYs lost (disc.)', 'QALYs lost (disc., both bounds)', 'Upper bound: value (RM bn, disc.)', 'Upper bound: PALYs lost (undisc.)',
        'Lower bound: PALYs lost (disc.)', 'Lower bound: value (RM bn, disc.)', 'Lower bound: PALYs lost (undisc.)']
cols_out = ['N', 'O', 'P', 'Q', 'R', 'T', 'U']
bvals = [base[0], base[1], base[2], base[3], LBd['paly_lost_disc'], LBd['cost_disc'], LBd['paly_lost_undisc']]
D_ub = A['psa_ub']['_draws']; D_lb = A['psa_lb']['_draws']
n = len(D_ub); r0 = 26; r1 = r0 + n - 1
for i, lab in enumerate(labs):
    rr = 4 + i; c = cols_out[i]; sc_ = 1e9 if 'RM bn' in lab else 1
    fmt = '#,##0.0' if sc_ > 1 else '#,##0'
    put(ps_, f'A{rr}', lab); put(ps_, f'B{rr}', bvals[i] / sc_, fIn, fmt)
    put(ps_, f'C{rr}', f'=AVERAGE({c}{r0}:{c}{r1})/{int(sc_)}', fN, fmt)
    put(ps_, f'D{rr}', f'=PERCENTILE({c}{r0}:{c}{r1},0.025)/{int(sc_)}', fN, fmt)
    put(ps_, f'E{rr}', f'=PERCENTILE({c}{r0}:{c}{r1},0.975)/{int(sc_)}', fN, fmt)
    put(ps_, f'F{rr}', f'=IF(AND(B{rr}>=D{rr},B{rr}<=E{rr}),"Yes","No")', fN)
inp_ = A['inputs']
drows = [
 ("Mothers' LFP reduction", 'Beta', f'α = {inp_["beta_L"][0]:.2f}, β = {inp_["beta_L"][1]:.2f} (mean 0.178)', '5–31% as 95% interval: unmatched comparison'),
 ('Share of primary caregivers who are mothers', 'Beta', 'α = 222, β = 75', 'Hamis 2026 counts (74.7% of 297)'),
 ("Fathers' LFP reduction", 'Uniform', '0 to 0.05', 'Assumption'),
 ('Absenteeism', 'Beta', f'α = {inp_["beta_A"][0]:.2f}, β = {inp_["beta_A"][1]:.2f} (mean {inp_["A"]:.3f})', '3–10% as 95% interval (covers all source estimates)'),
 ('Presenteeism', 'Beta', f'α = {inp_["beta_P"][0]:.2f}, β = {inp_["beta_P"][1]:.2f} (mean {inp_["P"]:.3f})', '7–21% as 95% interval (±50% of the pooled mean)'),
 ('Caregiver utility ratio', 'Beta', f'α = {inp_["beta_U"][0]:.1f}, β = {inp_["beta_U"][1]:.1f} (mean 0.837)', 'SD = range ÷ 3.92'),
 ('Value added per employment (before deflator)', 'Gamma', f'shape = {inp_["gamma"][0]:.0f}, scale = {inp_["gamma"][1]:.2f} (mean 102,672)', '±10% as 95% interval; × deflator 1.166'),
 ("Shift in mothers' age at birth", 'Uniform', '−2.2 to +1.0 years', 'DOSM first-birth mean to upper bound'),
 ("Fathers' age gap", 'Uniform', '2 to 5 years', 'Assumption'),
 ("Registered autism 0–18 (scale on base 47,849)", 'Uniform', '47,431 to 53,353', 'Cumulative-basis estimate to Jun 2026 registration'),
 ("Secondary caregiver's effect", 'Beta', 'α = 2, β = 2 (mean 0.5, SD 0.22)', 'Uniform(0,1) as sensitivity (upper bound RM21.7–50.7 bn)'),
]
put(ps_, 'A11', 'Distributions', fB)
header(ps_, 12, ['Parameter', 'Distribution', 'Parameters', 'Source'])
for i, r in enumerate(drows):
    for j, v in enumerate(r): put(ps_, f'{CL(1+j)}{13+i}', v, fN)
header(ps_, 25, ['Iteration', "Mothers' LFP reduction", 'Primary caregiver female share', "Fathers' LFP red.", 'Absenteeism', 'Presenteeism', 'Utility ratio', 'VA/employment', 'MAB shift', 'Father gap', 'Denominator scale', 'Secondary effect', '',
                 'UB PALYs lost (disc.)', 'QALYs lost (disc.)', 'UB value RM (disc.)', 'UB PALYs lost (undisc.)', 'LB PALYs lost (disc.)', '', 'LB value RM (disc.)', 'LB PALYs lost (undisc.)'])
for i, (du, dl) in enumerate(zip(D_ub, D_lb)):
    rr = r0 + i
    vals = [i + 1] + du[:11] + [None] + du[11:15] + [dl[11], None, dl[13], dl[14]]
    for j, v in enumerate(vals):
        if v is None: continue
        cell = ps_.cell(row=rr, column=1 + j, value=float(v) if j else int(v)); cell.font = fN
        cell.number_format = '#,##0' if j >= 13 or j in (0, 7) else '0.000'
ps_.column_dimensions['A'].width = 44
for c in 'BCDEFGHIJKLMNOPQRSTU': ps_.column_dimensions[c].width = 14
sct = ScatterChart(); sct.title = 'PSA: PALYs lost vs value (discounted, upper bound)'; sct.style = 13; sct.height = 9; sct.width = 16
sct.x_axis.title = 'PALYs lost'; sct.y_axis.title = 'Value (RM)'
se = Series(Reference(ps_, min_col=16, min_row=r0, max_row=r1), Reference(ps_, min_col=14, min_row=r0, max_row=r1), title='Iterations')
se.marker.symbol = 'circle'; se.marker.size = 3; se.graphicalProperties.line.noFill = True
sct.series.append(se); ps_.add_chart(sct, 'H3')
# Checks
ck = ws_new('Checks', 'Model checks', 'All checks should show OK (rows 13–16 apply only when Inputs C49 = 2)')
header(ck, 4, ['Check', 'Model value', 'Expected', 'Difference', 'Status'])
checks = [
 ('Modelled autistic children 2025 = derived JKM count', '=LD_Children!C56', '=Data!D15'),
 ("Mother's age-at-birth shares sum to 100%", '=Data!B87', 1),
 ('PALY decomposition sums to total discounted PALYs lost', '=Results!B24', '=Results!C5'),
 ('Parents 2026 ≤ 2 × autistic children 2026', '=Results_Annual!C11', '=2*LD_Children!D56'),
 ('Python engine, upper bound: PALYs lost (discounted)', '=Results!C5', base[0]),
 ('Python engine: QALYs lost (discounted)', '=Results!C8', base[1]),
 ('Python engine, upper bound: value (discounted)', '=Results!C9', base[2]),
 ('Python engine, upper bound: PALYs lost (undiscounted)', '=Results!B5', base[3]),
 ('Python engine, lower bound: PALYs lost (discounted)', '=Results!C5', LBd['paly_lost_disc']),
 ('Python engine, lower bound: value (discounted)', '=Results!C9', LBd['cost_disc']),
 ('Python engine, lower bound: PALYs lost (undiscounted)', '=Results!B5', LBd['paly_lost_undisc']),
 ('Python engine: QALYs lost (discounted), lower bound', '=Results!C8', base[1]),
]
ub_rows = []
for i, (lab, mv, ex) in enumerate(checks):
    rr = 5 + i if i < 8 else 13 + (i - 8)
    put(ck, f'A{rr}', lab); put(ck, f'B{rr}', mv, fN, '#,##0.00'); put(ck, f'C{rr}', ex, fIn if not isinstance(ex, str) else fN, '#,##0.00')
    put(ck, f'D{rr}', f'=B{rr}-C{rr}', fN, '#,##0.0000')
    core = f'IF(ABS(D{rr})<=MAX(0.000001,ABS(C{rr})*0.000001),"OK","CHECK")'
    if i == 3: put(ck, f'E{rr}', f'=IF(B{rr}<=C{rr},"OK","CHECK")', fB)
    elif 4 <= i <= 7 and i != 5: put(ck, f'E{rr}', f'=IF({I["bsel"]}=1,{core},"n/a (lower bound set)")', fB)
    elif i >= 8: put(ck, f'E{rr}', f'=IF({I["bsel"]}=2,{core},"n/a (C49 is not 2)")', fB)
    else: put(ck, f'E{rr}', '=' + core, fB)
put(ck, 'A18', 'Python-engine values are blue (fixed). Rows 9–12 apply with Inputs C49 = 1 (upper bound, base case); rows 13–16 with C49 = 2 (lower bound, age-specific norms). C49 = 3 (all-ages norms) reproduces the scenario row on the Scenarios sheet. If you change any other input these rows show CHECK until the engine is re-run — that is expected.', note)
ck.column_dimensions['A'].width = 58
for c in 'BCDE': ck.column_dimensions[c].width = 20
# Cover
cv['A3'] = 'Purpose'; cv['A3'].font = fB
cv['A4'] = ('Estimates the productivity (PALY) and health (QALY) burden borne by parents of children registered with JKM as autistic '
            '(47,849 aged 0–18 in 2025), compared with the same parents without caregiving, 2026–2055, valued in 2025 ringgit (current prices).')
cv['A6'] = 'Key results (live links, discounted at 3%; bound set on Inputs C49)'; cv['A6'].font = fB
kr = [('PALYs lost, 2026–2055', '=Results!C5', '#,##0'), ('   of which mothers', '=Results!C6', '#,##0'), ('   of which fathers', '=Results!C7', '#,##0'),
      ('QALYs lost, 2026–2055', '=Results!C8', '#,##0'), ('Value of PALYs lost (RM billion)', '=Results!C10', '#,##0.0'),
      ('Average annual value (RM billion, discounted)', '=Results!C13/1000000000', '#,##0.00'), ('PALYs lost per parent-year (undiscounted)', '=Results!B14', '0.000'),
      ('PSA 95% interval, PALYs lost (upper bound)', '=TEXT(PSA!D4,"#,##0")&" – "&TEXT(PSA!E4,"#,##0")', None),
      ('Model checks', '=IF(COUNTIF(Checks!E5:E16,"CHECK")=0,"All OK","See Checks")', None)]
for i, (lab, f, fmt) in enumerate(kr):
    put(cv, f'A{7+i}', lab); put(cv, f'C{7+i}', f, fLink, fmt, fillOut)
cv['A17'] = 'Sheets'; cv['A17'].font = fB
sheets = [('Inputs', 'All editable parameters with sources (blue). Change values here only. Row 49 switches between the upper (1) and lower (2) bound.'),
          ('Data', 'Transcribed DOSM/JKM source tables (population, registrations, life tables, LFS, EQ-5D norms, maternal age).'),
          ('LifeTable', 'Single-year survival for children, interpolated from the abridged life table.'),
          ('Children', 'Child population 0–18 by single age and sex, aged forward each year (cohort ageing).'),
          ('LD_Children', 'Registration rates (2025 calibration) and projected children registered with autism.'),
          ('Parents', '152 parent groups (sex × child age × mother\'s-age-at-birth group) with survival, employment, utility and caregiver multipliers; counts by year.'),
          ('Results_Annual', 'Year-by-year PALYs, QALYs, decomposition, discounting and value.'),
          ('Results', 'Totals, per-parent figures, decomposition and charts.'),
          ('DSA / Scenarios / PSA', 'Uncertainty analyses from the Python reference engine (same equations; reconciled on Checks).'),
          ('Checks', 'Calibration and reconciliation checks.')]
for i, (s_, t) in enumerate(sheets):
    put(cv, f'A{18+i}', s_, fB); put(cv, f'B{18+i}', t)
cv['A29'] = 'Method in brief'; cv['A29'].font = fB
meth = ['Comparator PALY = persons × survival × employment ratio × n; caregiver PALY = comparator × (1 − LFP reduction) × (1 − w·absenteeism) × (1 − w·presenteeism). n = 1 (upper bound, base case) or the population paid-work norm (lower bound).',
        'Absenteeism and presenteeism come from WPAI studies whose items ask about the child\'s condition, so the measured loss is already caregiving-attributable; the norm sets baseline productivity and nothing is subtracted.',
        'QALY = persons × survival × Malaysian EQ-5D-5L norm; caregivers × [1 − w(1 − utility ratio)]. PALYs are reported as absolute values (burden-of-illness study).',
        'Value of one PALY = DOSM value added per employed person, 2025, rebased to current prices (RM102,672 × 1.166 = RM119,719), paired with employment-based PALYs. Discounted at 3%.',
        'Colour code: blue = input or transcribed data; black = formula; green = link to another sheet; yellow = key assumption.']
for i, t in enumerate(meth): put(cv, f'A{30+i}', '• ' + t)
cv['A36'] = 'Main limitations'; cv['A36'].font = fB
lims = ['JKM registration undercounts true prevalence, so the burden is conservative.',
        'Mothers\' LFP evidence is from one unmatched convenience sample of autism caregivers (Hamis 2026); reduced hours, lower-paid work and informal-sector work are not captured. The age and sex split of registered autism is borrowed from the learning-disability category.',
        'Absenteeism and presenteeism come from caregivers of children with other paediatric conditions (NF1-PN, JIA); no autism-specific WPAI values were obtainable. Autism-specific matched data (r-Kids, Lynch et al. 2023) imply attributable absenteeism of about 6–7%, consistent with the pooled 6.3%.',
        'The primary caregiver bears the full measured effect and the secondary caregiver an assumed 50% (no published estimate; tested 0–1).',
        'No excess caregiver mortality, unpaid household work or career-progression effects. Household structure is tested in Scenarios.']
for i, t in enumerate(lims): put(cv, f'A{37+i}', '• ' + t)
cv.column_dimensions['A'].width = 48; cv.column_dimensions['B'].width = 110; cv.column_dimensions['C'].width = 20
for row in cv.iter_rows(min_row=3, max_row=44):
    for c in row:
        if c.font is None or c.font.name != F: c.font = Font(name=F, size=10, bold=c.font.bold if c.font else False)
for wsx in wb.worksheets:
    for chx in wsx._charts:
        chx.x_axis.delete = False; chx.y_axis.delete = False
wb.move_sheet('Cover', offset=-wb.index(wb['Cover']))
wb.save(OUT)
print('saved with analyses')
