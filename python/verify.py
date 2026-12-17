"""Check that the Python engine reproduces the Excel workbook.

Run from this folder after `python analyses.py`:
    python verify.py [path/to/PALY_ASD_Caregivers_Malaysia_KI.xlsx]

Compares, against the values saved in the workbook:
  - Results sheet (upper bound, base case)
  - DSA, Scenarios and PSA sheets (from results.json)
Prints the largest relative difference for each and exits with an error if any exceeds 1e-9.
"""
import json, sys
from pathlib import Path
import openpyxl

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from engine import run

wb_path = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent / 'excel' / 'PALY_ASD_Caregivers_Malaysia_KI.xlsx'
wb = openpyxl.load_workbook(wb_path, data_only=True)
res = json.load(open(HERE / 'results.json'))

def rel(a, b):
    return abs(a - b) / max(abs(b), 1e-12)

report = {}

# 1. Results sheet, upper bound (Inputs!C49 = 1 when the workbook was saved)
A0 = (56 * 6.9 + 611 * 6.0 + 41 * 10.0) / 708 / 100
P0 = (56 * 17.3 + 611 * 14.0 + 41 * 11.0) / 708 / 100
ub = run({'A': A0, 'P': P0})
r = wb['Results']
pairs = [(ub['paly_lost_disc'], r['C5'].value), (ub['paly_lost_F_disc'], r['C6'].value), (ub['paly_lost_M_disc'], r['C7'].value),
         (ub['qaly_lost_disc'], r['C8'].value), (ub['cost_disc'], r['C9'].value), (ub['paly_lost_undisc'], r['B5'].value)]
report['Results (upper bound)'] = max(rel(a, b) for a, b in pairs)

# 2. DSA sheet, rows 6-17: PALYs low/high, QALYs low/high, value low/high (RM bn)
ds = wb['DSA']; m = 0
for i, row in enumerate(res['dsa']):
    x = [ds.cell(6 + i, c).value for c in range(2, 8)]
    y = [row[1], row[5], row[2], row[6], row[3] / 1e9, row[7] / 1e9]
    m = max([m] + [rel(b, a) for a, b in zip(x, y)])
report['DSA'] = m

# 3. Scenarios sheet, rows 5 onward: PALYs, QALYs, value (RM bn), PALYs undiscounted
sc = wb['Scenarios']; m = 0
for i, row in enumerate(res['scen']):
    x = [sc.cell(5 + i, c).value for c in range(2, 6)]
    y = [row[1], row[2], row[3] / 1e9, row[4]]
    m = max([m] + [rel(b, a) for a, b in zip(x, y)])
report['Scenarios'] = m

# 4. PSA sheet: iteration table (parameter draws and outcomes)
ps = wb['PSA']; m = 0
first = next(rr for rr in range(1, 60) if ps.cell(rr, 1).value == 'Iteration') + 1
for i, (du, dl) in enumerate(zip(res['psa_ub']['_draws'], res['psa_lb']['_draws'])):
    vals = du[:11] + du[11:15] + [dl[11], dl[13], dl[14]]
    cols = list(range(2, 13)) + [14, 15, 16, 17, 18, 20, 21]
    m = max([m] + [rel(ps.cell(first + i, c).value, v) for c, v in zip(cols, vals)])
report['PSA iterations'] = m

worst = 0
for k, v in report.items():
    print(f'{k:24s} max relative difference {v:.1e}')
    worst = max(worst, v)
if worst > 1e-9:
    sys.exit('Mismatch: the engine does not reproduce the workbook.')
print('All checks passed: the Python engine reproduces the workbook.')
