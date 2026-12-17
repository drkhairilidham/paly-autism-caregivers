# The work parents give up: a caregiver burden model

An open dynamic life-table model of the productivity (PALY) and health (QALY) burden on parents of children registered with autism in Malaysia, 2026–2055.

**Project page:** https://drkhairilidham.github.io/paly-autism-caregivers/

> **Manuscript in preparation.** These files are shared for transparency and reproducibility. Methods and results will be described in full once the peer-reviewed paper is published; please do not cite figures from this repository yet.

## Contents

| Folder | File | What it is |
|---|---|---|
| `excel/` | `PALY_ASD_Caregivers_Malaysia_KI.xlsx` | The model. Every calculation is a live formula; `Inputs!C49` switches between the upper (1) and lower (2) bound. |
| `python/` | `engine.py` | Reference engine: the same equations as the workbook. |
| | `analyses.py` | Runs both bounds, the one-way, scenario and probabilistic analyses; writes `results.json`. |
| | `build.py` | Writes the workbook from the engine and `results.json` (to `python/output/`). |
| | `verify.py` | Checks the engine against the Excel workbook. |
| | `lfs.json` | Labour Force Survey tables used by the engine. |
| `r/` | `paly_asd_caregivers_malaysia_KI.R` | R implementation of the same model, with tables and figures. |
| | `psa_draws.csv` | The workbook's 1,000 probabilistic parameter draws, so the R analysis matches it exactly. |

## Reproducibility

The Excel, Python and R versions give the same results at both bounds and in the one-way, scenario and probabilistic analyses, to within rounding error (relative difference below 10⁻¹⁴).

```sh
# Python 3.10+
cd python
pip install -r requirements.txt
python analyses.py      # about 15 seconds
python verify.py        # compares with ../excel/PALY_ASD_Caregivers_Malaysia_KI.xlsx

# R 4.0+ (packages ggplot2 and scales; openxlsx optional)
cd r
Rscript paly_asd_caregivers_malaysia_KI.R
```

## Data

Published or openly available sources only: Department of Social Welfare (JKM) registrations; Department of Statistics Malaysia population, births, life tables, Labour Force Survey and labour productivity; published studies of caregiver employment, absenteeism and presenteeism; Malaysian EQ-5D-5L norms; and published paid-work productivity norms. Full references will accompany the paper.

## Licence

Code is released under the MIT licence; text and figures under CC BY 4.0. See `LICENSE`.

Khairil Idham Ismail · [ORCID 0000-0002-2709-2078](https://orcid.org/0000-0002-2709-2078). Views are my own and not those of the Ministry of Health Malaysia.
