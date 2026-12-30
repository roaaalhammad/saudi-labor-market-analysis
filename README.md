# Saudi Labor Market Dashboard

Unemployment and labor force participation of Saudi nationals, 2021 Q1 to 2026 Q2.

## Question

How have unemployment and labor force participation among Saudi nationals changed since 2021, and how does unemployment differ by gender, region and age?

## Dashboard

![Power BI dashboard](dashboard.png)

## Data source

General Authority for Statistics (GASTAT), Labor Market Statistics, Q1 2026 and Q2 2026 (Excel, in Arabic).

| Table | Content | Used for |
|---|---|---|
| 2-1 | Quarterly unemployment rate | Trend, Summary |
| 5-1 | Quarterly labor force participation rate | Trend, Summary |
| 2-2 | Unemployment by age group | Age |
| 2-4 | Unemployment by region (both files) | Regions |

## Method

1. `prepare_data.py` reads the tables, keeps Saudi nationals only, fixes the quarter labels, translates labels to English and rounds rates to 1 decimal.
2. It checks the number of quarters and regions, missing values and known published figures. If a check fails, it stops and writes nothing.
3. It saves `labor_market_clean.xlsx`, which feeds both the notebook and the Power BI dashboard.
4. `analysis.ipynb` contains four charts, each with a one-sentence insight.

Changes are in percentage points and are calculated from unrounded values, then rounded to 1 decimal. They can therefore differ by 0.1 from a subtraction of the rounded rates shown. Regional rates are never summed or averaged; the national rate comes directly from GASTAT.

## Findings

1. **The gender gap narrowed but remains large.** It went from 14.3 percentage points in 2021 Q1 (women 21.7%, men 7.4%) to 4.7 in 2026 Q2 (women 9.6%, men 4.8%). The women's rate is still about twice the men's.
2. **Rates differ widely by region.** In 2026 Q2 they ranged from 4.2% in Riyadh to 10.4% in Northern Borders. The rate rose from 2026 Q1 in 10 of 13 regions.
3. **Young people have the highest unemployment.** The rate was 15.2% at ages 15-24, compared with 8.7% at ages 25-34 and 6.5% overall.

**Participation context:** the overall participation rate was 48.7% in 2026 Q2 (men 63.9%, women 33.7%), compared with 48.3% in 2021 Q1 (men 64.8%, women 31.9%).

## Limitations

- **The data collection method changed between 2021 and 2025**, so part of the long-term change may come from the method. According to the GASTAT footnotes:
  - 2021 Q1 to 2022 Q1: phone interviews
  - 2022 Q2 to 2024 Q4: in-person and phone interviews
  - 2025 Q1: in-person interviews
  - From 2025 Q2: in-person and phone interviews
- The rates are survey estimates, and the tables used do not include margins of error. Small changes may not be meaningful.
- Quarter-to-quarter changes may include seasonal effects. The tables used do not say whether the rates are seasonally adjusted.
- The data describes what changed. It does not show why.

## How to run

To see the charts only, open `analysis.ipynb`.

To run everything, use Python 3.12. The two original GASTAT files are not in this repo. Download the Labour Market Statistics tables for Q1 and Q2 2026 from [GASTAT](https://www.stats.gov.sa) and save them in this folder as `gastat_q1_2026..xlsx` (with two dots) and `gastat_q2_2026.xlsx`.

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python prepare_data.py
jupyter nbconvert --to notebook --execute --inplace analysis.ipynb
```

`labor_market_clean.xlsx` is the data behind the Power BI dashboard.
