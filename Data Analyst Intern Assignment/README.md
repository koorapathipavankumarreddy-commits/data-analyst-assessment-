# Job board applications, Jul–Sep 2026: three questions

## What is in this folder
| File | What it is |
|---|---|
| `note_to_manager.md` | The note to the manager: three answers, one recommendation, what not to trust |
| `job-board-analysis.xlsx` | Workbook: Summary, Q1_Source, Q2_Steps, Q3_Reply, Cleaning_Log, Clean_Data. Results are live formulas on Clean_Data |
| `chart_q1_hires_by_source.png` | The one chart (Q1: hires per 100 applications by source) |
| `analysis.py` | Cleans the data and computes every number; writes `results.txt` and the chart |
| `build_workbook.py` | Builds the Excel workbook from the raw CSV |
| `results.txt` | Every number from the analysis, for checking |
| `job-board-applications_1.csv` | The original data, unchanged |

## How to rerun
```
pip install pandas numpy matplotlib openpyxl
python analysis.py job-board-applications_1.csv
python build_workbook.py
```
The same input gives the same numbers every time.

## Cleaning
- Dropped 6 exact duplicate rows (1,206 to 1,200).
- Standardised `work_mode` casing (9 rows: On-site, Hybrid, Remote).
- 15 blank `source` values labelled "unknown"; kept in totals, left out of the source ranking.
- Blank `days_to_first_reply` treated as "no reply yet".
- Paid means `stipend_inr_month` above 0.
- Checked and found nothing wrong: dates, negative stipends, funnel order (hired, interviewed, shortlisted).

## Method in one line each
- **Q1:** hires / applications x 100 by source, with a 95% Wilson interval, then the same by role.
- **Q2:** shortlist rate for applicants with 4 steps vs fewer, with a 95% interval on the gap.
- **Q3:** median and mean days to first reply, and share with no reply, paid vs unpaid, checked by month and role.

## Limits
Only 64 hires, so source and role splits are fragile (at most 7 hires in any role and source group). Email vs college is borderline (Fisher p about 0.06). Q2 shows an association, not a cause. A blank reply means "no reply yet" and may sometimes be missing data; reply times cover only applications that got a reply. 74 shortlisted applicants show fewer than 4 steps.

## Tool use
Claude helped write the code (`analysis.py`, `build_workbook.py`) and a first draft of the note and the workbook summary text. I checked all numbers against the data.
