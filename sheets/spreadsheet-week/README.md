# Spreadsheet week: days 1–3

Practice in Google Sheets on the same dataset as the entry test: [`hiring_funnel.csv`](../entry-test/hiring_funnel.csv), 60 candidates, July–September 2026.

> Formulas use `,` as the argument separator (I switched the sheet to the English locale after day 1).

## Day 1: conditional counts and sums (2026-11-12)

| Task | Result | How |
|---|---|---|
| Python Developers from Djinni | 6 | `COUNTIFS` with two range/criterion pairs |
| Candidates and hires per recruiter | Olena 23 / 1, Iryna 20 / 3, Maksym 17 / 4 | `COUNTIFS`, dragged down with `$` on the ranges |
| Average salary expectation per position | Python 3421, PM 2643, Data Analyst 2207, QA 1950 | `AVERAGEIFS` |
| Total salary expectation of hired candidates | 21 400 | `SUMIFS` |
| Hire rate per source | Referral 50%, Work.ua 22%, Djinni 7%, LinkedIn 5%, DOU 0% | hired / total per source |

**Notes**
- `SUMIF(range, criterion, sum_range)` and `SUMIFS(sum_range, range, criterion, …)` have different argument order.
- Referral looks best (4 of 8), but 8 candidates is a small sample. One more or one fewer hire moves the rate by 12 points.
- Fixed the dirty `linkedin ` value in the data itself, so LinkedIn is now 21.

## Day 2: dates and text (2026-11-16 – 2026-11-23)

| Task | Result | How |
|---|---|---|
| Applications per weekday | Tue 11, Wed 11, Sun 10, Mon 8, Fri 8, Thu 6, Sat 6 | helper column `TEXT(date, "ddd")` + `COUNTIF` |
| Hire date | applied date + days in process, for Hired only | `IF(stage="Hired", applied + days, "not hired")` |
| Hires closed in Q3 | 6 of 8 (2 closed in October) | `COUNTIFS(hire_date, "<="&DATE(2026,9,30))` |
| Hires by month | Aug 2, Sep 4, Oct 2 | `COUNTIFS` with a date window |

**Notes**
- Dates are numbers (days since 30.12.1899), so `+` works on them.
- A stray empty row inside the data gave 61 instead of 60. Always check totals.
- 16 of 60 applications came on weekends: a fact → meaning → action example (someone should check the inbox on Mondays first).
- Application date is not hire date. For "hires in Q3" you need the hire date.

## Day 3: FILTER, SORTN, pivot tables, funnel (2026-11-30)

| Task | Result | How |
|---|---|---|
| Python Developers expecting more than 3500 | 7 candidates | `=FILTER(hiring_funnel!A2:A61, hiring_funnel!B2:B61="Python Developer", hiring_funnel!I2:I61>3500)` |
| Top 5 salary expectations with ID | 4400, 4200, 4200, 4200, 4000 (all Python Developers) | `=SORTN({hiring_funnel!A2:A61, hiring_funnel!I2:I61}, 5, 0, 2, FALSE)` |
| Candidates by source × final stage | pivot table, total 60 | Rows: source, Columns: stage_reached, Values: COUNTA of candidate_id |
| Average days to hire per recruiter | Olena 27 (1 hire), Iryna 31.3 (3), Maksym 27.25 (4), overall 28.75 | pivot table filtered to Hired, AVERAGE + COUNTA |
| Hiring funnel | see below | cumulative sums from the pivot |

**Funnel ("reached at least this stage")**

| Stage | Reached | Conversion from previous |
|---|---|---|
| Applied | 60 | |
| Screening | 32 | 53.3% |
| Interview | 17 | 53.1% |
| Offer | 11 | 64.7% |
| Hired | 8 | 72.7% |

**Syntax notes**
- In `FILTER` a condition is a comparison (`I2:I61>3500`), not a text criterion like in `COUNTIF` (`">3500"`).
- `SORTN(data, n, ties_mode, sort_column, is_ascending)`: `sort_column` is the column number *inside* `data`, not the sheet letter.
- Reference another sheet with `Sheet!A1`. If the name has spaces, quote it: `'Pivot Table 1'!C8`.
- `stage_reached` is the *last* stage of each candidate. A funnel needs cumulative counts. A conversion above 100% means the counts are not cumulative.

**Findings**
- The two biggest drops are Applied → Screening and Screening → Interview (about 47% lost at each).
- All 28 candidates still at Applied have 0 days in process, and 17 of them applied in July–August. This is not a fresh queue: they were either rejected without a record or never reviewed. The data has no status or rejection reason, so we cannot tell which. That is a data requirement for the ATS.
- Data Analyst: 14 candidates, 0 hires, 8 of them stuck at Screening.
- LinkedIn brings the most candidates (21) but only 1 hire. Referral brings 8 and hires 4.
- "Olena is the fastest recruiter" rests on one hire. Always show *n* next to an average.

## What's next
Day 4: `QUERY` (SQL-like queries inside Sheets) and a funnel chart. Then Stage 1: SQL.
