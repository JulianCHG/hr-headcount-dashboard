# HR headcount dashboard

An Excel dashboard that turns the department headcount sheets and the IDL list into the weekly headcount report: approved vs current headcount, vacancies, pending onboards, joiners, leavers and people serving notice, for direct (DL) and indirect (IDL) labour, with built-in data checks.

> **Data notice:** All names, IDs, dates, targets and company details in this repo are fictional sample data created for this demo. No real employee, candidate or company data is included. The tool was rebuilt from scratch to show the method, in line with data-protection practice (e.g. PDPA).

> **Sample only.** Everything in this repository is invented: the company (Riverbend Electronics Pte Ltd), the 178 department-sheet rows and 17 IDL-list rows (IDs RB2001 onwards), every date and every target. Report date in the sample: Monday 7 December 2026.

## Problem

The weekly headcount report was put together by hand: every department sent its own sheet (different columns, different date formats), and HR filtered, counted and cross-checked them against the IDL list and the approved headcount every week. It took hours, and mistakes in the source sheets — a date typed day/month the wrong way round, a person listed as both DL and IDL, a start date that differs between two sheets — were easy to miss and changed the numbers.

## What was built / Approach

A simplified model of the dashboard. Paste each department's sheet and the IDL list as they come, set the report date, and every view updates with formulas (COUNTIFS / SUMIFS / INDEX-MATCH). Nothing is typed by hand in the views, and the pasted data is never changed.

| Sheet | What it does |
|---|---|
| How to use | The weekly routine and the counting rules in plain English. |
| Weekly report | DL and IDL: approved, current, vacancy, pending onboard, net vacancy, onboarded last week, left last week, serving notice. Shows "Data problem" when the Checks sheet finds something. |
| Headcount by role | Approved vs current per DL role, vacancy (red when open), pending onboard and current headcount per shift (A-D). |
| Pending onboard | Everyone who has accepted but not started yet (DL and IDL), with start dates. |
| Checks | Lists each data problem with the sheet, person and dates involved: start date not readable, last day before start date, day and month swapped, counted as DL and also on the IDL list, start date different from the IDL list. |
| Settings | Report date, approved headcount per role, IDL approved seats. |
| Production / Quality / Warehouse / IDL list | The pastes, as-is. Column order differs per sheet on purpose — columns are found by header name. |
| Date memory | Start dates already confirmed (e.g. against payroll). A new paste whose date is the same day and month swapped is flagged. |
| Combined | Helper: every pasted row read the same way (dates, DL/IDL, status), which all views count from. |

How it reads the data:

- **Columns by header name** (Emp ID, Name, Role, Shift, Hire Date, Last Day, Remarks), so a re-ordered export still works.
- **Dates in any common form** — real dates, day-first text (`07/12/2026`) or `7 Dec 2026`. Anything else (e.g. `TBC`) is not counted and is listed on Checks.
- **DL / IDL rule** — line leaders, supervisors, office-shift staff and anyone whose Remarks say "acting line leader" are IDL and counted from the IDL list, so nobody is counted twice.
- **Counting rules** (report date R) — current = started on or before R with no last day before R; pending = starts after R; onboarded / left last week = start / last day in the 7 days before R; serving notice = current with a last day set; vacancy = approved − current; net vacancy = vacancy − pending.

Weekly routine: paste the new department sheets and IDL list → set the report date → if the Weekly report says "Data problem", fix the lines listed on Checks in the source and paste again → copy the Weekly report and Headcount by role into the weekly HR report.

```
README.md
LICENSE
workbook/hr-headcount-dashboard.xlsx      (the model, sample data only)
sample-data/                              (the same invented pastes as CSV)
screenshots/                              (taken from the sample workbook)
build/make_workbook.py                    (rebuilds the workbook and the CSVs from scratch)
build/make_screenshots.py                 (screenshots from Excel's PDF export)
```

## How AI was used

Julian personally designed and built the original dashboard, which the HR team uses today. He uses Grok Bot and Claude Code in daily HR work to improve tools like these. This public sample was rebuilt with Claude Code from synthetic data only, and its numbers were checked against an independent calculation of the same sample.

## Result

Saves about 5 hours every week on the weekly headcount report, and it is in use by the HR team today.

## Screenshots

Taken from the sample workbook (Excel PDF export).

**Weekly report**
![Weekly report](screenshots/01-weekly-report.png)

**Headcount by role and shift**
![Headcount by role](screenshots/02-headcount-by-role.png)

**Checks — the five planted data problems in the sample are all caught**
![Checks](screenshots/03-checks.png)

**Pending onboard**
![Pending onboard](screenshots/04-pending-onboard.png)

**A department paste as it comes (mixed date formats, own column order)**
![Production paste](screenshots/05-production.png)

## License

MIT - see [LICENSE](LICENSE).
