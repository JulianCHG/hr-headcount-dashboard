# Sample data

Invented pastes used in `workbook/hr-headcount-dashboard.xlsx` (fictional company Riverbend Electronics Pte Ltd). No real people or company data.

| File | What it is |
|---|---|
| `production-sheet-sample.csv` | Production department headcount sheet (124 rows) |
| `quality-sheet-sample.csv` | Quality department headcount sheet (29 rows) |
| `warehouse-sheet-sample.csv` | Warehouse department headcount sheet (25 rows) |
| `idl-list-sample.csv` | IDL list (17 rows) |

Dates are ISO (`yyyy-mm-dd`) here; in the workbook some are pasted as day-first text or `7 Dec 2026` on purpose, to show the date reader. Five data problems are planted on purpose (see the Checks sheet). Rebuild everything with `python build/make_workbook.py`.
