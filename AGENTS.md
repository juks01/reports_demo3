# AGENTS.md

## Goal

Build Excel and PowerPoint reports from `files/history.xlsx`:

- `generate_history.py` creates sample source history only.
- `build_workbook.py` creates one 3-sheet workbook per account.
- `build_powerpoint.py` creates one 4-slide presentation per split workbook.

Workbooks are written to `files/spreadsheets/`.
Presentations are written to `files/slideshows/`.
Production scripts must not generate or modify `files/history.xlsx`.

All filenames, sheet names, source/target column names, internal keys,
format values, chart texts, and user-facing static texts must be named
constants near the top of each script. Named constants must be used instead
of repeated literals in functions and loops.

## Scripts

- `generate_history.py`: generates sample `history.xlsx`; source-generation only.
- `build_workbook.py`: splits workbooks from existing history.xlsx.
- `build_powerpoint.py`: creates one PowerPoint per split workbook.

Production scripts must not generate source history or modify `history.xlsx`. Run `generate_history.py` only for explicit sample-history creation.

Run:

```bash
podman exec -it reps3 bash
.venv/bin/python files/generate_history.py
.venv/bin/python files/build_workbook.py
.venv/bin/python files/build_powerpoint.py
```

The workbook script uses `openpyxl`; the PowerPoint script uses
`python-pptx`. Define reusable static text and formatting values as constants
near the top of each script.


## History rules

Sample history must contain exactly 12 months in chronological order:

- First: `2025-11`
- Last: `2026-10`
- Each `(Year, Month, AName, PName)` key must occur only once.
- Each AName may have 1 to multiple PNames.

When generating sample data prefer simple, deterministic amounts, such as
`100000 + monthIndex*1000 + accountIndex*100 + partnerIndex*10`, so totals are
easy to verify.


## Split workbooks

Create `files/spreadsheets/AName_YYYY-MM.xlsx` for every account in the rolling detail.
For filename safety, replace spaces and special characters with `_`.
Keep ASCII only where practical.

Each split workbook must contain sheets:

1. `Full data`
2. `Latest-Month`
3. `12-Month`

Use the account's rolling 12-month rows only. Split detail rows are grouped
by Year, Month, AName, and PName and sorted by Year, Month, AName, descending
Amount, and PName.

The `Full data` sheet contains grouped detail for all 12 months.

The `Latest-Month` sheet contains PName, Amount, and Percentual columns.
The row order is descending Amount; PName and Amount are formatted without
redundant year/month/account columns. A final `Others` row sums PNames outside
the TOP10. A 19.5 cm by 10.5 cm pie chart contains amount labels with a color
indicator and no PName or `Amount:` text.

The `12-Month` sheet contains 12 chronological Year-Month/Amount rows and a
12-bar monthly summary chart.

## PowerPoint

Use `files/template.pptx` and preserve all four template slides:

1. Front page.
2. Latest-month TOP10 partner percentages.
3. Latest-month TOP10 plus `Others` PName amounts.
4. 12-month monthly amount bar chart. PNames not separated, just monthly sums.

Create `files/slideshows/AName_YYYY-MM.pptx`, using safe source workbook filenames.

Page 1 uses the existing title and subtitle placeholders:

- Title: `My Report here MM/YYYY`
- Subtitle: AName

Slide 2 is a TOP10 partner percentage pie chart. PNames are in the legend,
and slices show percentage labels.

Slide 3 is a TOP10 PName amount table with `Others` as the final row.
The table height is 3.402 inches.

Slide 4 is a 12-month clustered bar chart showing monthly totals with PNames
not separated.

Charts and text must remain compact and avoid overlaps or overflow.

## Verification

Before completion, verify:

- History: 12 chronological months, all accounts per month, no duplicate keys.
- Target: correct sheet names/order, no URL columns, 12 monthly groups.
- Detail: grouped unique keys, descending Amount, and required sort order.
- Latest-Month: PName/Amount/Percentual columns, TOP10 plus Others, pie with
  amount labels and no PName or `Amount:` prefix.
- Summary: 12 bars and summary total equal to Detail total.
- Excel: one workbook/account, three sheets, matching totals and filenames.
- PowerPoint: one deck/workbook, four slides, placeholder front page,
  percentage pie, TOP10-plus-Others table, and one bar chart.
- Re-run scripts and render at least one workbook and one deck with LibreOffice.
