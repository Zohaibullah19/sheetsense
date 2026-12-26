# SheetSense — messy sales sheet in, clean report out

Small businesses export sales from a POS or old spreadsheet and get a mess:
title rows above the header, prices stored as text (`Rs. 1,450`), three
different date formats, duplicate rows, blank rows, and a TOTAL row that
double-counts everything. Cleaning that by hand takes hours — and one missed
duplicate quietly corrupts the month-end numbers.

**SheetSense** automates the cleanup. Drop an `.xlsx` or `.csv` sales export
and it finds the real header, understands column aliases, fixes the values,
and builds the summary a shop owner actually wants.

![SheetSense home](docs/screenshot-home.png)
![SheetSense results](docs/screenshot-results.png)

## Features

- **Header detection** — scans the first rows and skips title/blank rows
- **Column aliases** — `Qty`, `Units Sold`, `Price`, `Rate`, `Total`,
  `Amount`, `City`, `Branch`… all understood
- **Value cleaning** — currency text (`Rs. 1,450`, `$99`), `40 pcs`,
  accounting negatives `(250)`, mixed date formats (`2026-10-03`,
  `04/10/2026`, `12 Oct 2026`)
- **Row cleaning** — exact duplicates removed, blank rows dropped, TOTAL
  rows excluded from the maths, missing totals calculated as qty × price,
  missing categories filled
- **Summary dashboard** — total revenue, orders, units, average order value,
  best month, revenue by category, monthly trend, top products with share %
- **Transparent** — every fix is listed with counts; nothing happens silently
- **Downloads** — polished multi-sheet Excel report (Summary, Top Products,
  By Category, By Month, Cleaned Data) or cleaned CSV
- **Private** — files are processed in memory only and never stored;
  generated reports expire after 30 minutes

## Demo

Live demo: https://sheetsense-kwn0.onrender.com
(free tier — the first load may take ~30s while the demo wakes up)

Click **“Try the messy sample”** to see it clean a deliberately messy sheet:
538,550 total revenue across 21 orders, with 10 missing totals calculated,
1 duplicate and 2 blank rows removed, and the TOTAL row excluded.

## Run locally

```bash
pip install -r requirements.txt
python run.py          # http://127.0.0.1:5000
```

## Tests

```bash
python -m pytest tests -q   # 12 tests
```

## Tech stack

Python · Flask · openpyxl · vanilla JS/CSS (no build step) · pytest

## Project structure

```
sheetsense/
  core.py        # header detection, cleaning, summary, report builders
  app.py         # Flask routes (analyse + downloads)
  templates/     # single-page UI
  static/        # CSS + JS
tests/           # pytest suite
sample_data/     # messy sample sheet
```

## License

MIT — see [LICENSE](LICENSE).

Built by **Zohaib Ullah** — Full-Stack Developer (React · Node · Django · Flutter).
