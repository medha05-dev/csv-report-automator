# Demo 1 — Messy CSV → Clean Excel Report

**Problem:** A small business exports messy sales data every month (duplicate rows, mixed date formats, currency symbols like `₹1,200.`, blank cells) and spends hours cleaning it by hand before anyone can read it.

**Solution:** One command turns the messy CSV into a clean Excel report with a summary, a chart, and a separate sheet listing every row it could not fix — nothing is silently dropped.

![Demo 1: terminal run, Summary sheet, and Clean Data / Rejected sheets](demo.gif)

**Code:** https://github.com/medha05-dev/csv-report-automator · **Contact:** medha.dev05@gmail.com

## ▶ Run it

```bash
git clone https://github.com/medha05-dev/csv-report-automator.git
cd csv-report-automator
pip install -r requirements.txt
python automate.py sample_data/sales_messy.csv
```

Output: `output/Sales_Report.xlsx` with 3 sheets — **Summary**, **Clean Data**, **Rejected**.

## Before → After (verified on the sample data)

| | |
|---|---|
| Input rows read | 9 |
| Duplicate rows removed | 1 |
| Clean rows in report | 7 |
| Rows rejected (bad date) | 1 — `order_id 1006`, "not-a-date" |
| Total revenue (clean data) | 6,400.00 |
| Total units sold | 14 |
| Best-selling product (by revenue) | Gadget X (3,600.00) |

**Revenue by region** (charted on the Summary sheet): South 2,900 · North 2,250 · Unknown 1,250 · East 0

## What it handles

- Duplicate rows removed (and counted in the console report)
- Mixed date formats parsed: `12/01/2026`, `2026-01-15`, `03-02-2026`, `2026/02/20`, … — unparseable dates go to the **Rejected** sheet with a reason
- Currency symbols stripped (`₹`, `Rs.`, `$`, commas) → numbers
- Product names normalized (`widget a` / ` Gadget X ` → `Widget A` / `Gadget X`)
- Blank `quantity` → 0, blank `region` → "Unknown" (visible, not hidden)
- Revenue column = quantity × unit price; summary totals + best product; native Excel bar chart of revenue by region
- Friendly errors for a missing / empty file (no traceback)

## Files

```
automate.py                  ← the script (pandas + openpyxl)
requirements.txt
sample_data/sales_messy.csv  ← intentionally messy sample input
output/Sales_Report.xlsx     ← generated example output
demo.gif                     ← animated preview (terminal → Summary → Clean Data/Rejected)
preview-terminal.png / preview-summary.png / preview-data.png  ← static frames
```

> The preview frames are rendered by `../make_demo_gifs.py` from the real
> `output/Sales_Report.xlsx` (no hand-typed numbers). Regenerate any time with
> `python ../make_demo_gifs.py` after re-running the demo.

## Edge cases tested

- [x] Duplicate row removed exactly once
- [x] `₹1,200.` → `1200.0`
- [x] Blank quantity → 0, blank region → "Unknown"
- [x] Bad date (`not-a-date`) → Rejected sheet with reason, rest of report still produced
- [x] Nonexistent input file → clear error, exit code 1
- [x] Empty input file → clear error, exit code 1
