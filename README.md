# Automated Budget vs. Actual Variance Tracker

**FP&A-ready Excel variance workbook builder combining Python (`openpyxl`), Power Query M, and VBA automation.**

---

## Business Problem

Finance and business teams spend hours every month reconciling **Budget vs. Actual** exports across departments and manually flagging cost overruns or revenue shortfalls.

This project automates that workflow:

1. Properly distinguishes **Revenue** vs. **Expense** accounts when labeling **Favorable (`F`)** vs. **Unfavorable (`U`)** variances.
2. Applies materiality thresholds (`>= 10%` **and** `>= $5,000`) to surface only actionable variances for leadership.
3. Builds a formatted **Excel workbook** (`outputs/Budget_vs_Actual_Tracker.xlsx`) with live formulas, conditional coloring, and department-level summaries — plus reusable **VBA** macros for one-click refresh and PDF export.

---

## Variance Logic (FP&A Standard)

| Account Type | Formula (`Variance $`) | Favorable (`F`) Condition |
| :--- | :--- | :--- |
| **Revenue** | `Actual - Budget` | `Actual >= Budget` |
| **Expense / COGS** | `Budget - Actual` | `Actual <= Budget` |

> **Positive `Variance $` is always Favorable (`F`)**; **negative is always Unfavorable (`U`)** — eliminating confusion when rolling up Revenue and Expenses into Gross Profit / Operating Income.

---

## Repository Structure

```text
excel-variance-tracker/
├── excel/
│   └── vba_variance_macro.md         # VBA one-click refresh, color-flag & PDF export
├── outputs/
│   └── variance_summary.md           # Generated executive variance snapshot
├── src/
│   ├── generate_budget_actuals.py    # Synthetic 12-month cost-center generator
│   └── variance_report.py            # Generates Excel (.xlsx) workbook + summary
├── .gitignore
├── requirements.txt
└── README.md
```

---

## Quick Start

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Generate synthetic 12-month Budget vs. Actual data
python src/generate_budget_actuals.py

# 3. Build formatted Excel tracker (.xlsx), CSV detail & summary markdown
python src/variance_report.py
```

Generated locally in `outputs/` *(Excel & CSV binaries are gitignored)*:
- `Budget_vs_Actual_Tracker.xlsx` — Two-tab formatted workbook (`Executive_Summary` with live `SUMIF` / variance formulas + `Detail_Data` table)
- `variance_detail.csv` — Clean flat table ready for Excel **Pivot Tables** or **Power BI**
- `variance_summary.md` — Markdown variance report for quick review

---

## Next Steps (Roadmap)

- [ ] Add Power Query M template to ingest raw ERP/CSV exports directly in Excel
- [ ] Add a **Waterfall / Bridge Chart** tab (Budget → Volume/Cost Drivers → Actual)
- [ ] Add screenshots of the formatted `Executive_Summary` sheet to this README

---

<sub>Author: [Navaraj Sarma](https://github.com/Navaraj08) · MBA Candidate, Business Analytics</sub>
