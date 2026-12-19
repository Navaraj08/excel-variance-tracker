"""Compute FP&A Budget vs. Actual variances and build an Excel workbook."""

from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


MATERIALITY_PCT = 0.10
MATERIALITY_AMT = 5_000.0


def compute_variances(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    # Positive favorable_variance = Favorable (F) for BOTH Revenue and Expense
    out["favorable_variance"] = np.where(
        out["account_type"] == "Revenue",
        out["actual"] - out["budget"],
        out["budget"] - out["actual"],
    ).round(2)
    out["variance_pct"] = np.where(
        out["budget"] != 0, out["favorable_variance"] / out["budget"], 0.0
    ).round(4)
    out["status"] = np.where(out["favorable_variance"] >= 0, "Favorable", "Unfavorable")
    out["flag"] = np.where(
        (out["variance_pct"].abs() >= MATERIALITY_PCT)
        & (out["favorable_variance"].abs() >= MATERIALITY_AMT),
        "Flag — Review",
        "On Track",
    )
    return out


def build_excel_workbook(detail_df: pd.DataFrame, xlsx_path: Path) -> None:
    wb = Workbook()

    # Palette
    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    sub_fill = PatternFill("solid", fgColor="EEF2F7")
    green_fill = PatternFill("solid", fgColor="DCFCE7")
    green_font = Font(color="166534", bold=True)
    red_fill = PatternFill("solid", fgColor="FEE2E2")
    red_font = Font(color="991B1B", bold=True)
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Sheet 1: Executive_Summary (formula-driven from Detail_Data)
    ws = wb.active
    ws.title = "Executive_Summary"
    ws.views.sheetView[0].showGridLines = False

    ws["A1"] = "Budget vs. Actual Variance Summary (FY 2026)"
    ws["A1"].font = Font(size=15, bold=True, color="111827")
    ws["A2"] = "Positive Variance ($) = Favorable (F) for both Revenue & Expense accounts"
    ws["A2"].font = Font(size=9, italic=True, color="4B5563")

    summary_headers = [
        "Account",
        "Type",
        "Department",
        "Budget ($)",
        "Actual ($)",
        "Variance ($)",
        "Variance (%)",
        "Status",
        "Materiality Flag",
    ]
    start_row = 4
    for col_idx, text in enumerate(summary_headers, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=text)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    accounts = (
        detail_df[["account_name", "account_type", "department"]]
        .drop_duplicates()
        .reset_index(drop=True)
    )
    data_last_row = len(detail_df) + 1

    for i, acct in accounts.iterrows():
        r = start_row + 1 + i
        ws.cell(row=r, column=1, value=acct["account_name"]).border = border
        ws.cell(row=r, column=2, value=acct["account_type"]).border = border
        ws.cell(row=r, column=3, value=acct["department"]).border = border

        c_bud = ws.cell(
            row=r,
            column=4,
            value=f"=SUMIF(Detail_Data!$D$2:$D${data_last_row},A{r},Detail_Data!$G$2:$G${data_last_row})",
        )
        c_act = ws.cell(
            row=r,
            column=5,
            value=f"=SUMIF(Detail_Data!$D$2:$D${data_last_row},A{r},Detail_Data!$H$2:$H${data_last_row})",
        )
        c_var = ws.cell(row=r, column=6, value=f'=IF(B{r}="Revenue",E{r}-D{r},D{r}-E{r})')
        c_pct = ws.cell(row=r, column=7, value=f"=IFERROR(F{r}/D{r},0)")
        c_sta = ws.cell(row=r, column=8, value=f'=IF(F{r}>=0,"Favorable","Unfavorable")')
        c_flg = ws.cell(
            row=r,
            column=9,
            value=f'=IF(AND(ABS(G{r})>={MATERIALITY_PCT},ABS(F{r})>={MATERIALITY_AMT}),"Flag - Review","On Track")',
        )

        for col_idx, fmt in [(4, "$#,##0"), (5, "$#,##0"), (6, "$#,##0;($#,##0)"), (7, "0.0%")]:
            ws.cell(row=r, column=col_idx).number_format = fmt
            ws.cell(row=r, column=col_idx).border = border
        for col_idx in (8, 9):
            ws.cell(row=r, column=col_idx).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=col_idx).border = border

    # Operating Income roll-up row
    last_acct_row = start_row + len(accounts)
    oi_row = last_acct_row + 1
    ws.cell(row=oi_row, column=1, value="Operating Income (Rev - Exp)").font = Font(bold=True)
    ws.cell(row=oi_row, column=1).fill = sub_fill
    for col_idx in range(1, 10):
        ws.cell(row=oi_row, column=col_idx).fill = sub_fill
        ws.cell(row=oi_row, column=col_idx).border = border

    ws.cell(
        row=oi_row,
        column=4,
        value=f'=SUMIF(B5:B{last_acct_row},"Revenue",D5:D{last_acct_row})-SUMIF(B5:B{last_acct_row},"Expense",D5:D{last_acct_row})',
    )
    ws.cell(
        row=oi_row,
        column=5,
        value=f'=SUMIF(B5:B{last_acct_row},"Revenue",E5:E{last_acct_row})-SUMIF(B5:B{last_acct_row},"Expense",E5:E{last_acct_row})',
    )
    ws.cell(row=oi_row, column=6, value=f"=E{oi_row}-D{oi_row}")
    ws.cell(row=oi_row, column=7, value=f"=IFERROR(F{oi_row}/ABS(D{oi_row}),0)")
    ws.cell(row=oi_row, column=8, value=f'=IF(F{oi_row}>=0,"Favorable","Unfavorable")')
    for col_idx, fmt in [(4, "$#,##0"), (5, "$#,##0"), (6, "$#,##0;($#,##0)"), (7, "0.0%")]:
        c = ws.cell(row=oi_row, column=col_idx)
        c.number_format = fmt
        c.font = Font(bold=True)
    ws.cell(row=oi_row, column=8).font = Font(bold=True)
    ws.cell(row=oi_row, column=8).alignment = Alignment(horizontal="center")

    # Conditional formatting for Status
    ws.conditional_formatting.add(
        f"H5:H{oi_row}",
        CellIsRule(operator="equal", formula=['"Favorable"'], fill=green_fill, font=green_font),
    )
    ws.conditional_formatting.add(
        f"H5:H{oi_row}",
        CellIsRule(operator="equal", formula=['"Unfavorable"'], fill=red_fill, font=red_font),
    )
    ws.conditional_formatting.add(
        f"I5:I{last_acct_row}",
        CellIsRule(operator="equal", formula=['"Flag - Review"'], fill=red_fill, font=red_font),
    )

    # Column widths
    widths = [28, 12, 14, 15, 15, 15, 13, 14, 16]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A5"

    # Sheet 2: Detail_Data
    ws_det = wb.create_sheet("Detail_Data")
    det_cols = list(detail_df.columns)
    for col_idx, name in enumerate(det_cols, start=1):
        c = ws_det.cell(row=1, column=col_idx, value=name)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center")

    for r_idx, row in enumerate(detail_df.itertuples(index=False), start=2):
        for c_idx, val in enumerate(row, start=1):
            ws_det.cell(row=r_idx, column=c_idx, value=val)

    for c_idx, col_name in enumerate(det_cols, start=1):
        col_letter = get_column_letter(c_idx)
        ws_det.column_dimensions[col_letter].width = max(14, len(col_name) + 3)
        if col_name in ("budget", "actual", "favorable_variance"):
            for r_idx in range(2, len(detail_df) + 2):
                ws_det.cell(row=r_idx, column=c_idx).number_format = "$#,##0.00;($#,##0.00)"
        elif col_name == "variance_pct":
            for r_idx in range(2, len(detail_df) + 2):
                ws_det.cell(row=r_idx, column=c_idx).number_format = "0.0%"
    ws_det.auto_filter.ref = f"A1:{get_column_letter(len(det_cols))}{len(detail_df) + 1}"
    ws_det.freeze_panes = "A2"

    wb.save(xlsx_path)


def write_markdown_summary(detail_df: pd.DataFrame, input_path: Path, md_path: Path) -> None:
    grouped = (
        detail_df.groupby(["account_name", "account_type", "department"], as_index=False)
        .agg(budget=("budget", "sum"), actual=("actual", "sum"))
    )
    grouped["var_amt"] = np.where(
        grouped["account_type"] == "Revenue",
        grouped["actual"] - grouped["budget"],
        grouped["budget"] - grouped["actual"],
    )
    grouped["var_pct"] = grouped["var_amt"] / grouped["budget"]
    grouped["status"] = np.where(grouped["var_amt"] >= 0, "Favorable", "Unfavorable")

    rev_bud = grouped.loc[grouped["account_type"] == "Revenue", "budget"].sum()
    rev_act = grouped.loc[grouped["account_type"] == "Revenue", "actual"].sum()
    exp_bud = grouped.loc[grouped["account_type"] == "Expense", "budget"].sum()
    exp_act = grouped.loc[grouped["account_type"] == "Expense", "actual"].sum()
    oi_bud = rev_bud - exp_bud
    oi_act = rev_act - exp_act
    oi_var = oi_act - oi_bud
    flagged = detail_df[detail_df["flag"] == "Flag — Review"]

    lines = [
        "# Budget vs. Actual Variance Summary",
        "",
        f"- **Input file:** `{input_path.as_posix()}`",
        f"- **Total monthly line items:** {len(detail_df):,}",
        f"- **Material line-item flags (`>=10%` & `>=$5,000`):** {len(flagged):,}",
        "",
        "## Annual Account Roll-Up",
        "",
        "| Account | Type | Dept | Budget | Actual | Favorable Var ($) | Var (%) | Status |",
        "| :--- | :--- | :--- | ---: | ---: | ---: | ---: | :--- |",
    ]
    for _, r in grouped.iterrows():
        lines.append(
            f"| {r['account_name']} | {r['account_type']} | {r['department']} | "
            f"${r['budget']:,.0f} | ${r['actual']:,.0f} | ${r['var_amt']:+,.0f} | "
            f"{r['var_pct']:+.1%} | {r['status']} |"
        )

    lines.extend(
        [
            f"| **Operating Income** | **Net** | **All** | **${oi_bud:,.0f}** | **${oi_act:,.0f}** | "
            f"**${oi_var:+,.0f}** | **{oi_var / abs(oi_bud):+.1%}** | "
            f"**{'Favorable' if oi_var >= 0 else 'Unfavorable'}** |",
            "",
            "*Note: Generated from synthetic FY 2026 demo data. Replace `data/budget_vs_actual_2026.csv` with ERP/actuals exports before presenting real results.*",
        ]
    )

    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    input_path = Path("data/budget_vs_actual_2026.csv")
    output_dir = Path("outputs")
    if not input_path.exists():
        raise FileNotFoundError(
            f"Missing input file: {input_path}. Run `python src/generate_budget_actuals.py` first."
        )

    output_dir.mkdir(parents=True, exist_ok=True)
    raw = pd.read_csv(input_path)
    detail_df = compute_variances(raw)

    csv_path = output_dir / "variance_detail.csv"
    xlsx_path = output_dir / "Budget_vs_Actual_Tracker.xlsx"
    md_path = output_dir / "variance_summary.md"

    detail_df.to_csv(csv_path, index=False)
    build_excel_workbook(detail_df, xlsx_path)
    write_markdown_summary(detail_df, input_path, md_path)

    print(f"Exported Excel workbook: {xlsx_path}")
    print(f"Exported CSV detail: {csv_path}")
    print(f"Exported summary report: {md_path}")


if __name__ == "__main__":
    main()
