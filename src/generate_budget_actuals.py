"""Generate synthetic 12-month Budget vs. Actual P&L data across cost centers."""

from pathlib import Path
import numpy as np
import pandas as pd


ACCOUNTS = [
    ("4000", "Product Revenue", "Revenue", "Sales", 180_000),
    ("4100", "Subscription Revenue", "Revenue", "Sales", 95_000),
    ("5000", "Cost of Goods Sold", "Expense", "Operations", 88_000),
    ("6000", "Salaries & Benefits", "Expense", "HR", 72_000),
    ("6100", "Digital Marketing", "Expense", "Marketing", 28_000),
    ("6200", "Cloud & Software", "Expense", "IT", 16_000),
    ("6300", "Travel & Events", "Expense", "Sales", 9_500),
]


def generate_budget_actuals(year: int = 2026, seed: int = 42) -> pd.DataFrame:
    rng = np.random.default_rng(seed)
    rows = []

    for month in range(1, 13):
        seasonality = 1.15 if month in (10, 11, 12) else (0.94 if month in (1, 2) else 1.0)
        for acct_code, acct_name, acct_type, dept, base_budget in ACCOUNTS:
            budget = round(base_budget * seasonality * rng.uniform(0.97, 1.03), 2)
            # Introduce realistic variance patterns (some material overruns & shortfalls)
            noise = rng.normal(0.0, 0.065)
            if acct_name == "Digital Marketing" and month in (6, 11):
                noise += 0.16
            elif acct_name == "Cloud & Software" and month >= 9:
                noise += 0.13
            elif acct_name == "Product Revenue" and month in (3, 7):
                noise -= 0.12
            actual = round(max(0.0, budget * (1.0 + noise)), 2)

            rows.append(
                {
                    "period": f"{year}-{month:02d}",
                    "month": month,
                    "account_code": acct_code,
                    "account_name": acct_name,
                    "account_type": acct_type,
                    "department": dept,
                    "budget": budget,
                    "actual": actual,
                }
            )

    return pd.DataFrame(rows)


def main() -> None:
    out_path = Path("data") / "budget_vs_actual_2026.csv"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    df = generate_budget_actuals()
    df.to_csv(out_path, index=False)
    print(f"Saved {len(df):,} Budget vs. Actual rows to {out_path}")


if __name__ == "__main__":
    main()
