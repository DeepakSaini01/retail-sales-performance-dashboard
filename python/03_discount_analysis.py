"""
Step 3 - Reproduce the discount findings in Python (cross-check for the Excel and Power BI
numbers) and save charts.

Run from the project root (after step 1):  python python/03_discount_analysis.py
"""
from pathlib import Path
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs"
(OUT / "charts").mkdir(parents=True, exist_ok=True)
df = pd.read_csv(ROOT / "data" / "clean" / "orders_clean.csv")
CAP = 0.20

above = df.Discount > CAP
total_profit = df.Profit.sum()
losses = df.Profit < 0

summary = {
    "Total sales": df.Sales.sum(),
    "Total profit": total_profit,
    "Margin, lines above 20% discount": df[above].Profit.sum() / df[above].Sales.sum(),
    "Margin, lines at or below 20%": df[~above].Profit.sum() / df[~above].Sales.sum(),
    "Share of all losses from lines above 20%": df[above & losses].Profit.sum() / df[losses].Profit.sum(),
}
sub = df.groupby("Sub-Category").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum")).sort_values("Profit")
sub["Profit above cap"] = df[above].groupby("Sub-Category").Profit.sum()
sub = sub.fillna(0)
loss_subs = sub[sub.Profit < 0].index.tolist()
gain = -sub.loc[loss_subs, "Profit above cap"].sum()
summary["Loss-making sub-categories"] = ", ".join(loss_subs)
summary["Estimated profit gain from 20% cap"] = gain
summary["Gain as % of total profit"] = gain / total_profit

for k, v in summary.items():
    if isinstance(v, str):
        print(f"  {k:45s} {v}")
    elif abs(v) < 1:
        print(f"  {k:45s} {v:8.1%}")
    else:
        print(f"  {k:45s} ${v:,.0f}")
pd.Series(summary).to_csv(OUT / "discount_findings.csv", header=["value"])
sub.to_csv(OUT / "subcategory_profit.csv")

by_disc = df.groupby("Discount").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"))
by_disc["Margin"] = by_disc.Profit / by_disc.Sales
by_disc.to_csv(OUT / "margin_by_discount.csv")

# ---- Charts -------------------------------------------------------------------------
BLUE, ORANGE, INK2 = "#257de0", "#f47230", "#666666"
plt.rcParams.update({"font.size": 11, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": "#cccccc", "xtick.color": INK2, "ytick.color": INK2,
                     "axes.labelcolor": INK2, "axes.titleweight": "bold", "axes.titlesize": 13})

fig, ax = plt.subplots(figsize=(9, 4.2))
colors = [BLUE if d <= CAP else ORANGE for d in by_disc.index]
ax.bar([f"{d:.0%}" for d in by_disc.index], by_disc.Margin * 100, color=colors, width=0.65)
ax.axhline(0, color="#999999", lw=1)
ax.set_ylabel("Profit margin (%)")
ax.set_xlabel("Discount")
ax.set_title("Every discount level above 20% runs at a loss")
fig.tight_layout()
fig.savefig(OUT / "charts" / "01_margin_by_discount.png", dpi=150)
plt.close(fig)

fig, ax = plt.subplots(figsize=(8, 5.5))
colors = [ORANGE if p < 0 else BLUE for p in sub.Profit]
ax.barh(sub.index, sub.Profit / 1e3, color=colors, height=0.65)
ax.axvline(0, color="#999999", lw=1)
ax.set_xlabel("Profit ($ thousands)")
ax.set_title("Tables, Bookcases and Supplies lose money overall")
fig.tight_layout()
fig.savefig(OUT / "charts" / "02_profit_by_subcategory.png", dpi=150)
plt.close(fig)
print("\nCharts saved to", OUT / "charts")
