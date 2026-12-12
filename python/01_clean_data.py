"""
Step 1 - Clean the Superstore workbook and build the Power BI star schema.

The raw workbook has 3 sheets (Orders, Returns, People) that must be combined.
Problems fixed:
  1. Postal codes stored as numbers lost their leading zero (449 rows, New England /
     New Jersey, e.g. 6824 -> 06824). Stored back as 5-character text.
  2. One order line is an exact duplicate (Row IDs 3406/3407) -> removed.
  3. 32 Product IDs carry more than one product name -> one name per ID (the most
     frequent), so the product dimension has a unique key.
  4. Returns are listed per order, but an order has several lines -> flag every line
     of a returned order instead of joining row-to-row.

Run from the project root:  python python/01_clean_data.py
"""
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw" / "Sample - Superstore.xlsx"
CLEAN, STAR = ROOT / "data" / "clean", ROOT / "power_bi" / "star_schema"
CLEAN.mkdir(parents=True, exist_ok=True)
STAR.mkdir(parents=True, exist_ok=True)

orders = pd.read_excel(RAW, sheet_name="Orders")
returns = pd.read_excel(RAW, sheet_name="Returns")
people = pd.read_excel(RAW, sheet_name="People")
log = [("Raw order lines", len(orders))]

# 1. Postal codes -> 5-character text
short = orders["Postal Code"].astype(str).str.len() < 5
log.append(("Postal codes missing a leading zero (fixed)", int(short.sum())))
orders["Postal Code"] = orders["Postal Code"].astype(str).str.zfill(5)

# 2. Exact duplicate order lines (ignore the Row ID counter)
dup = orders.drop(columns="Row ID").duplicated()
log.append(("Duplicate order lines (removed)", int(dup.sum())))
orders = orders[~dup].copy()

# 3. One product name per Product ID
name_counts = orders.groupby("Product ID")["Product Name"].nunique()
log.append(("Product IDs with conflicting names (standardised)", int((name_counts > 1).sum())))
canonical = (orders.groupby(["Product ID", "Product Name"]).size().reset_index(name="n")
                   .sort_values(["Product ID", "n"], ascending=[True, False])
                   .drop_duplicates("Product ID").set_index("Product ID")["Product Name"])
orders["Product Name"] = orders["Product ID"].map(canonical)

# 4. Returns + regional manager
returns = returns.drop_duplicates("Order ID")
orders["Returned"] = orders["Order ID"].isin(returns["Order ID"]).map({True: "Yes", False: "No"})
orders = orders.merge(people.rename(columns={"Person": "Regional Manager"}), on="Region", how="left")
log.append(("Order lines on returned orders (flagged)", int((orders.Returned == "Yes").sum())))

# Helper columns used in the analysis
orders["Margin"] = orders.Profit / orders.Sales
orders["Discount Band"] = orders.Discount.gt(0.2).map({True: "Above 20%", False: "20% or less"})
orders["Order Year"] = orders["Order Date"].dt.year
log.append(("Clean order lines", len(orders)))

orders.to_csv(CLEAN / "orders_clean.csv", index=False)
returns.to_csv(CLEAN / "returns.csv", index=False)
people.to_csv(CLEAN / "people.csv", index=False)
pd.DataFrame(log, columns=["Check", "Rows"]).to_csv(CLEAN / "cleaning_log.csv", index=False)

# ---- Star schema for Power BI --------------------------------------------------------
dim_product = orders[["Product ID", "Product Name", "Category", "Sub-Category"]].drop_duplicates("Product ID")
dim_customer = orders[["Customer ID", "Customer Name", "Segment"]].drop_duplicates("Customer ID")
geo_cols = ["Country", "Region", "State", "City", "Postal Code", "Regional Manager"]
dim_geo = orders[geo_cols].drop_duplicates(["City", "State", "Postal Code"]).reset_index(drop=True)
dim_geo.insert(0, "Geo Key", dim_geo.index + 1)
dates = pd.date_range(orders["Order Date"].min().replace(month=1, day=1),
                      orders["Ship Date"].max().replace(month=12, day=31))
dim_date = pd.DataFrame({"Date": dates, "Year": dates.year, "Quarter": "Q" + dates.quarter.astype(str),
                         "Month Number": dates.month, "Month": dates.strftime("%b"),
                         "Year Month": dates.strftime("%Y-%m"), "Weekday": dates.strftime("%a")})
fact = orders.merge(dim_geo[["Geo Key", "City", "State", "Postal Code"]], on=["City", "State", "Postal Code"])
fact = fact[["Row ID", "Order ID", "Order Date", "Ship Date", "Ship Mode", "Customer ID", "Product ID",
             "Geo Key", "Sales", "Quantity", "Discount", "Profit", "Returned"]]

for name, df in {"FactSales": fact, "DimProduct": dim_product, "DimCustomer": dim_customer,
                 "DimGeography": dim_geo, "DimDate": dim_date}.items():
    df.to_csv(STAR / f"{name}.csv", index=False)
    print(f"  {name:13s} {len(df):>6,} rows")

print()
for check, n in log:
    print(f"  {check:52s} {n:>6,}")
