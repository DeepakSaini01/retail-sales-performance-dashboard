# Retail Sales Performance Dashboard (Superstore)

Sales and profitability analysis of **Sample – Superstore** (Tableau's public sample dataset):
9,994 US retail order lines, 2014–2017, across 3 sheets (Orders, Returns, People).
Tools: **Excel (SUMIFS pivot summaries, INDEX-MATCH, charts), Power Query, Power BI (star schema, DAX), Python**.

## Business question
The company sells $2.3M a year in total but keeps only a 12.5% profit margin. Where is profit being lost, and what should change?

## Key findings
| Finding | Result |
|---|---|
| Margin on order lines discounted **above 20%** | **−37.3%** (vs +21.8% at 20% or less) |
| Share of all losses coming from those lines | **88.7%** |
| Loss-making sub-categories | **Tables, Bookcases, Supplies** |
| Profit recovered by capping discounts at 20% on those 3 | **≈ $41.8K (+14.6% profit)** |

**Recommendation:** cap discounts at 20% for Tables, Bookcases and Supplies. Assumption: capped lines
at least break even instead of losing money. Volume lost from customers who wanted the deeper discount is not modelled.

![Margin by discount](outputs/charts/01_margin_by_discount.png)
![Profit by sub-category](outputs/charts/02_profit_by_subcategory.png)

## Data cleaning
| Problem | Rows | Fix |
|---|---|---|
| Data split across 3 sheets | – | Combined: Returns flag on every line of a returned order, regional manager from People |
| Postal codes stored as numbers lost their leading zero (e.g. 6824 → 06824, New England/NJ) | 449 | Stored as 5-character text |
| Exact duplicate order line (Row IDs 3406/3407) | 1 | Removed |
| Product IDs with two different product names | 32 | Kept the most frequent name so Product ID is a unique key |

## What's in the project
```
data/raw/Sample - Superstore.xlsx     original workbook
python/01_clean_data.py               cleaning + star-schema export
python/02_build_excel.py              builds the Excel workbook
python/03_discount_analysis.py        cross-check of the findings + charts
excel/Retail_Sales_Analysis.xlsx      the Excel analysis (see below)
power_query/Orders_Clean.pq           the same cleaning in Power Query (M)
power_bi/star_schema/*.csv            FactSales + 4 dimension tables
power_bi/dax_measures.dax             all DAX measures
power_bi/BUILD_GUIDE.md               step-by-step guide to build the .pbix, with expected numbers
outputs/                              findings CSVs and charts
```

### Excel workbook
- **Summary**: KPIs and pivot summaries by region, category, segment and year (YoY growth, running total)
- **Discount_Analysis**: margin by discount level, share of losses above the cap, sub-category losses, what-if.
  The **discount cap is an input cell**: change it and everything recalculates.
- **Orders_Clean**: cleaned data as an Excel table with formula columns (Margin, Discount Band, Returned via MATCH, Regional Manager via INDEX-MATCH)
- **Cleaning_Log**: every fix and how many rows it touched

### Power BI model (star schema)
`FactSales` (9,993 lines) → `DimProduct`, `DimCustomer`, `DimGeography`, `DimDate`.
DAX measures: Sales, Profit, Margin, YoY %, YTD, running total, and a what-if discount-cap parameter.

## How to run
```bash
pip install pandas openpyxl matplotlib
python python/01_clean_data.py
python python/02_build_excel.py        # open the workbook in Excel; it calculates on open
python python/03_discount_analysis.py
```
Then follow `power_bi/BUILD_GUIDE.md` to build the dashboard in Power BI Desktop.
