# Building the Power BI dashboard (about 1–2 hours)

The `.pbix` file has to be built in **Power BI Desktop** (free, Windows). Everything it needs is in this folder.
Build it yourself, step by step: you will be asked about it in interviews.

## 1. Load the star schema
Home → Get data → Text/CSV → load all 5 files in `star_schema/`:

| Table | Rows | Key |
|---|---|---|
| FactSales | 9,993 | one row per order line |
| DimProduct | 1,862 | Product ID |
| DimCustomer | 793 | Customer ID |
| DimGeography | 632 | Geo Key |
| DimDate | 1,826 | Date |

Check data types in Power Query: dates as Date, Sales/Profit/Discount as Decimal, **Postal Code as Text** (or the leading zeros disappear again).

## 2. Model (Model view)
Create these relationships, all **one-to-many, single direction**, dimension → fact:
- DimProduct[Product ID] → FactSales[Product ID]
- DimCustomer[Customer ID] → FactSales[Customer ID]
- DimGeography[Geo Key] → FactSales[Geo Key]
- DimDate[Date] → FactSales[Order Date]

Then select DimDate → Table tools → **Mark as date table** → Date. Sort DimDate[Month] by [Month Number].

This is a **star schema**: one fact table in the middle, dimensions around it.

## 3. Measures
Modeling → New parameter → Numeric range: name `Discount Cap`, min 0, max 0.8, increment 0.05, default 0.2.
Then add the measures in `dax_measures.dax`.

## 4. Pages
**Page 1 – Overview**
- Cards: Total Sales, Total Profit, Profit Margin, Orders, Sales YoY %
- Line chart: Total Sales and Running Total Sales by DimDate[Year Month]
- Bar charts: Total Sales and Profit Margin by Region, by Category, by Segment
- Slicers: DimDate[Year], DimGeography[Region], DimCustomer[Segment]

**Page 2 – Discount analysis**
- Discount Cap slider (the parameter)
- Cards: Margin Above Cap, % of Losses Above Cap, Cap Profit Gain, Cap Gain %
- Column chart: Profit Margin by FactSales[Discount]
- Bar chart: Total Profit by DimProduct[Sub-Category], sorted ascending (Tables, Bookcases and Supplies show as losses)
- Table: Sub-Category, Total Sales, Total Profit, Profit Above Cap

## 5. Check your numbers (cap = 20%)
| Measure | Expected |
|---|---|
| Total Sales | $2,296,919 |
| Total Profit | $286,409 |
| Margin Above Cap | −37.3% |
| % of Losses Above Cap | 88.7% |
| Cap Profit Gain | $41,796 |
| Cap Gain % | 14.6% |

If yours match, save as `Retail_Sales_Dashboard.pbix` in this folder, then take a screenshot of each page for your README and GitHub.
