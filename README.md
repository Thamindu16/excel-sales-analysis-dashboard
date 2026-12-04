# Excel Sales Analysis Dashboard

Sales analysis project in Excel: data cleaning, Pivot Tables, slicers, charts and an interactive dashboard using real-world retail data.

![Dashboard](screenshots/1.png)
![Dashboard](screenshots/2.png)

## Project Overview

This project analyses 4 years (2011-2014) of global retail orders to answer one business question:

**Where does the business make money, and where does it lose it?**

I cleaned the raw data, built Pivot Tables, and created an interactive dashboard in Excel. The dashboard has KPI cards, five charts and three slicers (market, category, year). A second sheet lets you pick a market from a dropdown and see its numbers.

## Dataset

- **Source:** A public Superstore-style retail orders dataset (file name: `SuperStoreOrders.csv`)
- **Size:** 51,290 order lines, 21 columns
- **Period:** 2011 to 2014
- **Coverage:** 7 markets, 147 countries, 3 categories, 17 sub-categories

Main columns: order date, ship date, ship mode, customer, segment, market, country, category, sub-category, sales, quantity, discount, profit, shipping cost.

The raw CSV file is not included in this repository. The cleaned data is inside `Sales_Analysis.xlsx` (sheet `Orders_Data`).

## Tools and Skills

- Microsoft Excel (Excel for the web)
- Excel Tables and structured references (`Orders[sales]`)
- Formulas: `IF` (nested), `ISNUMBER`, `DATE`, `YEAR`, `MONTH`, `DAY`, `LEFT`, `MID`, `RIGHT`, `VALUE`, `TEXT`, `SUM`, `COUNTA`, `IFERROR`
- Conditional functions: `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`
- Lookup: `XLOOKUP`
- Pivot Tables, PivotCharts and `GETPIVOTDATA`
- Slicers connected to several Pivot Tables
- Data Validation (dropdown list)
- Conditional Formatting
- Data cleaning and validation
- Dashboard design (KPI cards, bar, column and line charts)

## Data Cleaning

1. **Imported the CSV and converted it to an Excel Table** named `Orders`. Froze the header row.
2. **Fixed mixed date formats.** The dates are in day/month/year format, but Excel read some of them as month/day (for example `3/10/2013` became 10 March instead of 3 October). Dates with a day above 12 stayed as text (`24-03-2014`). I built `order_date_clean` and `ship_date_clean` columns with one formula that handles both cases.
3. **Validated the dates.** I created `ship_days` (ship date minus order date). All values are between 0 and 7 days, so the dates are correct.
4. **Created helper columns:**
   - `order_month` and `month_name`
   - `profit_margin` = profit / sales (empty when sales = 0, to avoid `#DIV/0!`)
   - `is_loss` (Loss or Profit)
   - `discount_band` (No discount, 1-20%, 21-40%, Over 40%)
5. **Checked the totals.** Pivot Table totals match the totals calculated directly from the raw CSV file.

## Workbook Sheets

| Sheet | What it has |
|---|---|
| `Dashboard` | KPI cards, 5 charts, 3 slicers |
| `Market_Explorer` | Market dropdown with `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, and an Order ID lookup with `XLOOKUP` |
| `Orders_Data` | The cleaned `Orders` table |
| `Pivot_*` | Pivot Tables for year, month, category, market, sub-category and discount |

## Dashboard

- **KPI cards:** Total Sales, Total Profit, Profit Margin, Total Orders. They read from a Pivot Table with `GETPIVOTDATA`, so they change when you click a slicer.
- **Slicers:** market, category and year. One slicer set controls all the Pivot Tables on the dashboard.
- **Charts:**
  - Sales and Profit by Year
  - Sales and Profit by Market
  - Sales and Profit by Category
  - Profit by Discount Level
  - Monthly Sales by Year (line chart)

## Market Explorer

Pick a market in a dropdown (Data Validation). The sheet then shows:

- Total Sales, Total Profit, Order Lines and Profit Margin (`SUMIFS`, `COUNTIFS`)
- Average Discount (`AVERAGEIFS`)
- Number of Loss Orders (`COUNTIFS` with two conditions)

Below that, type an Order ID and `XLOOKUP` returns the customer name, sales and profit. It shows "Not found" when the ID does not exist.

## Key Insights

| KPI | Value |
|---|---|
| Total Sales | 12,642,905 |
| Total Profit | 1,469,035 |
| Profit Margin | 11.62% |
| Order lines | 51,290 |

**1. Sales and profit grew every year.** Sales went from 2,259,511 (2011) to 4,300,041 (2014), about +90%. Profit went from 248,941 to 504,166, about +103%.

**2. Sales are seasonal.** In every year, November and December are the strongest months and February is the weakest. Over the 4 years, December has 1,580,816 sales, November 1,551,319 and September 1,437,432. February has only 543,768.

**3. Technology is the strongest category. Furniture is the weakest.**

| Category | Sales | Profit | Margin |
|---|---|---|---|
| Technology | 4,744,691 | 663,779 | 13.99% |
| Office Supplies | 3,787,330 | 518,474 | 13.69% |
| Furniture | 4,110,884 | 286,782 | 6.98% |

**4. Tables is the only sub-category that loses money.** Sales 757,034, profit -64,083 (margin -8.47%). Its average discount is 29.07%, while the average for all orders is 14.29%. Tables makes a profit with no discount (+60,447) and with 1-20% discount (+8,011), but loses with 21-40% (-38,188) and over 40% (-94,353).

**5. EMEA has the lowest margin, Canada has the highest.**

| Market | Sales | Margin | Average discount | Loss orders |
|---|---|---|---|---|
| APAC | 3,585,833 | 12.20% | 14.88% | 29.3% |
| EU | 2,938,139 | 12.69% | 10.31% | 21.2% |
| US | 2,297,354 | 12.47% | 15.62% | 18.7% |
| LATAM | 2,164,687 | 10.24% | 13.55% | 26.2% |
| Africa | 783,776 | 11.34% | 15.67% | 22.5% |
| **EMEA** | 806,184 | **5.45%** | **19.61%** | **31.9%** |
| **Canada** | 66,932 | **26.62%** | **0.00%** | **0.0%** |

EMEA gives the biggest discounts (19.61% on average, and 32.0% of its order lines have a discount above 20%), and it has the most loss-making orders. Canada gives no discounts and has no loss-making orders.

**6. Discounts above 20% destroy profit.**

| Discount | Sales | Profit | Margin |
|---|---|---|---|
| No discount | 6,992,734 | 1,770,695 | 25.32% |
| 1-20% | 3,719,929 | 513,022 | 13.79% |
| 21-40% | 1,083,907 | -187,271 | -17.28% |
| Over 40% | 846,335 | -627,411 | -74.13% |

Orders with no discount earn more profit (1,770,695) than the whole business (1,469,035). Orders with a discount above 20% are 22.1% of all order lines but only 15.27% of sales, and they lose 814,682 in total. Every sub-category makes a profit at 0-20% discount and a loss above 20%.

## Recommendations

1. **Limit discounts to 20%.** Orders above 20% discount lose about 814,682 in total.
2. **Review Tables pricing and discounts.** Tables is the only sub-category with a loss. Fixing it would lift the Furniture margin.
3. **Investigate EMEA.** It has the highest discounts and the most loss-making orders, and its margin is half of the company average (11.62%).
4. **Grow Canada carefully.** The margin is very high and there are no discounts, but the market is small.
5. **Plan for the seasonal peak.** Prepare stock and staff for November and December.

## Limitations

- The `sales` column in the source file is rounded to whole numbers, so very small orders can show a sales value of 0 or 1 (one row has sales = 0).
- The analysis shows patterns in the data. It does not prove the cause of each loss.
- `XLOOKUP` returns the first matching row. An Order ID with several product lines shows only the first line.
- Excel for the web has no calculated fields in Pivot Tables, so the margin by market is shown in the insights table, not in a dynamic chart.

## Future Work

- Try Power Query for data import and cleaning
- Build a calculated field for profit margin in desktop Excel
- Repeat the dashboard in Power BI or Tableau

## Repository Structure

```
excel-sales-analysis-dashboard/
├── screenshots/
│   └── 1.png
    └── 2.png
├── Sales_Analysis.xlsx           (cleaned data, Pivot Tables, dashboard)
└── README.md
```

> GitHub cannot preview `.xlsx` files, so download `Sales_Analysis.xlsx` to open it in Excel.

## Author

**Thamindu Kavinda**

- Email: [thaminduofficial5@gmail.com](mailto:thaminduofficial5@gmail.com)
- LinkedIn: [linkedin.com/in/thamindu-kavinda](https://www.linkedin.com/in/thamindu-kavinda)
