# Excel Sales Analysis Dashboard

Sales analysis project in Excel: data cleaning, Pivot Tables, charts and a KPI dashboard using real-world retail data.

![Dashboard](screenshots/dashboard.png)

## Project Overview

This project analyses 4 years (2011-2014) of global retail orders to answer one business question:

**Where does the business make money, and where does it lose it?**

I cleaned the raw data, built Pivot Tables, and created a dashboard in Excel. The dashboard shows the main KPIs and four charts.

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
- Formulas: `IF`, `ISNUMBER`, `DATE`, `YEAR`, `MONTH`, `DAY`, `LEFT`, `MID`, `RIGHT`, `VALUE`, `TEXT`, `SUM`, `COUNTA`
- Pivot Tables and PivotCharts
- Data cleaning and validation
- Dashboard design (KPI cards and charts)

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

## Dashboard

The dashboard sheet has:

- **KPI cards:** Total Sales, Total Profit, Profit Margin, Total Orders
- **Sales and Profit by Year**
- **Profit Margin by Market**
- **Sales and Profit by Category**
- **Profit by Discount Level**

## Key Insights

| KPI | Value |
|---|---|
| Total Sales | 12,642,905 |
| Total Profit | 1,469,035 |
| Profit Margin | 11.62% |
| Order lines | 51,290 |

**1. Sales and profit grew every year.** Sales went from 2,259,511 (2011) to 4,300,041 (2014), about +90%. Profit went from 248,941 to 504,166, about +103%.

**2. Technology is the strongest category. Furniture is the weakest.**

| Category | Sales | Profit | Margin |
|---|---|---|---|
| Technology | 4,744,691 | 663,779 | 13.99% |
| Office Supplies | 3,787,330 | 518,474 | 13.69% |
| Furniture | 4,110,884 | 286,782 | 6.98% |

**3. Tables is the only sub-category that loses money.** Sales 757,034, profit -64,083 (margin -8.47%). It is part of Furniture, and it pulls the Furniture margin down.

**4. EMEA has the lowest margin, Canada has the highest.**
- EMEA: 806,184 sales but only 5.45% margin.
- Canada: 66,932 sales but 26.62% margin (small market, high margin).
- APAC is the largest market (3,585,833 sales, 12.20% margin).

**5. Discounts above 20% destroy profit.**

| Discount | Sales | Profit | Margin |
|---|---|---|---|
| No discount | 6,992,734 | 1,770,695 | 25.32% |
| 1-20% | 3,719,929 | 513,022 | 13.79% |
| 21-40% | 1,083,907 | -187,271 | -17.28% |
| Over 40% | 846,335 | -627,411 | -74.13% |

Orders with no discount earn more profit (1,770,695) than the whole business (1,469,035). Every sub-category makes a profit at 0-20% discount and a loss above 20%. Tables has the biggest losses in the high-discount bands.

## Recommendations

1. **Limit discounts to 20%.** Orders with more than 20% discount lose about 814,682 in total, while they are only about 15% of sales.
2. **Review Tables pricing and discounts.** Tables is the only sub-category with a loss. Fixing it would lift the Furniture margin.
3. **Investigate EMEA.** Sales are good but the margin is half of the company average (11.62%). Check discounts and shipping cost in this market.
4. **Grow Canada carefully.** The margin is very high, but the market is small.

## Limitations

- The `sales` column in the source file is rounded to whole numbers, so very small orders can show a sales value of 0 or 1 (one row has sales = 0).
- The analysis shows patterns in the data. It does not prove the cause of each loss.

## Future Work

- Add slicers to make the dashboard interactive
- Add a monthly sales trend chart
- Add `SUMIFS`, `COUNTIFS` and `XLOOKUP` analysis
- Try Power Query for data import and cleaning

## Repository Structure

```
excel-sales-analysis-dashboard/
├── screenshots/
│   └── dashboard.png
├── Sales_Analysis.xlsx           (cleaned data, Pivot Tables, dashboard)
└── README.md
```

> GitHub cannot preview `.xlsx` files, so download `Sales_Analysis.xlsx` to open it in Excel.

## Author

**Thamindu Kavinda**

- Email: [thaminduofficial5@gmail.com](mailto:thaminduofficial5@gmail.com)
- LinkedIn: [linkedin.com/in/thamindu-kavinda](https://www.linkedin.com/in/thamindu-kavinda)
