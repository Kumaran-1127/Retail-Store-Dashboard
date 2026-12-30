# Retail Store Dashboard

An Excel project that analyses retail sales transactions from 2024 using pivot tables, pivot charts, slicers and conditional formatting.

**File:** `Srikumaran_Retail Store Dashboard.xlsx`

## Objective

To turn raw sales records into a summary that shows:

- how profit changes from month to month
- which products sell the most and earn the most
- how sales break down by salesperson, state and payment method

## Key figures

| Measure | Value |
|---|---|
| Transactions | 30 |
| Period | 19 January 2024 to 22 December 2024 |
| Units sold | 335 |
| Total sales | 110,790 |
| Total profit | 38,151.32 |
| Overall profit margin | 34.4% |
| Average sales per transaction | 3,693 |
| States covered | 30 |

## Workbook structure

| Sheet | Purpose |
|---|---|
| **Dashboard** | Title and three pivot charts (line, pie, bar) |
| **Sales Sheet** | The 30 source records |
| **Conditional Formatting** | A detailed pivot table with data bars, icons and colour scales |
| **Pivot Table** | Summary pivot tables, the monthly profit pivot and two slicers |
| **Chart** | A second set of the line, pie and bar charts |

## Data dictionary (Sales Sheet)

| Column | Description |
|---|---|
| Date | Date of the transaction |
| Product | Product A, B, C or D |
| Sales Quantity | Units sold |
| Sales Price | Price per unit |
| Total Sales | Quantity × price (stored as a value) |
| State | US state where the sale took place |
| Salesperson | Person who made the sale |
| Payment Method | Cash, Credit Card or Online Payment |
| Profit | Profit on the transaction (stored as a value) |
| MONTH | Short month name, derived from Date |

The MONTH column uses one dynamic array formula in `J2`, which fills `J2:J31`:

```
=TEXT(A2:A31,"mmm")
```

## Excel features used

**Pivot tables**

- A detailed breakdown by date, product, salesperson, payment method and state, with sums of quantity, price, sales and profit.
- A smaller breakdown by date, product and payment method, with sums of quantity and price.
- A listing of product, state, salesperson and payment method combinations.
- Monthly profit (`Pivot Table!A252:B265`), which feeds all the charts.

**Charts**

- Line chart: the trend in monthly profit.
- Pie chart: each month’s share of annual profit.
- Bar chart: comparison of profit between months.

**Slicers**

- `MONTH` and `Profit` slicers on the Pivot Table sheet are connected to the monthly profit pivot, so their selections also filter the charts.

**Conditional formatting**

- Icon arrows on Sum of Sales Price.
- Data bars on Sum of Total Sales.
- A colour scale on Sum of Profit.

## Insights

### Products

| Product | Units | Sales | Profit | Share of profit |
|---|---|---|---|---|
| Product D | 124 | 42,950 | 15,538.06 | 40.7% |
| Product C | 82 | 27,860 | 9,461.44 | 24.8% |
| Product B | 78 | 21,736 | 7,355.37 | 19.3% |
| Product A | 51 | 18,244 | 5,796.45 | 15.2% |

Product D leads on units, sales and profit.

### Months

- September had the highest profit (5,157.80), followed by May (4,466.65).
- July had the lowest profit (1,613.70).
- October sold the most units (51), but its profit (3,051.68) was below the monthly average of about 3,179.

### Payment methods

| Method | Sales | Profit |
|---|---|---|
| Cash | 42,418 | 12,924.15 |
| Credit Card | 37,282 | 12,869.95 |
| Online Payment | 31,090 | 12,357.22 |

Cash brought in the most sales, while profit was nearly even across the three methods.

### Salespeople

James had the highest sales (10,757), while Sophia had the highest profit (3,865.89).

With only 30 transactions, treat these patterns as descriptive rather than as reliable trends.

## How to use

1. Open the file in desktop Microsoft Excel. Microsoft 365 or Excel 2021 and later is recommended for the dynamic array formula.
2. Start on the **Dashboard** sheet.
3. To filter by month, go to **Pivot Table** and use the `MONTH` slicer.
4. After changing data, choose **Data → Refresh All**.
5. If you add rows, extend the `MONTH` formula and check each pivot table’s source range, as some are fixed to 30 records.

## Known limitations and possible improvements

- Two state names are misspelled in the data: `lowa` (should be `Iowa`) and `New Hamsphire` (should be `New Hampshire`).
- All charts are titled “Sales Chart” but show **profit**. “Monthly Profit” would be clearer.
- The slicers are on the Pivot Table sheet. Placing them on the Dashboard would make filtering easier.
- A Product or State slicer would be more useful than the Profit slicer.
- The conditional formatting stops at row 146, although the pivot table extends to row 152. It also includes subtotal rows, which affects the scaling.
- Sum of Sales Price adds up unit prices, which has little business meaning. An average would be better.
- Total Sales could be a formula so that it updates with quantity and price.

## Author

Srikumaran
