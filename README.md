# Sales Analysis Dashboard | Microsoft Excel

## Problem Statement

This dashboard helps businesses understand their sales performance, financial results and transaction distribution by analyzing revenue, expenses and profit across multiple product lines, payment methods, regions, categories and departments.

It helps decision-makers identify the highest revenue-generating product lines, understand which payment methods are associated with the largest profits, monitor the relationship between business revenue and expenses, identify the regions with the highest transaction activity and compare average expenditure across departments.

The dashboard addresses these business questions:

- Which payment methods are associated with the highest total profit?
- Which product lines generate the most revenue?
- How do revenue, expenses and profit compare across business categories?
- Which regions account for the greatest number of recorded transactions?
- Which departments have the highest and lowest average expenses per transaction?

The workbook also contains additional PivotTable analyses for investigating profit by region and product line with report filters.

## Tools & Technologies Used

- Microsoft Excel
- Data filtering and validation
- PivotTables and value field settings
- SUM, COUNT and AVERAGE aggregations
- PivotCharts
- Multiple-series visualizations
- PivotTable report filters
- Hierarchical row fields and subtotals
- Drill-through-style detail analysis
- Dashboard design and descriptive analysis

This is an Excel project, not a Power BI report. The workbook uses stored transaction values and native PivotTable aggregations. It does not contain saved worksheet formulas or DAX measures.

## Dataset Overview

The dataset is stored in the **Data** worksheet. The seven PivotTables share the source range **Data!A1:L2001**.

| Attribute | Value |
|---|---:|
| Transaction records | 2,000 |
| Unique transaction IDs | 2,000 |
| Dataset columns | 12 |
| Regions | 5 |
| Product lines | 5 |
| Business categories | 5 |
| Departments | 6 |
| Customer segments | 4 |
| Payment methods | 4 |
| Earliest transaction date | 1 January 2022 |
| Latest transaction date | 31 December 2023 |

The unit of analysis is one transaction record. No currency symbol is assumed because the dataset does not establish a specific currency.

### Data Dictionary

| Column | Field Name | Description |
|---|---|---|
| A | Transaction_ID | Unique transaction identifier |
| B | Transaction_Date | Date associated with the transaction |
| C | Revenue | Recorded revenue |
| D | Expenses | Recorded transaction expenses |
| E | Profit | Revenue remaining after expenses |
| F | Category | Business category: HR, Marketing, Operations, R&D or Sales |
| G | Region | Geographic region |
| H | Department | Finance, HR, IT, Marketing, Operations or Sales |
| I | Product_Line | Product line associated with the transaction |
| J | Customer_Segment | B2B, B2C, Enterprise or SMB |
| K | Payment_Method | Bank Transfer, Cash, Credit Card or PayPal |
| L | Discount | Recorded discount rate |

Category and Department are separate fields in this dataset. They should not be treated as equivalent merely because some labels occur in both.

## Workbook Structure

The workbook contains nine worksheets, including two hidden analysis worksheets.

| Worksheet | Role |
|---|---|
| Dashboard | Consolidated dashboard with five distinct PivotCharts |
| Pivot 1 - Bar Chart | Profit by payment method |
| Pivot 2 - Column Chart | Revenue by product line |
| Pivot 3 - Line Chart | Revenue, expenses and profit by category |
| Pivot 4 - Area Chart | Transaction counts by region |
| Pivot 5 - Pie Chart | Average expenses by department |
| Data | Source transaction dataset |
| Sheet2 (hidden) | Two additional filtered profit PivotTables |
| Sheet4 (hidden) | A 53-record detailed subset for Europe and Clothing |

The five supporting chart worksheets and five corresponding dashboard charts make ten chart objects. There are seven PivotTables: five supporting the dashboard and two in the hidden Sheet2.

## Steps Followed

### Step 1: Import and Organize the Data

- Organize the transaction records into the Data worksheet using descriptive column headers.
- Use the range Data!A1:L2001 as a common PivotTable source.
- Enable AutoFilter for source-data exploration.
- Use appropriate numeric fields for revenue, expense, profit and discount analysis.

### Step 2: Perform Data Validation

The submitted workbook was checked for the following conditions:

- All 2,000 Transaction_ID values are unique.
- There are no empty values in the 12 populated source columns.
- All 2,000 stored profit values equal their corresponding revenue minus expenses.
- Discount values range between 0% and 29%.
- The source period extends from 1 January 2022 to 31 December 2023.
- The saved chart values and PivotTable results reconcile with the source dataset.

These checks establish the condition of the supplied workbook; the earlier data-cleaning workflow is not independently recorded.

### Step 3: Verify Profit Calculation

The Profit field appears as a stored value in column E rather than an Excel worksheet formula.

The verified calculation logic is:

~~~excel
=C2-D2
~~~

Where C2 is Revenue and D2 is Expenses.

For the first transaction:

~~~excel
=42532-18537
~~~

**Profit = 23,995**

This relationship holds for every transaction in the source dataset. If rebuilding the Profit column with Excel formulas, the equivalent expression can be filled down through E2001.

A negative result indicates an individual loss-making transaction. Negative profits are retained in aggregate profit calculations rather than discarded.

### Step 4: Format the Discount Field

The Discount field contains decimal rates formatted as percentages in the source data.

For example, 0.09 represents 9%.

The dataset already provides revenue and profit values, and no formula establishes whether revenue is before or after discount. Therefore, the discount should not be subtracted from revenue again without clarifying the source business rule.

### Step 5: Develop PivotTables for Profit Analysis

The workbook contains two additional PivotTables on hidden Sheet2.

| PivotTable | Rows | Columns | Values | Report filters |
|---|---|---|---|---|
| PivotTable1 | Region | Product_Line | SUM of Profit | Customer_Segment, Department |
| PivotTable2 | Region, Product_Line | None | SUM of Profit | Payment_Method |

These summaries support cross-dimensional profit comparisons, report filtering, region-level subtotals and product-line detail.

### Step 6: Create the Five Dashboard PivotTables

| PivotTable | Row field | Values | Aggregation |
|---|---|---|---|
| PivotTable3 | Payment_Method | Profit | SUM |
| PivotTable4 | Product_Line | Revenue | SUM |
| PivotTable5 | Category | Revenue, Expenses, Profit | SUM for each |
| PivotTable6 | Region | Transaction_ID | COUNT |
| PivotTable7 | Department | Expenses | AVERAGE |

The PivotTables draw on the same source range, allowing consistent results across different analytical dimensions.

### Step 7: Create and Configure PivotCharts

Five distinct charts were created:

- Clustered column chart: Total Profit by Payment Methods.
- Clustered horizontal bar chart: Total Revenue by Product Line.
- Multi-series line chart: Revenue, Expenses and Profit by Category.
- Area chart: Number of Transactions by Region.
- Pie chart: Average Expenses by Department.

Although the first two worksheet names say Bar Chart and Column Chart respectively, the actual saved chart orientations are a vertical column chart and a horizontal bar chart. This documentation follows the visual configuration rather than the worksheet naming alone.

### Step 8: Assemble the Sales Dashboard

The five charts are consolidated on the Dashboard worksheet under the title **Sales Analysis Dashboard**. Gridlines are disabled on the dashboard for a cleaner presentation.

The source records and supporting PivotTables remain on their own worksheets.

### Step 9: Configure Filters and Detail Analysis

The workbook uses PivotTable report filters on hidden Sheet2. The original dashboard itself contains no saved slicer or timeline objects. Filtering can be performed through appropriate Excel PivotTable controls.

The hidden Sheet4 contains a 53-transaction source subset for Europe and Clothing, consistent with a detail extraction for a specific region and product line. Its creation method cannot be confirmed from the saved workbook.

### Step 10: Validate the Report

The data and saved chart results were independently checked against the source records. Revenue, expenses, profit, transaction counts and department averages reconcile with the underlying dataset.

## Excel Formulas & Analytical Measures

The following formulas explain the equivalent calculations behind the analysis. The source workbook contains no saved worksheet formulas; actual dashboard results are produced by PivotTables. These formulas are provided as documented equivalents or additional useful summary checks, not as original saved cells or DAX measures.

### 1. Total Revenue

~~~excel
=SUM(Data!C2:C2001)
~~~

**Result: 53,965,575**

Calculates revenue across all transactions.

### 2. Total Expenses

~~~excel
=SUM(Data!D2:D2001)
~~~

**Result: 33,472,046**

Calculates total recorded expenditure.

### 3. Total Profit

~~~excel
=SUM(Data!E2:E2001)
~~~

An equivalent calculation is:

~~~excel
=SUM(Data!C2:C2001)-SUM(Data!D2:D2001)
~~~

**Result: 20,493,529**

Both expressions return the same result because each stored profit has been verified against revenue minus expenses.

### 4. Total Transaction Count

~~~excel
=COUNTA(Data!A2:A2001)
~~~

**Result: 2,000**

Transaction_ID is a text field such as TXN0001; COUNTA is the appropriate worksheet equivalent of the PivotTable's Count of Transaction_ID. The IDs are all unique and nonempty.

### 5. Average Expenses per Transaction

~~~excel
=AVERAGE(Data!D2:D2001)
~~~

**Result: 16,736.02**

This matches the grand total of the department average-expenses PivotTable. Each transaction has equal weight.

### 6. Profit Margin (Additional Analytical Metric)

~~~excel
=IF(SUM(Data!C2:C2001)<>0,
    SUM(Data!E2:E2001)/SUM(Data!C2:C2001),"")
~~~

**Result: 37.98%**

When formatted as a percentage, this measures the proportion of aggregate revenue remaining after recorded expenses. It is a revenue-weighted overall margin, not an unweighted mean of transaction-level margins.

### 7. Average Revenue per Transaction (Additional Metric)

~~~excel
=AVERAGE(Data!C2:C2001)
~~~

**Result: 26,982.79**

### 8. Average Profit per Transaction (Additional Metric)

~~~excel
=AVERAGE(Data!E2:E2001)
~~~

**Result: 10,246.76**

### 9. Profit by Payment Method

Example: Cash payments.

~~~excel
=SUMIF(Data!K2:K2001,"Cash",Data!E2:E2001)
~~~

**Result: 9,013,666**

The actual PivotTable groups SUM of Profit by Payment_Method.

### 10. Revenue by Product Line

Example: Healthcare.

~~~excel
=SUMIF(Data!I2:I2001,"Healthcare",Data!C2:C2001)
~~~

**Result: 21,863,582**

The actual PivotTable groups SUM of Revenue by Product_Line.

### 11. Revenue, Expenses and Profit by Category

Example: R&D.

~~~excel
=SUMIF(Data!F2:F2001,"R&D",Data!C2:C2001)
=SUMIF(Data!F2:F2001,"R&D",Data!D2:D2001)
=SUMIF(Data!F2:F2001,"R&D",Data!E2:E2001)
~~~

| Metric | Result |
|---|---:|
| Revenue | 22,711,986 |
| Expenses | 14,381,610 |
| Profit | 8,330,376 |

The actual PivotTable displays three SUM aggregations side by side.

### 12. Transactions by Region

Example: Africa.

~~~excel
=COUNTIF(Data!G2:G2001,"Africa")
~~~

**Result: 818**

The actual PivotTable counts Transaction_ID grouped by Region.

### 13. Average Expenses by Department

Example: HR.

~~~excel
=AVERAGEIF(Data!H2:H2001,"HR",Data!D2:D2001)
~~~

**Result: 17,351.54**

The actual PivotTable groups AVERAGE of Expenses by Department.

### 14. Profitable and Loss-Making Transactions (Additional Analysis)

~~~excel
=COUNTIF(Data!E2:E2001,">0")
=COUNTIF(Data!E2:E2001,"<0")
~~~

| Result | Transactions | Share |
|---|---:|---:|
| Positive profit | 1,463 | 73.15% |
| Negative profit | 537 | 26.85% |
| Zero profit | 0 | 0.00% |

The dashboard measures net profit inclusive of these negative transactions.

### 15. Profit by Region and Product Line

Example: Europe and Clothing.

~~~excel
=SUMIFS(Data!E2:E2001,Data!G2:G2001,"Europe",
        Data!I2:I2001,"Clothing")
~~~

**Result: 623,799 across 53 transactions, before additional report filters.**

This is the complete subset represented by the hidden Sheet4. Extra PivotTable report filters can change the result.

### 16. Average Transaction Discount (Additional Metric)

~~~excel
=AVERAGE(Data!L2:L2001)
~~~

**Result: 14.54%**

This is an unweighted average of recorded transaction discount rates, not the percentage of total revenue discounted.

## Visualizations

### [1] Total Profit by Payment Methods

**Chart type:** Clustered column chart

**Worksheet:** Pivot 1 - Bar Chart

**PivotTable:** PivotTable3 (A5:B10)

- X-axis: Payment_Method
- Y-axis: SUM of Profit
- Aggregation: SUM of stored Profit values

| Payment method | Total profit | Share of total profit |
|---|---:|---:|
| Bank Transfer | 3,629,433 | 17.71% |
| Cash | 9,013,666 | 43.98% |
| Credit Card | 5,030,165 | 24.55% |
| PayPal | 2,820,265 | 13.76% |
| **Total** | **20,493,529** | **100.00%** |

**Purpose:** Compare aggregate profitability associated with different payment methods.

**Insight:** Cash is associated with the greatest aggregate profit, followed by Credit Card. PayPal has the lowest aggregate profit. A high total does not establish that the payment method causes higher profitability; transaction volume and transaction mix differ.

### [2] Total Revenue by Product Line

**Chart type:** Clustered horizontal bar chart

**Worksheet:** Pivot 2 - Column Chart

**PivotTable:** PivotTable4 (A3:B9)

- Category axis: Product_Line
- Value axis: SUM of Revenue

| Product line | Revenue | Share of revenue |
|---|---:|---:|
| Clothing | 8,585,057 | 15.91% |
| Electronics | 10,199,670 | 18.90% |
| Furniture | 5,496,803 | 10.19% |
| Healthcare | 21,863,582 | 40.51% |
| Software | 7,820,463 | 14.49% |
| **Total** | **53,965,575** | **100.00%** |

**Purpose:** Identify the product lines making the greatest contributions to recorded revenue.

**Insight:** Healthcare is the largest revenue contributor, generating 21,863,582, approximately 40.51% of total revenue. Furniture contributes the least. Revenue is not equivalent to profit; expenses also affect overall financial performance.

### [3] Total Revenue, Expenses and Profit by Category

**Chart type:** Multi-series line chart

**Worksheet:** Pivot 3 - Line Chart

**PivotTable:** PivotTable5 (A3:D9)

- X-axis: Category
- Series 1: SUM of Revenue
- Series 2: SUM of Expenses
- Series 3: SUM of Profit

| Category | Revenue | Expenses | Profit |
|---|---:|---:|---:|
| HR | 5,399,448 | 3,247,742 | 2,151,706 |
| Marketing | 8,755,912 | 5,417,002 | 3,338,910 |
| Operations | 7,058,076 | 4,291,785 | 2,766,291 |
| R&D | 22,711,986 | 14,381,610 | 8,330,376 |
| Sales | 10,040,153 | 6,133,907 | 3,906,246 |
| **Total** | **53,965,575** | **33,472,046** | **20,493,529** |

**Purpose:** Compare revenue, expenditure and resulting profit across each recorded business category.

**Insight:** R&D has the highest total revenue, expenses and profit. HR has the lowest value for each of the three metrics. Although a line chart is used, the x-axis contains categories, not dates. Connecting lines do not represent chronological trends; a grouped column chart would be an alternative for categorical comparison.

The underlying Category field is distinct from Department.

### [4] Number of Transactions by Region

**Chart type:** Area chart

**Worksheet:** Pivot 4 - Area Chart

**PivotTable:** PivotTable6 (A3:B9)

- Category axis: Region
- Values: COUNT of Transaction_ID

| Region | Transactions | Share |
|---|---:|---:|
| Africa | 818 | 40.90% |
| Asia-Pacific | 258 | 12.90% |
| Europe | 314 | 15.70% |
| North America | 411 | 20.55% |
| South America | 199 | 9.95% |
| **Total** | **2,000** | **100.00%** |

**Purpose:** Identify the geographic distribution of recorded sales transactions.

**Insight:** Africa accounts for 818 transactions, or 40.90% of all transaction records. North America ranks second. South America has the lowest transaction count.

An area chart connects discrete region categories; it is a category comparison, not a geographic map or time series. A bar chart is an alternative for more precise categorical comparisons.

### [5] Average Expenses by Department

**Chart type:** Pie chart

**Worksheet:** Pivot 5 - Pie Chart

**PivotTable:** PivotTable7 (A3:B10)

- Categories: Department
- Values: AVERAGE of Expenses

| Department | Average expenses per transaction |
|---|---:|
| Finance | 15,749.48 |
| HR | 17,351.54 |
| IT | 16,810.53 |
| Marketing | 16,478.30 |
| Operations | 17,174.34 |
| Sales | 16,627.72 |
| **Overall transaction-level average** | **16,736.02** |

**Purpose:** Compare average recorded transaction expenses across departments.

**Insight:** HR has the highest average expenses, followed by Operations. Finance has the lowest average expenses. This does not mean HR has the highest aggregate expenditure: transaction counts differ by department.

**Interpretation note:** Pie slices represent proportions of the sum of department averages, not shares of aggregate expenditure. Averages are non-additive; a horizontal bar chart would communicate their differences more accurately. The actual saved pie chart is documented here without modifying the workbook.

The overall average of 16,736.02 is calculated from all 2,000 underlying transactions, not the simple mean of six department averages.

## Additional PivotTable Analysis & Report Filters

### [1] Profit Matrix by Region and Product Line

**Location:** Sheet2, A4:G11 (hidden worksheet)

- Rows: Region
- Columns: Product_Line
- Values: SUM of Profit
- Filters: Customer_Segment and Department

The saved report filter selections are Department = HR and Customer_Segment = SMB, B2B and Enterprise (excluding B2C).

| Region | Filtered profit |
|---|---:|
| South America | 107,451 |
| Asia-Pacific | 138,297 |
| Europe | 194,804 |
| North America | 348,537 |
| Africa | 587,090 |
| **Total** | **1,376,179** |

For example, an equivalent formula for the Europe/Healthcare cell under those saved filters is:

~~~excel
=SUMIFS(Data!E2:E2001,Data!G2:G2001,"Europe",
        Data!I2:I2001,"Healthcare",Data!H2:H2001,"HR",
        Data!J2:J2001,"<>B2C")
~~~

**Result: 114,411**

The filter criteria apply to the current dataset, whose four customer segments are all populated.

The matrix contains negative profits in some cells, such as Furniture in South America (-40,516), showing how particular filtered region-product combinations can be loss-making.

### [2] Hierarchical Profit Analysis by Region and Product Line

**Location:** Sheet2, A15:C46 (hidden worksheet)

- Rows: Region followed by Product_Line
- Values: SUM of Profit
- Filter: Payment_Method

The saved filter includes Bank Transfer and Cash, excluding Credit Card and PayPal.

| Region | Filtered profit |
|---|---:|
| Asia-Pacific | 1,260,184 |
| South America | 1,382,850 |
| Europe | 2,275,492 |
| North America | 2,372,381 |
| Africa | 5,352,192 |
| **Total** | **12,643,099** |

The grand total reconciles to the sum of the two selected payment-method profits: 3,629,433 + 9,013,666.

The nested row fields display product-level profit with region-level subtotals, enabling the user to examine an aggregate result and its underlying category breakdown.

### [3] Detailed Transaction Subset

The hidden Sheet4 contains the 53 transactions matching Europe and Clothing, totaling 623,799 in profit. All 53 rows match source records. This detail subset provides transaction-level information for deeper inspection. It is separate from the filtered profit matrix, and the workbook does not establish exactly how the subset was originally created.

## Dashboard Snapshot

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/faf9f9e3-4981-4202-9f7d-e861c8157e51" />

## Dashboard Snapshot

## Snapshot 1

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/95341622-3b1c-4105-ac02-26302022a0cc" />

## Snapshot 2 

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/897008fd-f391-4722-bf01-53c638932703" />

## Snapshot 3

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/2a007e5d-7052-47b7-b4c0-abcb4f832e00" />

## Snapshot 4

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/11d9def7-e4b6-47f1-8813-fb0d8a3f3f2e" />

## Snapshot 5

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/09db0dcc-7615-4664-a03b-50ae1d76e6b2" />

## Data Snapshot

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/c5eabe79-b765-4e32-8011-28ad7999a5c4" />

## Insights

The following insights refer to all 2,000 source transactions unless explicitly identified as filtered.

### [1] Overall Sales and Financial Performance

| Metric | Result |
|---|---:|
| Total transactions | 2,000 |
| Total revenue | 53,965,575 |
| Total expenses | 33,472,046 |
| Total profit | 20,493,529 |
| Overall profit margin | 37.98% |
| Average revenue per transaction | 26,982.79 |
| Average profit per transaction | 10,246.76 |
| Average expenses per transaction | 16,736.02 |

The business recorded positive aggregate profit, but 537 individual transactions were loss-making. These records warrant additional investigation.

### [2] Product-Level Performance

| Product line | Transactions | Revenue | Profit |
|---|---:|---:|---:|
| Clothing | 320 | 8,585,057 | 2,924,461 |
| Electronics | 386 | 10,199,670 | 3,782,643 |
| Furniture | 199 | 5,496,803 | 2,171,890 |
| Healthcare | 808 | 21,863,582 | 8,548,972 |
| Software | 287 | 7,820,463 | 3,065,563 |

Healthcare has the largest transaction count, total revenue and total profit among product lines. Furniture has the smallest revenue and profit totals, but its overall profit margin (39.51%) is higher than Healthcare's (39.10%).

### [3] Regional Performance

| Region | Transactions | Revenue | Profit |
|---|---:|---:|---:|
| Africa | 818 | 22,323,937 | 8,751,137 |
| Asia-Pacific | 258 | 6,601,298 | 2,357,239 |
| Europe | 314 | 8,659,076 | 3,319,282 |
| North America | 411 | 10,866,328 | 3,916,884 |
| South America | 199 | 5,514,936 | 2,148,987 |

Africa leads the recorded dataset across the three metrics. These transaction records do not necessarily represent the entire market or establish market share.

### [4] Customer Segment Analysis (Additional Analysis)

| Segment | Transactions | Revenue | Profit |
|---|---:|---:|---:|
| B2B | 475 | 12,946,988 | 5,068,638 |
| B2C | 383 | 10,685,650 | 4,386,273 |
| Enterprise | 282 | 7,514,704 | 2,757,257 |
| SMB | 860 | 22,818,233 | 8,281,361 |

SMB accounts for the largest number of transactions and the greatest total revenue and profit. B2C has the highest overall margin among segments (41.05%). The customer-level figures represent segment-level transaction aggregations, not unique customer counts.

### [5] Annual Sales Performance (Additional Analysis)

| Year | Transactions | Revenue | Expenses | Profit |
|---|---:|---:|---:|---:|
| 2022 | 993 | 26,806,148 | 16,785,444 | 10,020,704 |
| 2023 | 1,007 | 27,159,427 | 16,686,602 | 10,472,825 |

The dataset covers both calendar years. Revenue and profit were higher in 2023, while total recorded expenses were lower. This comparison is derived from the dataset and is not a saved dashboard time-series chart.

## How to Use the Workbook

1. Open the workbook in Microsoft Excel Desktop.
2. Navigate to Dashboard to inspect the five visualizations.
3. Open the chart worksheets to examine each underlying PivotTable.
4. Unhide Sheet2 if you want to explore the two additional report-filtered profit summaries.
5. Change available PivotTable filters and refresh the relevant results as needed.
6. Unhide Sheet4 to review the saved transaction-level subset for Europe and Clothing.
7. For newly appended source records, extend the PivotTable source range or use a structured Excel Table and update the PivotTables before refreshing.
8. Use Data > Refresh All to update the PivotTables and charts.

The existing source range is fixed at Data!A1:L2001. Refreshing alone may not include records appended outside this range. The detail subset in Sheet4 is stored as values and should not be assumed to update automatically when filters change.

## Skills Demonstrated

- Data validation and source-to-report reconciliation
- Excel PivotTable SUM, COUNT and AVERAGE aggregation
- Hierarchical PivotTables and subtotals
- Report filters and multidimensional profit analysis
- Column charts and horizontal bar charts
- Multi-series line charts, area charts and pie charts
- Revenue, expense and profit analysis
- Profit margin calculation and interpretation
- Transaction-level detail exploration
- Dashboard design and analytical storytelling

## Future Enhancements

- Add dedicated KPI cards for revenue, expenses, profit, margin and transaction counts.
- Add connected slicers for Region, Product_Line, Customer_Segment and Payment_Method.
- Add a date timeline and monthly/yearly sales-trend analysis.
- Convert the fixed data range into an Excel Table to simplify future refreshes.
- Replace non-additive average-expense pie slices with a bar chart.
- Add explicit profit margin and loss-making transaction visuals.
- Use a geographically appropriate or bar-chart visualization for regional comparisons.
- Clarify the currency and discount treatment with the source owner if available.

These are proposed enhancements, not features claimed to exist in the current dashboard.

## Repository Structure

~~~text
Sales-Analysis-Dashboard/
├── README.md
├── Sales Analysis Dashboard.xlsx
└── Screenshots/
    └── Sales_Analysis_Dashboard.png 
~~~

The screenshot path is a placeholder for a visual to be uploaded separately.

## Conclusion

The Sales Analysis Dashboard illustrates how Microsoft Excel can transform a transactional dataset into a compact analytical report. Through seven PivotTables, five distinct dashboard visualizations and additional filtered summaries, the workbook enables meaningful comparisons of revenue, expenses, profit, transaction distribution and department expenditure.

The project provides a foundation for business performance reporting and future expansion into more advanced time-series analysis and interactive filtering.

---

**Author:** Preetham Chinthakindi

**Tools:** Microsoft Excel | PivotTables | PivotCharts | Data Analysis | Dashboard Reporting
