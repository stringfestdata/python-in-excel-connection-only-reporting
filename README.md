# Connection-only reporting with Python in Excel

Build a category report with three Power Query connections, two Python cells, and one Region dropdown. The included data is entirely synthetic: 240 sales, 12 products, and 24 customers across four regions.

## Set up the queries

Use Excel with Python in Excel available. Open `report-starter.xlsx` and keep the **Python** sheet to the left of **Report**; Python calculations follow worksheet order.

For each CSV, choose **Data > Get Data > From File > From Text/CSV**, select the file, and choose **Transform Data**. Name the queries exactly **Sales**, **Products**, and **Customers**. If the preview shows names such as `Column1`, choose **Home > Use First Row as Headers**. Confirm these headers:

- Sales: `SaleID`, `Date`, `ProductID`, `CustomerID`, `Units`, `Revenue`, `Cost`
- Products: `ProductID`, `Product`, `Category`
- Customers: `CustomerID`, `Customer`, `Region`

Set `Revenue` and `Cost` to Decimal Number, `Units` to Whole Number, and `Date` to Date. Keep IDs and the other fields as Text. Choose **Home > Close & Load > Close & Load To**, then **Only Create Connection** for each query.

## Add two Python cells

Open `python-cells.py` in a text editor. Create a Python cell with **Formulas > Insert Python** or **Ctrl+Alt+Shift+P**, then paste the indicated block:

1. **Python!A1**: load the queries, join the tables, and calculate profit. Set the output to **Python object**.
2. **Report!B9**: filter by Region and summarize by Category. Set the output to **Excel values**.

The report fills **B9:E13**, including headers, three categories, and a Total row. Python adds the total revenue and profit before calculating Margin, so the Total margin is total profit divided by total revenue. The starter already formats Revenue and Profit as currency and Margin as a percentage.

## Try the dropdown

With **Report!B3** set to **All**, the Furniture row should show **$52,721.50 revenue**, **$17,251.50 profit**, and **32.72% margin**. Choose **North**: that row changes to **$8,143.50**, **$2,761.50**, and **33.91%**.

This short example assumes clean lookup keys: each product and customer ID appears once in its lookup table, and every sale has a match. Changing the dropdown recalculates the report when calculation is automatic. After editing a source CSV, use **Data > Refresh All** to refresh the queries.

The example uses pandas, already included in Python in Excel. It does not access Excel's Data Model, DAX measures, or CUBE functions.
