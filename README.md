# Connection-only reporting with Python in Excel

Build a small sales report from three Power Query connections, using the pandas library already included in Python in Excel. The data is entirely synthetic: 240 sales from January through June 2026, 12 products, and 24 customers across four regions.

## Files

- `report-starter.xlsx`: worksheet controls and space for your Python calculations and report.
- `sales.csv`, `products.csv`, `customers.csv`: the three source tables.
- `python-cells.py`: five code blocks to copy into Python cells.

## Set up the queries

Use a supported Microsoft 365 version of Excel with Python in Excel available. Open `report-starter.xlsx` and keep the **Python** sheet to the left of **Report**; Python calculations follow worksheet order.

For each CSV, choose **Data > Get Data > From File > From Text/CSV**, select the file, and choose **Transform Data**. Name the queries exactly **Sales**, **Products**, and **Customers**. If the preview shows generic names such as `Column1`, choose **Home > Use First Row as Headers** before loading. Verify that Products has `ProductID`, `Product`, and `Category`, and Customers has `CustomerID`, `Customer`, and `Region`.

Set `Date` to Date, `Units` to Whole Number, and `Revenue` and `Cost` to Decimal Number. Keep IDs and the remaining fields as Text.

Choose **Home > Close & Load > Close & Load To**, then **Only Create Connection** for each query. The exercise does not need raw data worksheets or an Excel Data Model.

## Add the Python calculations

Open `python-cells.py` in a text editor. Copy each block into the indicated cell, using **Formulas > Insert Python** or **Ctrl+Alt+Shift+P** to create a Python cell. Paste the Python code, not an Excel `=PY(...)` formula. Complete the blocks in this order:

| Cell | Purpose | Output type |
| --- | --- | --- |
| Python!A1 | Read the queries and join the tables | Python object |
| Python!A3 | Define `sales_report()` | Python object |
| Python!A5 | Read the report controls | Python object |
| Report!B9 | Calculate overall totals | Excel values |
| Report!B14 | Calculate totals by category | Excel values |

The last two results spill into the worksheet. Leave room around them. Format their Revenue and Profit columns as currency and their Margin columns as percentages.

## Try the report

The controls are **Report!B3** for Region, **B4** for the start date, and **B5** for the end date. The dates are inclusive. With **All**, **January 1, 2026**, and **June 30, 2026**, the report should show **$94,275.25 revenue**, **$30,346.25 profit**, and **32.19% margin**. Change Region to **North**: revenue becomes **$15,787.50**, profit **$4,998.80**, and margin **31.66%**.

Both outputs call the same function. Margin is total profit divided by total revenue; a period with zero revenue shows `n.a.` for margin. The joins check that product and customer IDs are unique in their lookup tables and that each sale finds a matching product and customer.

Changing a worksheet control recalculates the report when calculation is automatic. After changing a source CSV, use **Data > Refresh All** to refresh the Power Query connections, then allow Python to recalculate.

This is a pandas reporting pattern, not an interface to Excel's Data Model. It does not read DAX measures, define model relationships, or provide CUBE functions.
