# Copy each block into its indicated Python in Excel cell.
# Keep the Python worksheet to the LEFT of the Report worksheet.

# %% Python!A1 -- choose Python object output.
sales = xl("Sales")
products = xl("Products")
customers = xl("Customers")
data = sales.merge(products, on="ProductID").merge(customers, on="CustomerID")
data["Profit"] = data["Revenue"] - data["Cost"]
data

# %% Report!B9 -- choose Excel values output.
region = xl("Report!B3")
selected = data
if region != "All":
    selected = data[data["Region"] == region]
report = selected.groupby("Category", as_index=False)[["Revenue", "Profit"]].sum()
report.loc[len(report)] = ["Total", report["Revenue"].sum(), report["Profit"].sum()]
report["Margin"] = report["Profit"] / report["Revenue"]
report
