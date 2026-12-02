# Copy each block into its own Python in Excel cell.
# Use Ctrl+Alt+Shift+P to create a Python cell; do not run this as a local script.
# Keep the Python worksheet to the LEFT of the Report worksheet.
# pandas is already available as pd in Python in Excel.

# %% Python!A1 -- load and combine the connection-only Power Query tables.
sales = xl("Sales").copy()
products = xl("Products")
customers = xl("Customers")

sales["Date"] = pd.to_datetime(sales["Date"])

data = (
    sales
    .merge(products, on="ProductID", how="left", validate="many_to_one")
    .merge(customers, on="CustomerID", how="left", validate="many_to_one")
)

if data[["Category", "Region"]].isna().any().any():
    raise ValueError("A sale has no matching product or customer.")

data["Profit"] = data["Revenue"] - data["Cost"]
data

# %% Python!A3 -- define the calculation once.
def sales_report(region, start_date, end_date, by=None):
    start_date = pd.Timestamp(start_date).normalize()
    end_date = pd.Timestamp(end_date).normalize()
    if start_date > end_date:
        raise ValueError("The start date must be on or before the end date.")
    if region not in ["All", *data["Region"].unique()]:
        raise ValueError("Choose All, North, South, East, or West.")

    selected = data.loc[data["Date"].between(start_date, end_date)]
    if region != "All":
        selected = selected.loc[selected["Region"].eq(region)]

    if by is None:
        result = pd.DataFrame({
            "Revenue": [selected["Revenue"].sum()],
            "Profit": [selected["Profit"].sum()]
        })
    else:
        result = selected.groupby(by, as_index=False).agg(
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum")
        )

    result["Margin"] = (
        result["Profit"]
        .div(result["Revenue"].replace(0, float("nan")))
        .fillna("n.a.")
    )
    return result

"Function defined"

# %% Python!A5 -- read the normal Excel input cells.
region = xl("Report!B3")
start_date = xl("Report!B4")
end_date = xl("Report!B5")
region

# %% Report!B9 -- return Excel values.
sales_report(region, start_date, end_date)

# %% Report!B14 -- return Excel values using the same function.
sales_report(region, start_date, end_date, by="Category")
