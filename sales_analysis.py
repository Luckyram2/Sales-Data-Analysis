import pandas as pd
import matplotlib.pyplot as plt

df = pd.read_csv("sales_data.csv")
print("Rows before cleaning:", len(df))

df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce")
for col in ["quantity", "unit_price", "discount"]:
    df[col] = pd.to_numeric(df[col], errors="coerce")

df = df.drop_duplicates()
df = df.dropna(subset=["order_date", "product", "quantity", "unit_price"])
df = df[(df.quantity > 0) & (df.unit_price >= 0)]
df["discount"] = df["discount"].fillna(0).clip(lower=0)
# In this sample, discount is a fixed amount per order row.
df["revenue"] = df.quantity * df.unit_price - df.discount
df["month"] = df.order_date.dt.to_period("M").astype(str)

monthly = df.groupby("month", as_index=False)["revenue"].sum()
products = df.groupby("product", as_index=False).agg(
    units_sold=("quantity", "sum"), revenue=("revenue", "sum")
).sort_values("revenue", ascending=False)
categories = df.groupby("category", as_index=False)["revenue"].sum()

print("\\nMONTHLY REVENUE\\n", monthly.round(2).to_string(index=False))
print("\\nPRODUCT SALES\\n", products.round(2).to_string(index=False))
print("\\nTOTAL REVENUE:", round(df.revenue.sum(), 2))

with pd.ExcelWriter("sales_analysis_report.xlsx", engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Cleaned Data", index=False)
    monthly.to_excel(writer, sheet_name="Monthly Sales", index=False)
    products.to_excel(writer, sheet_name="Product Summary", index=False)
    categories.to_excel(writer, sheet_name="Category Summary", index=False)

monthly.plot(x="month", y="revenue", kind="bar", legend=False, title="Monthly Revenue")
plt.ylabel("Revenue"); plt.tight_layout(); plt.savefig("monthly_revenue.png"); plt.close()
products.plot(x="product", y="revenue", kind="bar", legend=False, title="Revenue by Product")
plt.ylabel("Revenue"); plt.tight_layout(); plt.savefig("product_revenue.png"); plt.close()
print("Created Excel report and chart images.")
