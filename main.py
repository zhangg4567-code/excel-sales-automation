import pandas as pd

# Read CSV
df = pd.read_csv("sales.csv")

# Create total column
df["total"] = df["price"] * df["quantity"]

# Summary
summary = df.groupby("category")["total"].sum()

# Total sales
total_sales = df["total"].sum()

# Save Excel
with pd.ExcelWriter("sales_report.xlsx", engine="openpyxl") as writer:

    df.to_excel(writer, sheet_name="Sales Data", index=False)

    summary.to_frame().to_excel(writer, sheet_name="Summary")

print("Excel report generated!")

print("\nTotal Sales:", total_sales)

print("\nCategory Summary:")
print(summary)