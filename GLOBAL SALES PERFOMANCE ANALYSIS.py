#GLOBAL SALES PERFOMANCE ANALYSIS
import pandas as pd
import os

#Input file path
input_file = r"c:\Users\Hp\Desktop\20th Oct 25 - 26thOct 25 Weekly Sales Analysis Report.xlsx"

#Output file path 
output_file = os.path.join(
    os.path.dirname(input_file),
    "Global_Sales.xlsx"
)

#Read Excel 
data = pd.read_excel(input_file, dtype=str)

#Convert numeric fields
data["Quantity"] = pd.to_numeric(data["Quantity"], errors="coerce").fillna(0)
data["Total amount"] = pd.to_numeric(data["Total amount"], errors="coerce").fillna(0)

#Group by relevant fields
aggregated = data.groupby(
    ["Item code", "Description", "Category", "Unit selling price", "Buying Price", "Mark Up %"],
    as_index=False
).agg({
    "Quantity": "sum",
    "Total amount": "sum"
})

#Top and bottom sellers
top_sellers = aggregated.sort_values(by="Total amount", ascending=False).head(10)
bottom_sellers = aggregated.sort_values(by="Total amount", ascending=True).head(10)

#Save to Excel
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    aggregated.to_excel(writer, sheet_name="Aggregated Data", index=False)
    top_sellers.to_excel(writer, sheet_name="Top Sellers", index=False)
    bottom_sellers.to_excel(writer, sheet_name="Bottom Sellers", index=False)

print(f"Excel report created successfully at: {output_file}")
