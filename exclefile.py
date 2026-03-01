import pandas as pd
import os

script_dir = os.path.dirname(os.path.abspath(__file__))
file_path = os.path.join(script_dir, "sales_data.xlsx")
data = pd.read_excel(file_path)

# Remove rows with missing values
clean_data = data.dropna().copy()
clean_data["Category"] = clean_data["Category"].str.title()

# Calculate total sales
total_sales = clean_data["Amount"].sum()

# Calculate average sales
average_sales = clean_data["Amount"].mean()

# Group by Category
category_summary = clean_data.groupby("Category")["Amount"].sum().reset_index()

# Create summary dataframe
summary_data = pd.DataFrame({
    "Metric": ["Total Sales", "Average Sales"],
    "Value": [total_sales, average_sales]
})

# Save to Excel with auto-column width
with pd.ExcelWriter(os.path.join(script_dir, "sales_report.xlsx"), engine="xlsxwriter") as writer:
    clean_data.to_excel(writer, sheet_name="Clean Data", index=False)
    category_summary.to_excel(writer, sheet_name="Category Summary", index=False)
    summary_data.to_excel(writer, sheet_name="Overall Summary", index=False)

    # Access the 'Clean Data' sheet to fix the width
    worksheet = writer.sheets['Clean Data']
    
    # Set the width of Column A (Dates) to 20, B and C to 15
    worksheet.set_column('A:A', 20)
    worksheet.set_column('B:C', 15)
print("Report generated successfully!")
