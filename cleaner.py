from pathlib import Path
import pandas as pd

def clean_sales_data(input_file, output_file):
    try:
        # 1. Load messy CSV
        df = pd.read_csv(input_file)

        # 2. Clean text columns (remove extra spaces & fix capitalization)
        df["Customer"] = df["Customer"].str.strip().str.title()
        df["Category"] = df["Category"].str.strip().str.title()

        # 3. Remove duplicate rows
        df = df.drop_duplicates()

        # 4. Fill missing Price values with the average price of that Category
        df["Price"] = df["Price"].fillna(df.groupby("Category")["Price"].transform("mean"))

        # 5. Add a Total_Revenue column
        df["Total_Revenue"] = df["Price"] * df["Quantity"]

        # 6. Create a Summary table by Category
        summary = df.groupby("Category", as_index=False).agg(
            Total_Orders=("Order_ID", "count"),
            Total_Units=("Quantity", "sum"),
            Revenue=("Total_Revenue", "sum")
        )

        # 7. Export both sheets to a clean Excel file
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
            summary.to_excel(writer, sheet_name="Category_Summary", index=False)

        print(f"Success! Clean report saved to: {output_file}")

    except FileNotFoundError:
        print(f"Error: Could not find '{input_file}'.")

if __name__ == "__main__":
    folder = Path(__file__).parent
    clean_sales_data(folder / "messy_sales.csv", folder / "clean_sales_report.xlsx")
