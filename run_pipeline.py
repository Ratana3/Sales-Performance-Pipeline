import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import os
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =========================================================================
# 1. CORE PIPELINE CONTROLLER
# =========================================================================
def main():
    current_dir = os.path.dirname(os.path.abspath(__file__))
    # Updated to look for your Cambodian retail logs file
    file_path = os.path.join(current_dir, "520_rows_datas.csv")
    output_path = os.path.join(current_dir, "520_rows_datas.xlsx")

    if not os.path.exists(file_path):
        print(f"❌ PIPELINE ERROR: Missing your input data sheet at:\n👉 {file_path}")
        return

    try:
        print("\n⚡ [1/5] Ingesting and executing Power Query-style cleansing gateway...")
        df = clean_cambodian_retail_data(file_path)
        
        print("📊 [2/5] Aggregating regional store velocity and location performance...")
        df_stores = compile_store_summary(df)
        
        print("🎯 [3/5] Compiling sales representative discount leakage matrices...")
        df_reps = compile_rep_summary(df)
        
        print("📈 [4/5] Computing product category portfolio distribution...")
        df_products = compile_product_portfolio(df)

        print("💾 [5/5] Exporting custom tables into organized spreadsheet tabs...")
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name="Master Records", index=False)
            df_stores.to_excel(writer, sheet_name="Store Performance", index=False)
            df_reps.to_excel(writer, sheet_name="Sales Rep Analysis", index=False)
            df_products.to_excel(writer, sheet_name="Product Portfolio", index=False)

        print("🎨 Formatting spreadsheet tabs with clean corporate styles...")
        style_excel_workbook(output_path)
        
        print("\n" + "="*80)
        print(f"🎉 PIPELINE SUCCESS: Your cleaned, solution-focused database model is ready!")
        print(f"👉 File Saved At: '{output_path}'")
        print("="*80 + "\n")

    except Exception as e:
        print(f"\n❌ PIPELINE CRASHED: An execution error occurred! Details: {e}\n")

# =========================================================================
# 2. DATA GOVERNANCE & BUSINESS LOGIC FUNCTIONS
# =========================================================================
def clean_cambodian_retail_data(path):
    # Load your excel rows
    df = pd.read_csv(path)
    df.columns = df.columns.str.strip()
    df = df.drop_duplicates()

    # Clean text columns like TRIM() and PROPER()
    df['Store'] = df['Store'].astype(str).str.strip()
    df['Product'] = df['Product'].astype(str).str.strip()
    df['Category'] = df['Category'].astype(str).str.strip().str.title()
    df['Rep ID'] = df['Rep ID'].astype(str).str.strip().str.upper()

    # SOLUTION: Replicating your Power Query fix for the Pub Street city bug
    df['City'] = np.where(df['Store'] == 'Pub Street', 'Siem Reap', 'Phnom Penh')

    # Ensure math numbers behave safely (Handling blank fields like COALESCE)
    df['Units'] = pd.to_numeric(df['Units'], errors='coerce').fillna(1).astype(int)
    df['Unit Price'] = pd.to_numeric(df['Unit Price'], errors='coerce').fillna(0)
    df['Revenue'] = pd.to_numeric(df['Revenue'], errors='coerce').fillna(0)
    df['Discount %'] = pd.to_numeric(df['Discount %'], errors='coerce').fillna(0.0)

    # Calculate net cash values after price discount drops
    df['Discount Dollars Given'] = df['Revenue'] * df['Discount %']
    df['Net Realized Revenue'] = df['Revenue'] - df['Discount Dollars Given']
    
    return df

def compile_store_summary(df):
    # Groups rows by store using SQL-style SUM and AVG functions
    return df.groupby(['City', 'Store']).agg(
        Total_Gross_Revenue=('Revenue', 'sum'),
        Total_Units_Moved=('Units', 'sum'),
        Average_Discount_Given=('Discount %', 'mean'),
        Net_Keep_Revenue=('Net Realized Revenue', 'sum')
    ).reset_index().sort_values(by='Total_Gross_Revenue', ascending=False)

def compile_rep_summary(df):
    # Exposes sales team discount leakage patterns
    return df.groupby('Rep ID').agg(
        Total_Sales_Closed=('Revenue', 'sum'),
        Total_Units_Sold=('Units', 'sum'),
        Average_Discount_Rate=('Discount %', 'mean'),
        Margin_Dollars_Lost=('Discount Dollars Given', 'sum')
    ).reset_index().sort_values(by='Total_Sales_Closed', ascending=False)

def compile_product_portfolio(df):
    # Calculates category shares to inspect product concentration risks
    summary = df.groupby('Category').agg(
        Category_Revenue=('Revenue', 'sum'),
        Units_Dispatched=('Units', 'sum')
    ).reset_index()
    
    total_rev = summary['Category_Revenue'].sum()
    summary['% of Total Sales'] = (summary['Category_Revenue'] / total_rev).round(4)
    return summary.sort_values(by='Category_Revenue', ascending=False)

# =========================================================================
# 3. SPREADSHEET STYLING ENGINE
# =========================================================================
def style_excel_workbook(file_path):
    wb = load_workbook(file_path)
    
    # Clean corporate grey/teal palette colors
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Arial", size=10)
    
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws.views.sheetView[0].showGridLines = True
        
        # Style header rows beautifully
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            
        # Style data layout cells cleanly
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.font = body_font
                cell.border = thin_border
                
        # Automatically wrap and adjust column widths so text doesn't truncate
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
            
    wb.save(file_path)

if __name__ == "__main__":
    main()
