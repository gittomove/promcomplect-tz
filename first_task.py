import pandas as pd
from datetime import datetime
from data_manager import data_manager
from openpyxl import Workbook
from openpyxl.styles import Font


def extract_product_names(data_folder="data", output_folder="results"):
    print("Starting product names extraction...")
    
    df = data_manager.get_dataframe(data_folder)
    
    if df is None or df.empty:
        print("No data available")
        return None
    
    # Look for name column
    name_column = None
    possible_name_columns = ["Наименование", "Name", "Товар", "Продукт"]
    
    for col in possible_name_columns:
        if col in df.columns:
            name_column = col
            break
    
    if name_column is None:
        print(f"No name column found. Available columns: {list(df.columns)}")
        return None
    
    print(f"Found name column: {name_column}")
    
    # Extract names
    product_names = df[name_column].dropna().astype(str)
    product_names = product_names[product_names.str.strip() != ""].reset_index(drop=True)
    
    print(f"Extracted {len(product_names)} product names")
    
    result_df = pd.DataFrame({
        'No': range(1, len(product_names) + 1),
        'Наименование': product_names
    })
    
    # Generate filename
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"tovar-{timestamp}.xlsx"
    
    # Create results folder
    import os
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
    
    filepath = os.path.join(output_folder, filename)
    
    # Create Excel file
    wb = Workbook()
    ws = wb.active
    ws.title = "Product Names"
    
    headers = ['№', 'Наименование']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    
    # Add data
    for row_idx, (_, row) in enumerate(result_df.iterrows(), 2):
        ws.cell(row=row_idx, column=1, value=row['No'])
        ws.cell(row=row_idx, column=2, value=row['Наименование'])
    
    # Auto width
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    wb.save(filepath)
    
    print(f"Results saved to: {filepath}")
    print(f"Total products extracted: {len(result_df)}")
    
    print("\nFirst 5 product names:")
    print(result_df.head())
    
    return result_df, filepath


def show_summary(result_df):
    if result_df is None or result_df.empty:
        print("No data to summarize")
        return
    
    print(f"\nPRODUCT NAMES SUMMARY")
    print(f"Total products: {len(result_df)}")
    
    name_lengths = result_df['Наименование'].str.len()
    print(f"Average name length: {name_lengths.mean():.1f} characters")
    print(f"Longest name: {name_lengths.max()} characters")
    print(f"Shortest name: {name_lengths.min()} characters")
    
    longest_name = result_df.loc[name_lengths.idxmax(), 'Наименование']
    shortest_name = result_df.loc[name_lengths.idxmin(), 'Наименование']
    
    print(f"\nLongest name: {longest_name}")
    print(f"Shortest name: {shortest_name}")


if __name__ == "__main__":
    result_df, filepath = extract_product_names(
        data_folder="data",
        output_folder="results"
    )
    
    if result_df is not None:
        show_summary(result_df)
        print(f"\nFile saved as: {filepath}")
    
    print("Product names extraction complete!")