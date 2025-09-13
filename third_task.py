import pandas as pd
from datetime import datetime
from data_manager import data_manager
from openpyxl import Workbook
from openpyxl.styles import Font
import re


def is_target_product(name):
    name_lower = str(name).lower()
    
    if 'светильник' in name_lower:
        return "Светильник"
    elif 'аккумулятор' in name_lower:
        return "Аккумулятор"
    else:
        return None


def extract_simple_params(characteristics_text):
    text = str(characteristics_text).lower()
    
    params = {
        'Напряжение, В': '',
        'Емкость': '',
        'Типоразмер': '',
        'Химический тип': '',
        'длина (высота), мм': '',
        'Ширина, мм': '',
        'Высота, мм': '',
        'Диаметр': '',
        'Вес г/кг': '',
        'Диапазон рабочих температур': '',
        'Размеры, мм': '',
        'Дополнительные характеристики': ''
    }
    
    used_parts = []
    
    # Voltage
    voltage_match = re.search(r'(\d+(?:\.\d+)?)\s*в', text)
    if voltage_match:
        params['Напряжение, В'] = voltage_match.group(1)
        used_parts.append(voltage_match.group(0))
    
    # Temperature range
    temp_match = re.search(r'(-?\d+).*?\+?(\d+)', text)
    if 'температур' in text and temp_match:
        params['Диапазон рабочих температур'] = f"{temp_match.group(1)} до +{temp_match.group(2)}°C"
        used_parts.append(f"температур {temp_match.group(0)}")
    
    # Dimensions
    size_match = re.search(r'(\d+).*?мм', text)
    if size_match and 'длина' in text:
        params['длина (высота), мм'] = size_match.group(1)
        used_parts.append(f"длина {size_match.group(0)}")
    
    # Width
    width_match = re.search(r'ширина.*?(\d+)', text)
    if width_match:
        params['Ширина, мм'] = width_match.group(1)
        used_parts.append(f"ширина {width_match.group(1)}")
    
    # Height
    height_match = re.search(r'(?:высота|глубина).*?(\d+)', text)
    if height_match:
        params['Высота, мм'] = height_match.group(1)
        used_parts.append(f"высота/глубина {height_match.group(1)}")
    
    # Weight
    weight_match = re.search(r'(?:масса|вес).*?(\d+)', text)
    if weight_match:
        params['Вес г/кг'] = f"{weight_match.group(1)} кг"
        used_parts.append(f"масса {weight_match.group(1)}")
    
    # Additional characteristics
    remaining_text = characteristics_text
    for used_part in used_parts:
        remaining_text = remaining_text.replace(used_part, '')
    
    remaining_text = re.sub(r'\s+', ' ', remaining_text.strip())
    if remaining_text:
        params['Дополнительные характеристики'] = remaining_text[:200] + ('...' if len(remaining_text) > 200 else '')
    
    return params


def extract_lighting_and_battery_characteristics(data_folder="data", output_folder="results"):
    print("Starting characteristics extraction...")
    
    df = data_manager.get_dataframe(data_folder)
    
    if df is None or df.empty:
        print("No data available")
        return None
    
    print(f"Total records: {len(df)}")
    
    # Find columns
    name_col = None
    char_col = None
    
    for col in ["Наименование", "Name", "Товар", "Продукт"]:
        if col in df.columns:
            name_col = col
            break
    
    for col in ["Характеристики", "Описание", "Спецификация"]:
        if col in df.columns:
            char_col = col
            break
    
    if name_col is None:
        print(f"No name column found. Available columns: {list(df.columns)}")
        return None
    
    print(f"Using name column: {name_col}")
    print(f"Using characteristics column: {char_col if char_col else 'Not found'}")
    
    filtered_records = []
    
    for idx, row in df.iterrows():
        name = row.get(name_col, "")
        characteristics = row.get(char_col, "") if char_col else ""
        
        product_type = is_target_product(name)
        
        if product_type:
            record = {}
            
            record['ID'] = len(filtered_records) + 1
            record['Наименование товара'] = name
            
            # Quantity from existing column
            quantity = ""
            for qty_col in ["Количество", "Кол-во", "Qty"]:
                if qty_col in df.columns:
                    quantity = str(row.get(qty_col, ""))
                    break
            record['Количество, шт'] = quantity
            
            extracted_params = extract_simple_params(characteristics)
            record.update(extracted_params)
            
            record['Тип товара'] = product_type
            record['Источник'] = row.get('Source', "")
            
            filtered_records.append(record)
    
    if not filtered_records:
        print("No lighting or battery products found")
        return None
    
    print(f"Found {len(filtered_records)} matching products")
    
    result_df = pd.DataFrame(filtered_records)
    
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"params-{timestamp}.xlsx"
    
    import os
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
    
    filepath = os.path.join(output_folder, filename)
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Product Parameters"
    
    headers = list(result_df.columns)
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    
    for row_idx, (_, row) in enumerate(result_df.iterrows(), 2):
        for col_idx, header in enumerate(headers, 1):
            value = row.get(header, "")
            ws.cell(row=row_idx, column=col_idx, value=str(value))
    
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
    print(f"Total records: {len(result_df)}")
    
    print("\nFirst 2 records:")
    display_cols = ['ID', 'Наименование товара', 'Тип товара', 'Напряжение, В', 'Вес г/кг']
    available_cols = [col for col in display_cols if col in result_df.columns]
    print(result_df[available_cols].head(2))
    
    return result_df, filepath


if __name__ == "__main__":
    result_df, filepath = extract_lighting_and_battery_characteristics(
        data_folder="data",
        output_folder="results"
    )
    
    if result_df is not None:
        print(f"\nFile saved as: {filepath}")
    
    print("Characteristics extraction complete!")