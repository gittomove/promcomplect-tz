import pandas as pd
from datetime import datetime
from data_manager import data_manager
from openpyxl import Workbook
from openpyxl.styles import Font


def extract_quantities_and_units(data_folder="data", output_folder="results"):
    """
    Извлекает количество товаров и единицы измерения из всех файлов
    """
    print("Starting quantities and units extraction...")
    
    # Получаем данные через синглтон
    df = data_manager.get_dataframe(data_folder)
    
    if df is None or df.empty:
        print("No data available for processing")
        return None
    
    # Ищем колонки с количеством и единицами измерения
    quantity_column = None
    unit_column = None
    
    possible_quantity_columns = ["Количество", "Кол-во", "Qty", "Amount", "Количество (Кол-во)"]
    possible_unit_columns = ["Единица измерения", "Ед. изм.", "Unit", "Единица измерения (Ед. Изм.)"]
    
    for col in possible_quantity_columns:
        if col in df.columns:
            quantity_column = col
            break
    
    for col in possible_unit_columns:
        if col in df.columns:
            unit_column = col
            break
    
    if quantity_column is None:
        print(f"No quantity column found. Available columns: {list(df.columns)}")
        return None
    
    print(f"Found quantity column: {quantity_column}")
    if unit_column:
        print(f"Found unit column: {unit_column}")
    else:
        print("No unit column found - will use empty values")
    
    # Извлекаем количества
    quantities = df[quantity_column].fillna("").astype(str)
    units = df[unit_column].fillna("").astype(str) if unit_column else [""] * len(df)
    
    # Убираем строки где количество пустое
    valid_indices = quantities.str.strip() != ""
    quantities = quantities[valid_indices].reset_index(drop=True)
    
    if unit_column:
        units = df.loc[valid_indices, unit_column].fillna("").astype(str).reset_index(drop=True)
    else:
        units = pd.Series([""] * len(quantities))
    
    print(f"Extracted {len(quantities)} quantity records")
    
    # Создаем DataFrame с результатами
    result_df = pd.DataFrame({
        'No': range(1, len(quantities) + 1),
        'Количество': quantities,
        'Единица измерения': units
    })
    
    # Генерируем имя файла с временной меткой
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"tovar-count-{timestamp}.xlsx"
    
    # Создаем папку для результатов если не существует
    import os
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
    
    filepath = os.path.join(output_folder, filename)
    
    # Создаем Excel файл с форматированием
    wb = Workbook()
    ws = wb.active
    ws.title = "Quantities and Units"
    
    # Заголовки с жирным шрифтом
    headers = ['№', 'Количество', 'Единица измерения']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    
    # Данные
    for row_idx, (_, row) in enumerate(result_df.iterrows(), 2):
        ws.cell(row=row_idx, column=1, value=row['No'])
        ws.cell(row=row_idx, column=2, value=row['Количество'])
        ws.cell(row=row_idx, column=3, value=row['Единица измерения'])
    
    # Автоширина колонок
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 30)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Сохраняем файл
    wb.save(filepath)
    
    print(f"Results saved to: {filepath}")
    print(f"Total records extracted: {len(result_df)}")
    
    # Показываем первые несколько записей
    print("\nFirst 5 quantity records:")
    print(result_df.head())
    
    return result_df, filepath


def show_summary(result_df):
    """
    Показывает статистику по извлеченным количествам и единицам
    """
    if result_df is None or result_df.empty:
        print("No data to summarize")
        return
    
    print(f"\n{'='*50}")
    print("QUANTITIES AND UNITS SUMMARY")
    print(f"{'='*50}")
    print(f"Total records: {len(result_df)}")
    
    # Статистика по единицам измерения
    units_with_values = result_df['Единица измерения'][result_df['Единица измерения'].str.strip() != ""]
    print(f"Records with units specified: {len(units_with_values)}")
    print(f"Records without units: {len(result_df) - len(units_with_values)}")
    
    if len(units_with_values) > 0:
        print(f"\nMost common units:")
        unit_counts = units_with_values.value_counts().head(10)
        for unit, count in unit_counts.items():
            print(f"  {unit}: {count} times")
    
    # Статистика по количествам
    quantities_with_numbers = []
    for qty in result_df['Количество']:
        try:
            # Пытаемся извлечь числовое значение
            import re
            numbers = re.findall(r'\d+(?:\.\d+)?', str(qty))
            if numbers:
                quantities_with_numbers.append(float(numbers[0]))
        except:
            continue
    
    if quantities_with_numbers:
        print(f"\nQuantity statistics (from {len(quantities_with_numbers)} numeric values):")
        print(f"  Average: {sum(quantities_with_numbers)/len(quantities_with_numbers):.2f}")
        print(f"  Max: {max(quantities_with_numbers):.2f}")
        print(f"  Min: {min(quantities_with_numbers):.2f}")


if __name__ == "__main__":
    # Основной запуск
    result_df, filepath = extract_quantities_and_units(
        data_folder="data",
        output_folder="results"
    )
    
    if result_df is not None:
        show_summary(result_df)
        print(f"\nFile saved as: {filepath}")
    
    print("Quantities and units extraction complete!")