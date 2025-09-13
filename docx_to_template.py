import re
import pandas as pd
from docx import Document
from mapper import ImprovedColumnMapper


def extract_from_docx(file_path):
    try:
        document = Document(file_path)
        
        if not document.tables:
            print(f"No tables found in {file_path}")
            return None
            
        table = document.tables[0]

        template_columns = [
            "№", "Наименование", "Характеристики", "Единица измерения",
            "Количество", "Место поставки", "Срок поставки", "Гарантия", "Код ОКПД-2"
        ]

        # Get column headers
        table_columns = []
        for cell in table.rows[0].cells:
            normalized = re.sub(r"\s+", " ", cell.text).strip()
            table_columns.append(normalized)

        print(f"Processing: {file_path}")
        print(f"Columns: {table_columns}")

        # Fix empty cells in first column
        for i, cell in enumerate(table.column_cells(0)):
            if not cell.text.strip():
                cell.text = str(i)

        # Get all data
        data = {col: [] for col in table_columns}
        for row in table.rows[1:]:
            for col_name, cell in zip(table_columns, row.cells):
                data[col_name].append(cell.text.strip())

        num_rows = len(next(iter(data.values()))) if data else 0
        print(f"Data rows: {num_rows}")

        # Map columns to template
        mapper = ImprovedColumnMapper(template_columns)
        fitting_columns = mapper.map_columns_batch(table_columns)

        # Create result according to template
        result_data = {col: [] for col in template_columns}
        
        for source_col, template_col in fitting_columns.items():
            if source_col in data:
                result_data[template_col].extend(data[source_col])

        # Fill empty columns
        for col in template_columns:
            if len(result_data[col]) == 0:
                result_data[col] = [""] * num_rows
            elif len(result_data[col]) != num_rows:
                result_data[col].extend([""] * (num_rows - len(result_data[col])))

        return result_data

    except Exception as e:
        print(f"Error processing DOCX {file_path}: {e}")
        return None


if __name__ == "__main__":
    result = extract_from_docx("data/1.docx")
    if result:
        df = pd.DataFrame(result)
        print(f"DataFrame shape: {df.shape}")
        print(df.head())