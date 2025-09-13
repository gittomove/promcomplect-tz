import gc
import tempfile
import camelot
import pandas as pd
from mapper import ImprovedColumnMapper


def extract_from_pdf(file_path):
    lattice_tables = None
    try:
        template_columns = [
            "№", "Наименование", "Характеристики", "Единица измерения",
            "Количество", "Место поставки", "Срок поставки", "Гарантия", "Код ОКПД-2"
        ]

        print(f"Processing PDF: {file_path}")
        
        with tempfile.TemporaryDirectory() as temp_dir:
            lattice_tables = camelot.read_pdf(
                file_path, 
                pages="all", 
                flavor="lattice", 
                suppress_stdout=True
            )

        if not lattice_tables or len(lattice_tables) == 0:
            print(f"No tables found in {file_path}")
            return None

        print(f"Found {len(lattice_tables)} tables")

        # Get headers from first table
        table_columns = [cell.strip() for cell in lattice_tables[0].df.iloc[0, :].to_numpy()]
        lattice_tables[0].df = lattice_tables[0].df.iloc[1:, :]

        print(f"Columns: {table_columns}")

        mapper = ImprovedColumnMapper(template_columns)
        fitting_columns = mapper.map_columns_batch(table_columns)

        data = {col: [] for col in table_columns}
        
        # Collect data from all tables
        for i, table in enumerate(lattice_tables):
            print(f"Processing table {i+1}/{len(lattice_tables)}")
            
            # Check if first row continues previous table
            if len(data[table_columns[0]]) > 0 and table.df.iloc[0, 0] == "":  
                for col_idx, col_name in enumerate(table_columns):
                    if col_idx < len(table.df.columns):
                        # Add to last element
                        data[col_name][-1] = data[col_name][-1] + "\n" + str(table.df.iloc[0, col_idx])
                        # Add rest of rows
                        for row_idx in range(1, len(table.df)):
                            if col_idx < len(table.df.columns):
                                data[col_name].append(str(table.df.iloc[row_idx, col_idx]))
            else:
                # Normal table - add all rows
                for col_idx, col_name in enumerate(table_columns):
                    if col_idx < len(table.df.columns):
                        for row_idx in range(len(table.df)):
                            data[col_name].append(str(table.df.iloc[row_idx, col_idx]))

        # Replace first column with row numbers
        if table_columns and len(data[table_columns[0]]) > 0:
            data[table_columns[0]] = [i for i in range(1, len(data[table_columns[0]]) + 1)]

        num_rows = len(next(iter(data.values()))) if data else 0
        print(f"Total rows: {num_rows}")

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
        print(f"Error processing PDF {file_path}: {e}")
        return None
    
    finally:
        if lattice_tables is not None:
            del lattice_tables
        gc.collect()


if __name__ == "__main__":
    result = extract_from_pdf("data/4.pdf")
    if result:
        df = pd.DataFrame(result)
        print(f"DataFrame shape: {df.shape}")
        print(df.head())