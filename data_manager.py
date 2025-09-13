import os
import pandas as pd
from docx_to_template import extract_from_docx
from pdf_to_template import extract_from_pdf


class DataManager:
    _instance = None
    _data = None
    
    def __new__(cls):
        if cls._instance is None:
            cls._instance = super(DataManager, cls).__new__(cls)
        return cls._instance
    
    def __init__(self):
        if not hasattr(self, 'initialized'):
            self.initialized = True
            self._parsed_data = None
            self._df = None
    
    def get_parsed_data(self, data_folder="data", force_reload=False):
        if self._parsed_data is not None and not force_reload:
            print("Using cached data")
            return self._parsed_data
        
        print("Parsing files...")
        self._parsed_data = self._parse_all_files(data_folder)
        return self._parsed_data
    
    def get_dataframe(self, data_folder="data", force_reload=False):
        if self._df is not None and not force_reload:
            print("Using cached DataFrame")
            return self._df
        
        parsed_data = self.get_parsed_data(data_folder, force_reload)
        if parsed_data:
            self._df = pd.concat(parsed_data, ignore_index=True)
            print(f"Combined DataFrame: {len(self._df)} rows")
            return self._df
        return None
    
    def _parse_all_files(self, data_folder="data"):
        if not os.path.exists(data_folder):
            print(f"Folder {data_folder} not found")
            return None
            
        files = os.listdir(data_folder)
        supported_files = [f for f in files if f.lower().endswith(('.pdf', '.docx'))]
        
        if not supported_files:
            print("No PDF or DOCX files found")
            return None
        
        print(f"Found {len(supported_files)} files")
        
        successful_dataframes = []
        failed_files = []

        for file in supported_files:
            file_path = os.path.join(data_folder, file)
            result_data = None
            
            try:
                print(f"Processing: {file}")
                
                if file.lower().endswith('.docx'):
                    result_data = extract_from_docx(file_path)
                elif file.lower().endswith('.pdf'):
                    result_data = extract_from_pdf(file_path)
                
                if result_data:
                    num_rows = len(next(iter(result_data.values())))
                    result_data['Source'] = [file] * num_rows
                    
                    df = pd.DataFrame(result_data)
                    successful_dataframes.append(df)
                    print(f"Success: {file} ({num_rows} rows)")
                else:
                    failed_files.append(file)
                    print(f"Failed: {file}")
                    
            except Exception as e:
                failed_files.append(file)
                print(f"Error {file}: {e}")
        
        if failed_files:
            print(f"Failed files: {failed_files}")
        
        return successful_dataframes if successful_dataframes else None
    
    def reset_cache(self):
        self._parsed_data = None
        self._df = None
        print("Cache cleared")


data_manager = DataManager()