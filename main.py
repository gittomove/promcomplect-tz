import os
import pandas as pd
from docx_to_template import extract_from_docx
from pdf_to_template import extract_from_pdf


def process_all_files(data_folder="data", output_file="combined_results.xlsx"):
    print("Starting file processing...")
    
    # Get file list
    if not os.path.exists(data_folder):
        print(f"Folder {data_folder} not found")
        return None
        
    files = os.listdir(data_folder)
    supported_files = [f for f in files if f.lower().endswith(('.pdf', '.docx'))]
    
    if not supported_files:
        print(f"No PDF or DOCX files found in {data_folder}")
        return None
        
    print(f"Found {len(supported_files)} supported files: {supported_files}")

    # Process each file
    successful_dataframes = []
    failed_files = []

    for file in supported_files:
        file_path = os.path.join(data_folder, file)
        result_data = None
        
        try:
            print(f"\nProcessing {file}...")
            
            if file.lower().endswith('.docx'):
                result_data = extract_from_docx(file_path)
                
            elif file.lower().endswith('.pdf'):
                result_data = extract_from_pdf(file_path)
            
            if result_data:
                # Add source info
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
            print(f"Error processing {file}: {e}")

    # Combine all results
    if successful_dataframes:
        print(f"\nCombining results...")
        
        combined_df = pd.concat(successful_dataframes, ignore_index=True)
        
        print(f"Successfully processed: {len(successful_dataframes)} files")
        print(f"Failed files: {failed_files}")
        print(f"Combined DataFrame shape: {combined_df.shape}")
        print(f"Columns: {list(combined_df.columns)}")
        
        # Save results
        try:
            combined_df.to_excel(output_file, index=False)
            print(f"Results saved to: {output_file}")
            
            # Also save CSV
            csv_file = output_file.replace('.xlsx', '.csv')
            combined_df.to_csv(csv_file, index=False, encoding='utf-8')
            print(f"Results also saved to: {csv_file}")
            
        except Exception as e:
            print(f"Warning: Could not save to file: {e}")
            print("But processing was successful!")
        
        return combined_df
        
    else:
        print(f"\nNo files were successfully processed!")
        return None


def show_summary(df):
    if df is None or df.empty:
        print("No data to summarize")
        return
        
    print(f"\nDATA SUMMARY")
    print(f"Total rows: {len(df)}")
    print(f"Total columns: {len(df.columns)}")
    
    if 'Source' in df.columns:
        print(f"\nFiles processed:")
        for file, count in df['Source'].value_counts().items():
            print(f"  {file}: {count} rows")
    
    print(f"\nFirst 3 rows:")
    print(df.head(3))
    
    print(f"\nColumn info:")
    for col in df.columns:
        non_empty = df[col].notna().sum()
        print(f"  {col}: {non_empty}/{len(df)} filled")


if __name__ == "__main__":
    result_df = process_all_files(
        data_folder="data", 
        output_file="combined_results.xlsx"
    )
    
    show_summary(result_df)
    
    print(f"\nProcessing complete!")