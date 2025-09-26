# generate_data.py

import pandas as pd

def prepare_data_for_report(source_csv_path, output_excel_path):
    """
    Reads the main data CSV, selects key columns for analysis,
    and saves it as a clean Excel file.
    """
    try:
        # Read the source data file
        if source_csv_path.endswith('.csv'):
            df = pd.read_csv(source_csv_path, encoding='gbk')
        else:
            df = pd.read_excel(source_csv_path)
        print(f"Successfully loaded data from '{source_csv_path}'.")

        # --- Data Cleaning and Preparation ---

        # 1. Clean up column names by removing leading/trailing whitespace
        df.columns = df.columns.str.strip()

        # 2. Select the columns essential for generating the report
        # We need the dimensions, indicator names, and the data for the years we want to compare.
        # Based on the sample report, the comparison is between 2021 and 2024.
        # The column '2024指标' appears more consistent than '2024年指标'.
        required_columns = ['一级', '二级', '指标项', '2021年', '2024指标']
        
        # Check if all required columns exist
        missing_cols = [col for col in required_columns if col not in df.columns]
        if missing_cols:
            print(f"Error: The source file is missing the following required columns: {missing_cols}")
            return

        prepared_df = df[required_columns].copy()

        # 3. Clean the '二级' (secondary dimension) column for easier matching
        # The source file has extra spaces in some cells (e.g., ' 水安全   ')
        prepared_df['二级'] = prepared_df['二级'].str.strip()
        
        # 4. Drop rows where the secondary dimension is missing, as they can't be categorized
        prepared_df.dropna(subset=['二级'], inplace=True)
        
        # --- Save the Prepared Data ---
        
        # Save the cleaned DataFrame to a new Excel file
        prepared_df.to_excel(output_excel_path, index=False)
        print(f"Data preparation complete. Cleaned data saved to '{output_excel_path}'.")

    except FileNotFoundError:
        print(f"Error: The source file was not found at '{source_csv_path}'.")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")

if __name__ == "__main__":
    # Define the input and output file paths
    SOURCE_DATA_CSV = '/home/sbc/2025/n8n_project/n8nv5/体检总表.xlsx'  # 使用绝对路径
    PREPARED_DATA_XLSX = '/home/sbc/2025/n8n_project/n8nv5/体检数据_已准备.xlsx'
    
    prepare_data_for_report(SOURCE_DATA_CSV, PREPARED_DATA_XLSX)