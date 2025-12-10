import pandas as pd
import requests
import os
import sys

# --- Configuration ---
# NOTE: The Excel file name is taken from the file you uploaded.
EXCEL_FILE_NAME = 'pdf.xlsm'

# Define the target directory where the PDFs will be saved.
# Using the path you provided.
DOWNLOAD_PATH = r'C:\Users\User\OneDrive - City University of Hong Kong - Student\桌面\Anson_Python\HKINEDA_Project\Source'

# --- Row Range Limits (For downloading specific rows) ---
# NOTE: These indices are Python (0-based) DataFrame indices.
# Excel Row 1 corresponds to index 0, Row 10 corresponds to index 9, etc.

# Set START_ROW_INDEX to the index of the first row you want to download (inclusive).
START_ROW_INDEX = 0 
# Set END_ROW_INDEX to the index of the last row you want to download (inclusive).
# Set END_ROW_INDEX to -1 to process until the end of the file.
END_ROW_INDEX = 100  # Currently set to download rows from index 0 through 9 (Excel Rows 1-10).

# --- Column Indices (Adjustment may be required here) ---
# Column A (Stock Number) is index 0.
STOCK_NUMBER_COL_INDEX = 1
# Column C (PDF Link) is index 2.
PDF_LINK_COL_INDEX = 2 

def setup_environment():
    """Ensures the download directory exists."""
    if not os.path.exists(DOWNLOAD_PATH):
        print(f"Creating directory: {DOWNLOAD_PATH}")
        os.makedirs(DOWNLOAD_PATH)

def download_and_rename_pdfs():
    """Reads the Excel, downloads PDFs, and renames them within the specified row range."""
    
    # 1. Check for the Excel file
    if not os.path.exists(EXCEL_FILE_NAME):
        print(f"Error: Excel file '{EXCEL_FILE_NAME}' not found in the current directory.")
        return

    # 2. Read the Excel file
    try:
        # Assuming the data is in the first sheet (sheet_name=0)
        # We read the data without a header, assuming the first row is data, not labels.
        df = pd.read_excel(EXCEL_FILE_NAME, header=None, sheet_name=0)
        
        # --- Apply Row Range Limits ---
        
        # Handle the end index for slicing (slicing end is exclusive, so we use END_ROW_INDEX + 1)
        # If END_ROW_INDEX is -1 or beyond the data length, use the full length.
        data_end_index = len(df) if END_ROW_INDEX == -1 or END_ROW_INDEX >= len(df) else END_ROW_INDEX + 1
        
        # Check if the start index is valid
        if START_ROW_INDEX < 0 or START_ROW_INDEX >= len(df):
            print(f"Error: START_ROW_INDEX ({START_ROW_INDEX}) is out of bounds (0 to {len(df) - 1}).")
            return
        
        # Check if the range is valid
        if START_ROW_INDEX >= data_end_index:
             print(f"Error: START_ROW_INDEX ({START_ROW_INDEX}) is greater than or equal to END_ROW_INDEX ({END_ROW_INDEX}).")
             return

        # Slice the DataFrame to only include the desired range
        df_to_process = df.iloc[START_ROW_INDEX : data_end_index]
        rows_to_process = len(df_to_process)
        
        print(f"Found {len(df)} total rows in the Excel file.")
        print(f"Processing {rows_to_process} rows from DataFrame index {START_ROW_INDEX} to {data_end_index - 1}.\n")
        
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    # 3. Iterate through rows and download
    successful_downloads = 0
    
    # Use iterrows to get the original index (i) and the row data (row)
    for i, row in df_to_process.iterrows():
        
        # 'i' here is the original 0-based DataFrame index (Excel Row number - 1)
        display_row_number = i + 1
        
        try:
            # Get the values from the specified columns
            stock_number = str(row[STOCK_NUMBER_COL_INDEX]).strip()
            pdf_url = str(row[PDF_LINK_COL_INDEX]).strip()
            
            # Skip if the URL looks like it's missing or invalid
            if not pdf_url.lower().startswith('http'):
                print(f"Row {display_row_number}: Skipping (Invalid URL: {pdf_url[:30]}...)")
                continue

            # Define the new filename
            new_filename = f"{stock_number}.pdf"
            full_save_path = os.path.join(DOWNLOAD_PATH, new_filename)

            successful_downloads += 1
            print(f"[{successful_downloads}/{rows_to_process}] Downloading PDF for Stock {stock_number} (Excel Row: {display_row_number})...")

            # Use requests to get the content
            response = requests.get(pdf_url, stream=True, timeout=15)
            response.raise_for_status() # Raise an HTTPError for bad responses (4xx or 5xx)

            # Save the file content
            with open(full_save_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    f.write(chunk)
            
            print(f"  -> Success! Saved as: {new_filename}")

        except requests.exceptions.HTTPError as errh:
            print(f"  -> Error (HTTP): Failed to download {stock_number} from row {display_row_number}. Status: {errh}")
        except requests.exceptions.ConnectionError as errc:
            print(f"  -> Error (Connection): Failed to download {stock_number} from row {display_row_number}. Check internet or URL. Error: {errc}")
        except requests.exceptions.Timeout as errt:
            print(f"  -> Error (Timeout): Request timed out for {stock_number} from row {display_row_number}.")
        except requests.exceptions.RequestException as err:
            print(f"  -> Error (General): An error occurred during request for {stock_number} from row {display_row_number}: {err}")
        except Exception as e:
            print(f"  -> Error (Script): An unexpected error occurred on row {display_row_number}: {e}")

    print("\n--- Summary ---")
    print(f"Total rows processed: {rows_to_process}")
    print(f"Successfully downloaded: {successful_downloads} files.")
    print(f"Files saved to: {DOWNLOAD_PATH}")


if __name__ == "__main__":
    setup_environment()
    # Check for required libraries
    try:
        import pandas
        import requests
    except ImportError:
        print("Required libraries 'pandas' and 'requests' are not installed.")
        print("Please run: pip install pandas requests openpyxl")
        sys.exit(1)
        
    download_and_rename_pdfs()
