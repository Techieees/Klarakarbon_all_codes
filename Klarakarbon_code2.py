import pandas as pd
import os

# Define input and output folders
input_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\All Together"
output_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\Output_Klarakarbon"
output_file = os.path.join(output_folder, "combined_emission_data2.xlsx")

# Find all Excel files in the input folder
file_list = [f for f in os.listdir(input_folder) if f.endswith(".xlsx")]

combined_dataframes = []

for file_name in file_list:
    file_path = os.path.join(input_folder, file_name)
    xls = pd.ExcelFile(file_path)
    
    for sheet_name in xls.sheet_names:
        # Load sheet without headers first
        raw_df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
        
        # Find the first row that contains real column headers (non-null, non-empty)
        for i, row in raw_df.iterrows():
            non_nulls = row.notnull().sum()
            if non_nulls > 5:  # assume real header row has at least 5 non-null columns
                header_row_index = i
                break
        
        # Re-read the sheet using the detected header row
        df = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row_index)
        
        # Add source file and sheet name info
        df["source_file"] = file_name
        df["sheet_name"] = sheet_name
        
        combined_dataframes.append(df)

# Combine all sheets into one DataFrame
final_df = pd.concat(combined_dataframes, ignore_index=True)

# Ensure output folder exists
os.makedirs(output_folder, exist_ok=True)

# Save to Excel
final_df.to_excel(output_file, index=False)

print("✓ Data successfully combined with corrected headers.")
print(f"Output saved to: {output_file}")
