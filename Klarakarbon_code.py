import pandas as pd
import os

# Define input and output folder paths
input_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\All Together"
output_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\Output_Klarakarbon"
output_file = os.path.join(output_folder, "combined_emission_data11.xlsx")

# List all Excel files in the input folder
file_list = [f for f in os.listdir(input_folder) if f.endswith(".xlsx")]

# Create an empty list to store DataFrames
combined_dataframes = []

# Loop through each file and each sheet inside the file
for file_name in file_list:
    file_path = os.path.join(input_folder, file_name)
    xls = pd.ExcelFile(file_path)
    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name)
        df["source_file"] = file_name       # Add source file name
        df["sheet_name"] = sheet_name       # Add sheet name
        combined_dataframes.append(df)

# Concatenate all DataFrames into one
final_df = pd.concat(combined_dataframes, ignore_index=True)

# Create the output folder if it does not exist
os.makedirs(output_folder, exist_ok=True)

# Save the final DataFrame to Excel
final_df.to_excel(output_file, index=False)

print("All Excel files have been merged and saved successfully.")
print(f"Output saved to: {output_file}")
