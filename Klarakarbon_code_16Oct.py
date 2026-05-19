# Klarakarbon merging script (final stable version)
# Written by Florian Demir (Sustainability Data Analyst)

import pandas as pd
from openpyxl import load_workbook
from datetime import datetime
import os

# === File locations ===
base_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\All Together"
files = {
    "Gapit Nordics": os.path.join(base_folder, "Gapit Nordics.xlsx"),
    "GT Nordics": os.path.join(base_folder, "GT Nordics.xlsx"),
    "NEP Switchboards": os.path.join(base_folder, "NEP Switchboards.xlsx"),
    "NordicEPOD": os.path.join(base_folder, "NordicEPOD.xlsx"),
    "Fortica": os.path.join(base_folder, "Fortica.xlsx"                            )
    }

# === Header normalization mapping (Gapit) ===
gapit_mapping = {
    "ledger number": "document number",
    "ledger date": "attachment date",
    "invoice id": "invoice id",
    "sender": "supplier",
    "account": "accounts",
    "description": "description",
    "emission date": "release date",
    "ghg scope": "ghg scope",
    "ghg category": "ghg category",
    "co2e (kg)": "co2e (kg)",
    "co2 (kg)": "co2 (kg)",
    "ch4 (kg)": "ch4 (kg)",
    "n2o (kg)": "n2o (kg)",
    "emission factor": "emission factor",
    "unit": "unit",
    "quantity": "activity volume",
    "acitivity quantity": "activity volume",
    "activity unit": "activity unit",
    "factor name": "emission factor name",
    "factor source": "emission factor source",
    "factor year": "emission factor year",
    "factor region": "emission factor sector",
    "factor category": "emission factor category",
    "project id": "project id",
    "project name": "project name",
    "project number": "project number",
    "project start date": "project start date",
    "project end date": "project end date",
    "project id parent": "project id parent"
}

# === Helper: make column names unique ===
def make_unique(columns):
    seen = {}
    unique_cols = []
    for col in columns:
        if not col or col.strip() == "":
            col = "unnamed"
        col = col.strip().lower()
        if col in seen:
            seen[col] += 1
            unique_cols.append(f"{col}_{seen[col]}")
        else:
            seen[col] = 0
            unique_cols.append(col)
    return unique_cols

# === Load Excel safely with openpyxl ===
def load_excel_with_unique_headers(path, company):
    wb = load_workbook(path, data_only=True)
    sheet = wb.active
    data = list(sheet.values)
    raw_headers = [str(h).strip().lower() if h else "" for h in data[0]]

    headers = make_unique(raw_headers)
    df = pd.DataFrame(data[1:], columns=headers)

    if company == "Gapit Nordics":
        df = df.rename(columns=gapit_mapping)
    
    df["source_company"] = company
    return df

# === Load and merge all ===
merged_list = []
for company, path in files.items():
    print(f"Reading {company}...")
    df = load_excel_with_unique_headers(path, company)
    merged_list.append(df)

# Ensure unique columns before concatenation
for i, df in enumerate(merged_list):
    merged_list[i].columns = make_unique(merged_list[i].columns)

# Merge safely
merged_df = pd.concat(merged_list, ignore_index=True, sort=False)

# === Export ===
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = os.path.join(base_folder, f"combined_klarakarbon_fixed_{timestamp}.xlsx")
merged_df.to_excel(output_file, index=False)

print(f"\n Klarakarbon merged file saved to:\n{output_file}")
print(f"Total rows: {len(merged_df)} | Total columns: {len(merged_df.columns)}")
