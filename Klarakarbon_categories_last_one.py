# Python 3.10+
# Requirements: pandas, os
# Author: Florian Demir (Sustainability Data Analyst)

import pandas as pd
import os

# =============================================================================
# PATHS
# =============================================================================
base_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\All Together"

input_file = os.path.join(
    base_folder,
    "klarakarbon_double_counting_20251215_1257.xlsx"
)

output_file = os.path.join(
    base_folder,
    "combined_klarakarbon_data_20251212_172910_klarakarbon_categories.xlsx"
)

# =============================================================================
# LOAD DATA
# =============================================================================
if not os.path.exists(input_file):
    raise FileNotFoundError(f"Input file not found:\n{input_file}")

df = pd.read_excel(input_file)

# =============================================================================
# NORMALIZE COLUMN NAMES
# =============================================================================
df.columns = df.columns.astype(str).str.strip().str.lower()

# =============================================================================
# NORMALIZE TEXT VALUES
# =============================================================================
if "source_company" in df.columns:
    df["source_company"] = df["source_company"].astype(str).str.strip().str.lower()

if "ghg category" in df.columns:
    df["ghg category"] = df["ghg category"].astype(str).str.strip().str.lower()

# =============================================================================
# MAPPINGS (NORMALIZED)
# =============================================================================
normalized_mappings = {
    company.lower(): {k.lower(): v for k, v in mapping.items()}
    for company, mapping in {
        "NEP Switchboards": {
            "emissions related to energy production": "Scope 1",
            "mobile incineration": "Scope 1",
            "purchased electricity": "Scope 2",
            "fixed assets": "Scope 3 Category 1 Purchased Goods and Services",
            "purchasing of goods and services": "Scope 3 Category 1 Purchased Goods and Services",
            "rental of premises or equipment": "Scope 3 Category 1 Purchased Goods and Services",
            "waste management": "Scope 3 Category 1 Purchased Goods and Services",
            "purchased transportation and distribution": "Scope 3 Category 4 Upstream Transportation",
            "business trips": "Scope 3 Category 6 Business Travel",
            "microsoft forms survey": "Scope 3 Category 7 Employee Commuting",
            "electricity averages applied per m2": "Scope 3 Category 8 Leased Assets",
        },
        "Gapit Nordics": {
            "mobile combustion": "Scope 1",
            "purchased electricity": "Scope 2",
            "capital goods": "Scope 3 Category 1 Purchased Goods and Services",
            "employee commuting": "Scope 3 Category 1 Purchased Goods and Services",
            "fuel and energy related activities": "Scope 3 Category 1 Purchased Goods and Services",
            "investments": "Scope 3 Category 1 Purchased Goods and Services",
            "leased assets (upstream)": "Scope 3 Category 1 Purchased Goods and Services",
            "purchased goods and services": "Scope 3 Category 1 Purchased Goods and Services",
            "waste generated in operations": "Scope 3 Category 1 Purchased Goods and Services",
            "transportation and distribution (upstream)": "Scope 3 Category 4 Upstream Transportation",
            "transportation and distribution (downstream)": "Scope 3 Category 4 Upstream Transportation",
            "business travel": "Scope 3 Category 6 Business Travel",
            "microsoft forms survey": "Scope 3 Category 7 Employee Commuting",
        },
        "NordicEPOD": {
            "leaks and emissions of gases": "Scope 1",
            "mobile incineration": "Scope 1",
            "stationary combustion": "Scope 1",
            "purchased electricity": "Scope 2",
            "purchased steam, heating or cooliing": "Scope 2",
            "purchasing of goods and services": "Scope 3 Category 1 Purchased Goods and Services",
            "insurance services including personal insurance…": "Scope 3 Category 1 Purchased Goods and Services",
            "emissions related to energy production": "Scope 3 Category 1 Purchased Goods and Services",
            "fixed assets": "Scope 3 Category 1 Purchased Goods and Services",
            "rental of premises or equipment": "Scope 3 Category 1 Purchased Goods and Services",
            "waste management": "Scope 3 Category 1 Purchased Goods and Services",
            "purchased transportation and distribution": "Scope 3 Category 4 Upstream Transportation",
            "business trips": "Scope 3 Category 6 Business Travel",
            "microsoft forms survey": "Scope 3 Category 7 Employee Commuting",
            "purchased steam, heating or cooling": "Scope 2",
            "use of sold products": "Scope 3 Category 1 Purchased Goods and Services",
        },
        "GT Nordics": {
            "mobile incineration": "Scope 1",
            "purchased electricity": "Scope 2",
            "purchasing of goods and services": "Scope 3 Category 1 Purchased Goods and Services",
            "rental of premises or equipment": "Scope 3 Category 1 Purchased Goods and Services",
            "waste management": "Scope 3 Category 1 Purchased Goods and Services",
            "purchased transportation and distribution": "Scope 3 Category 1 Purchased Goods and Services",
            "business trips": "Scope 3 Category 6 Business Travel",
            "microsoft forms survey": "Scope 3 Category 7 Employee Commuting",
        },
        "Fortica": {
            "purchasing of goods and services": "Scope 3 Category 1 Purchased Goods and Services",
            "fixed assets": "Scope 3 Category 1 Purchased Goods and Services",
            "rental of premises or equipment": "Scope 3 Category 1 Purchased Goods and Services",
            "business trips": "Scope 3 Category 6 Business Travel",
        },
    }.items()
}

# =============================================================================
# REPLACEMENT FUNCTION
# =============================================================================
def replace_ghg_categories(df, mappings):
    if "ghg category" not in df.columns or "source_company" not in df.columns:
        print("Missing required columns.")
        return df

    for company, mapping_dict in mappings.items():
        mask = df["source_company"] == company

        if mask.sum() == 0:
            print(f"No rows found for company: {company}")
            continue

        before = df.loc[mask, "ghg category"].copy()
        df.loc[mask, "ghg category"] = df.loc[mask, "ghg category"].replace(mapping_dict)
        changed = (before != df.loc[mask, "ghg category"]).sum()

        print(f"{company}: {changed} rows updated")

    return df

# =============================================================================
# APPLY + SAVE
# =============================================================================
df = replace_ghg_categories(df, normalized_mappings)

df.to_excel(output_file, index=False)

print(f"\nUpdated file saved to:\n{output_file}")
