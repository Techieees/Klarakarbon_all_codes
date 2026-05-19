#This code has been written by Florian Demir (Sustainability Data Analyst)




import pandas as pd
import os
from datetime import datetime

# Define the base folder where both input and output files are stored
base_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\All Together"

# Construct the path to the input Excel file
input_file = os.path.join(base_folder, "combined_klarakarbon_mapped_22_10_2025_11.37am.xlsx")

# Create a timestamp string (format: YYYYMMDD_HHMM) to append to the output filename
now_str = datetime.now().strftime("%Y%m%d_%H%M")

# Construct the output filename with the timestamp included
output_file = os.path.join(base_folder, f"klarakarbon_double_counting_{now_str}.xlsx")

# Load the input Excel file into a pandas DataFrame
df = pd.read_excel(input_file)

# Standardize key columns by converting to lowercase and removing leading/trailing whitespace
# This ensures consistent matching when applying filtering rules
df['supplier_clean'] = df['supplier'].str.lower().str.strip()
df['source_company_clean'] = df['source_company'].str.lower().str.strip()
df['category_clean'] = df['ghg category'].str.lower().str.strip()

# Initialize a new column to mark rows that were affected by double counting rules
df['match_method'] = ""


#def double_counting_gapit(row):
 #   output_dir if df.columns("supplier_clean") and if df.column("source_company_clean) in df.columns:
#	    print(" Double Counting")
#		    return df.columns{"supplier_clean", "source_company_clean}
#			    continue
# 'Travel': [ 'GT Nordics', 'Gapit', 'G Travel',
    


# Define the filtering rules based on company relationships and known overlaps

# Rule Set 1: NEP Switchboards
nep_switchboards = {
    'source_company': 'nep switchboards',
    'suppliers_to_null': [
        'g.t nordics as', 'gapit nordics as', 'qec nordics as', 'nordicepod services as'
    ],
    'suppliers_to_keep': [
        'cts nordics as', 'qec pt - quality evaluation center portugal, lda'
    ],
}

# Rule Set 2: GT Nordics
gt_nordics = {
    'source_company': 'gt nordics',
    'supplier': 'cts nordics as',
    'categories_to_null': [
        'restaurants and accomodation, transport',
        'buildings and infrastructure',
        'organisational activities'
    ]
}

# Rule Set 3: NordicEPOD
nordic_epod = {
    'source_company': 'nordicepod',
    'suppliers_to_null': [
        'cts nordics engineering',
        'sociedade unipessoal lda',
        'gapit nordics as',
        'navitas nordics as',
        'bimms, lda.',
        'nep swithboard as',
        'g.t nordics as',
        'caerus architects as',
        'bimms ic',
        'cts nordics as',
        'sd nordics as'
        'Nordic Crane AS',
        'nordic crane as',
        'nordic crane'
    ]
}

# Rule Set 4: Gapit
gapit = {
    'source_company': 'gapit',
    'suppliers_to_null': [
        'cts nordics as',
        'g.t nordics as',
        'volox electro nordics as',
        'nordic epod',
        'fortica',
        'NEP Switchboards',
        'gt nordics'
    ],
    'categories_to_null': [
        'accomodation',
        'electronics',
        'electrical equipment',
        'proffessional services and activities',
        'construction',
        'machinery',
        'road travel'
    ]
}


# Rule Set 5: =#------------------------------

















#------------------------------------------










# Apply Rule Set 1: NEP Switchboards
# Mark entries as double counted if they match the supplier list (excluding exceptions)
nep_mask = (
    (df['source_company_clean'] == nep_switchboards['source_company']) &
    (df['supplier_clean'].isin(nep_switchboards['suppliers_to_null'])) &
    (~df['supplier_clean'].isin([s.lower() for s in nep_switchboards['suppliers_to_keep']]))
)
df.loc[nep_mask, 'co2e (kg)'] = 0
df.loc[nep_mask, 'match_method'] = "Double counting – that's why 0"

# Apply Rule Set 2: GT Nordics
# If supplier is CTS Nordics AS and category is among the listed ones, mark as double counted
gt_mask = (
    (df['source_company_clean'] == gt_nordics['source_company']) &
    (df['supplier_clean'] == gt_nordics['supplier']) &
    (df['category_clean'].isin(gt_nordics['categories_to_null']))
)
df.loc[gt_mask, 'co2e (kg)'] = 0
df.loc[gt_mask, 'match_method'] = "Double counting – that's why 0"

# Apply Rule Set 3: NordicEPOD
# Any listed supplier in this group is considered duplicate
epod_mask = (
    (df['source_company_clean'] == nordic_epod['source_company']) &
    (df['supplier_clean'].isin(nordic_epod['suppliers_to_null']))
)
df.loc[epod_mask, 'co2e (kg)'] = 0
df.loc[epod_mask, 'match_method'] = "Double counting – that's why 0"

# Apply Rule Set 4: Gapit
# Only mark as double counted if both supplier and category match
gapit_mask = (
    (df['source_company_clean'] == gapit['source_company']) &
    (df['supplier_clean'].isin(gapit['suppliers_to_null'])) &
    (df['category_clean'].isin(gapit['categories_to_null']))
)
df.loc[gapit_mask, 'co2e (kg)'] = 0
df.loc[gapit_mask, 'match_method'] = "Double counting – that's why 0"

# Save the modified DataFrame to a new Excel file with the timestamp
df.to_excel(output_file, index=False)

print(f"File saved successfully to: {output_file}")
