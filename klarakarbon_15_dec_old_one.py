# Python 3.10+
# Requirements: pandas, os, datetime
# Author: Florian Demir (Sustainability Data Analyst)

import pandas as pd
import os
from datetime import datetime

# =============================================================================
# PATHS
# =============================================================================
base_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\All Together"

input_file = os.path.join(
    base_folder,
    "combined_klarakarbon_data_20251215_123419.xlsx"
)

now_str = datetime.now().strftime("%Y%m%d_%H%M")

output_file = os.path.join(
    base_folder,
    f"klarakarbon_double_counting_{now_str}.xlsx"
)

# =============================================================================
# LOAD DATA
# =============================================================================
if not os.path.exists(input_file):
    raise FileNotFoundError(f"Input file not found:\n{input_file}")

df = pd.read_excel(input_file)

# =============================================================================
# STANDARDIZE KEY COLUMNS
# =============================================================================
df['supplier_clean'] = df['Supplier'].astype(str).str.lower().str.strip()
df['source_company_clean'] = df['source_file'].astype(str).str.lower().str.strip()
df['category_clean'] = df['GHG Category'].astype(str).str.lower().str.strip()

df['match_method'] = ""

# =============================================================================
# RULE SETS (1–4)
# =============================================================================

# Rule Set 1: NEP Switchboards
nep_switchboards = {
    'source_file': 'nep switchboards',
    'suppliers_to_null': [
        'g.t nordics as',
        'gapit nordics as',
        'qec nordics as',
        'nordicepod services as'
    ],
    'suppliers_to_keep': [
        'cts nordics as',
        'qec pt - quality evaluation center portugal, lda'
    ],
}

# Rule Set 2: GT Nordics
gt_nordics = {
    'source_file': 'gt nordics',
    'supplier': 'cts nordics as',
    'categories_to_null': [
        'restaurants and accomodation, transport',
        'buildings and infrastructure',
        'organisational activities'
    ]
}

# Rule Set 3: NordicEPOD
nordic_epod = {
    'source_file': 'nordicepod',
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
        'sd nordics as',
        'nordic crane as'
    ]
}

# Rule Set 4: Gapit
gapit = {
    'source_file': 'gapit',
    'suppliers_to_null': [
        'cts nordics as',
        'g.t nordics as',
        'volox electro nordics as',
        'nordic epod',
        'fortica',
        'nep switchboards',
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

# =============================================================================
# APPLY RULES 1–4
# =============================================================================

nep_mask = (
    (df['source_company_clean'] == nep_switchboards['source_file']) &
    (df['supplier_clean'].isin(nep_switchboards['suppliers_to_null'])) &
    (~df['supplier_clean'].isin([s.lower() for s in nep_switchboards['suppliers_to_keep']]))
)
df.loc[nep_mask, ['co2e (kg)', 'match_method']] = [
    0,
    "Double counting – NEP Switchboards rule"
]

gt_mask = (
    (df['source_company_clean'] == gt_nordics['source_file']) &
    (df['supplier_clean'] == gt_nordics['supplier']) &
    (df['category_clean'].isin(gt_nordics['categories_to_null']))
)
df.loc[gt_mask, ['co2e (kg)', 'match_method']] = [
    0,
    "Double counting – GT Nordics rule"
]

epod_mask = (
    (df['source_company_clean'] == nordic_epod['source_file']) &
    (df['supplier_clean'].isin(nordic_epod['suppliers_to_null']))
)
df.loc[epod_mask, ['co2e (kg)', 'match_method']] = [
    0,
    "Double counting – NordicEPOD rule"
]

gapit_mask = (
    (df['source_company_clean'] == gapit['source_file']) &
    (df['supplier_clean'].isin(gapit['suppliers_to_null'])) &
    (df['category_clean'].isin(gapit['categories_to_null']))
)
df.loc[gapit_mask, ['co2e (kg)', 'match_method']] = [
    0,
    "Double counting – Gapit rule"
]

# =============================================================================
# RULE SET 5: CROSS-COMPANY DOUBLE COUNTING
# =============================================================================

cross_company_rules = {
    'gapit nordics': [
        'gt nordics as',
        'g.t nordics as',
        'nordicepod as',
        'nep switchboard as',
        'nordicepod services as',
        'nordicepod'
    ],
    'gt nordics': [
        'gapit nordics as',
        'nordicepod as',
        'nep switchboard as',
        'nordicepod services as',
        'nordicepod'
    ],
    'nep switchboards': [
        'gt nordics as',
        'g.t nordics as',
        'gapit nordics as',
        'nordicepod as',
        'nordicepod services as',
        'nordicepod'
    ],
    'fortica': [
        'gt nordics as',
        'g.t nordics as',
        'gapit nordics as',
        'nordicepod as',
        'nep switchboard as',
        'nordicepod services as',
        'nordicepod'
    ],
    'nordicepod': [
        'gt nordics as',
        'g.t nordics as',
        'gapit nordics as',
        'nep switchboard as'
    ]
}

for source_company, suppliers in cross_company_rules.items():
    mask = (
        (df['source_company_clean'] == source_company) &
        (df['supplier_clean'].isin(suppliers))
    )
    df.loc[mask, ['co2e (kg)', 'match_method']] = [
        0,
        f"Double counting – Cross-company rule ({source_company})"
    ]

# =============================================================================
# SAVE OUTPUT
# =============================================================================
df.to_excel(output_file, index=False)

print(f"File saved successfully to:\n{output_file}")
