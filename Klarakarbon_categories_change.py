import pandas as pd
import numpy as np
from datetime import datetime
import os


base_folder = r"C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\All Together"
input_file = os.path.join(base_folder, "combined_klarakarbon_fixed_20251022_101538.xlsx")  # 
output_file = os.path.join(base_folder, "combined_klarakarbon_mapped22.xlsx")

df= pd.read_excel(input_file)


mappings= {
        "NEP Switchboards": {
            "emissions related to energy production": "Scope 1 Direct Emissions", #Scope 1
            "Mobile Incineration": "Scope 1 Direct Emissions", #Scope 1
            "Purchased Electricity": "Scope 2 Electricity", #Scope 2
            "Fixed Assets": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Purchasing of goods and services" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Rental of premises or equipment": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Waste management" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Purchased transportation and distribution" : "Scope 3 Category 4+9 Transport Upstream and Downstream Transport", # Scope 3 Category 4+9 Transport 
            "Business Trips" : "Scope 3 Category 6 Business Travel", # Scope 3 Category 6 Business Travel
            "microsoft forms survey" : "Scope 3 Category 7 Employee Commuting", # Scope 3 Category 7 Employee Commuting
            "electricity averages applied per m2" : "Scope 3 Category 8 Leased Assets", #Scope 3 Category 8 Leased Assets  
        },
        
        
        "Gapit Nordics": {
            "Mobile Combustion": "Scope 1 Direct Emissions", #Scope 1
            "Purchased Electricity": "Scope 2 Electricity", # Scope 2
            "Capital Goods" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Employee Commuting" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Fuel and Energy Related Activities" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Investments" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Leased Assets (Upstream)" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Purchased Goods and Services" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Waste Generated in Operations" : "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Transportation and Distribution (Upstream)": "Scope 3 Category 4+9 Transport Upstream and Downstream Transport", # Scope 3 Category 4+9 Transport
            "Transportation and Distribution (Downstream)": "Scope 3 Category 4+9 Transport Upstream and Downstream Transport", # Scope 3 Category 4+9 Transport
            "Business Travel" : "Scope 3 Category 6 Business Travel", #  Scope 3 Category 6 Business Travel
            "microsoft forms survey" : "Scope 3 Category 7 Employee Commuting", # Scope 3 Category 7 Employee Commuting  
        },
        
        "NordicEPOD": {
            "Leaks and emissions of gases": "Scope 1 Direct Emissions", #Scope 1
            "Mobile incineration": "Scope 1 Direct Emissions", #Scope 1
            "Stationary combustion": "Scope 1 Direct Emissions", #Scope 1
            "Purchased electricity": "Scope 2 Electricity", # Scope 2 
            "Purchased steam, heating or cooliing": "Scope 2 Electricity", #Scope 2
            "Purchasing of goods and services": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Business trips' 'Insurance services including personal insurance…": "Scope 3 Category 1 Procurement", #Scope 3 Category 1 CHECK THIS AGAIN
            "Emissions related to energy production": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Fixed Assets": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Rental of premises or equipment": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Waste management": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Purchased transportation and distribution" : "Scope 3 Category 4+9 Transport Upstream and Downstream Transport", # Scope 3 Category 4+9 Transport
            "Business Trips" : "Scope 3 Category 6 Business Travel", # Scope 3 Category 6 Business Travel
            "microsoft forms survey" : "Scope 3 Category 7 Employee Commuting", # Scope 3 Category 7 Employee Commuting    
        },
        
        "GT Nordics": {
            "Mobile incineration": "Scope 1 Direct Emissions", #Scope 1
            "Purchased electricity": "Scope 2 Electricity", #Scope 2 
            "Purchasing of goods and services": "Scope 3 Category 1 Procurement", # Scope 3 Category 1
            "Rental of premises or equipment": "Scope 3 Category 1 Procurement", #Scope 3 Category 1
            "Waste management": "Scope 3 Category 1 Procurement", #Scope 3 Category 1 
            "Purchased transportation and distribution": "Scope 3 Category 1 Procurement", # Scope 3 Category 1
            "Business trips": "Scope 3 Category 6 Business Travel", # Scope 3 Category 6 Business Travel
            "microsoft forms survey": "Scope 3 Category 7 Employee Commuting", # Scope 3 Category 7 Employee Commuting       
        }
        
    }


def replace_ghg_categories(df, mappings):
    if "ghg category" not in df.columns:
        print("Column 'ghg category' not found.")
        return df
    for company, mapping_dict in mappings.items():
        mask = df["source_company"] == company
        df.loc[mask, "ghg category"] = df.loc[mask, "ghg category"].replace(mapping_dict)
    return df

df = replace_ghg_categories(df, mappings)


df.to_excel(output_file, index= False)
print(f" Updated file saved to {output_file}")

