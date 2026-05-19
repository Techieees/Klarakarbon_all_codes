import pandas as pd
import numpy as np
from datetime import datetime
import os

base_folder = "C:\Users\FlorianDemir\Desktop\Desktop- August\Datas\Klarakarbon\Output_Klarakarbon"
input_file = os.path.join(base_folder,"combined_klarakarbon_mapped_22_10_2025_11.37am.xlsx")
output_file = os.path.join(base_folder,"klarakarbon_double_counting.xlsx")

df = pd.read_excel(input_file)

df.columns = df.columns.str.strip().str.lower()

if "source_company" in df.columns:
    df["source_company"] = df["source_company"]. astype(str).str.strip().str.lower()
if "supplier" in df.columns:
    df["supplier"] = df["supplier"].astype(str).str.strip().str.lower()
    
    

def double_counting():
    if "source_company" not in df.columns or "source_company" not in df.columns:
        print("Missing source_company columns.")
        return df
    
for company, mapping in {
    "NEP Switchboards": {
        "G.T Nordics AS": 0,
        "Gapit Nordics AS": 0,
        "Qec Nordics AS": 0,
        "Nordicepod Services AS": 0,
    },
    "GT Nordics": {
        "CTS Nordics AS": 0,   
    },
    "Gapit": {
        "CTS Nordics AS": 0,
        "G.T Nordics AS": 0,
        "Volox Electro Nordics AS": 0,
        
        
    }
    
}






