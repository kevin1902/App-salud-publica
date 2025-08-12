import pandas as pd
from openpyxl import load_workbook
import os

EXCEL_FILE = "datos_vulnerabilidad.xlsx"

def guardar_registros(datos:dict):
    df_nuevo = pd.DataFrame([datos])
    
    if not os.path.exists(EXCEL_FILE):
        df_nuevo.to_excel(EXCEL_FILE, index=False)
    else:
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl", mode="a", if_sheet_exists="overlay") as writer:
            libro = load_workbook(EXCEL_FILE)
            hoja = libro.active
            start_row = hoja.max_row + 1
            df_nuevo.to_excel(writer, index=False, header=False, startrow=start_row-1)
            
                