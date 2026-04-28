"""Utility functions for financial reporting"""

import pandas as pd
import openpyxl


def get_data(url: str) -> pd.DataFrame:
    return pd.read_parquet(url)


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    df = df.assign(
        score=df["score"].fillna("S"),
        score_prev=df["score_prev"].fillna("N"),
        id_agent=df["id_agent"].where(df["id_agent"] == "AUTO", "MANUEL"),
    )
    return df


def open_file(path_file: str, df: pd.DataFrame):
    with pd.ExcelWriter(path_file, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        df.to_excel(writer, sheet_name="DATA", index=False)
    return df.head()


def fill_indicators(wb: openpyxl.Worksheet, config: list) -> None:
    """
    Fill the indicators in the Excel file with formulas.

    Args:
        path_file (str): Path to the Excel file.
        data_sheet (str, optional): Name of the data sheet. Defaults to 'DATA'.
    """
    # wb = load_workbook(path_file)
    # ws = wb['Indicateurs']

    config = [
        # Répartition PP/PM
        {'row': 8, 'formule': 'COUNTIF', 'args': [('B', 'PP')]},
        {'row': 9, 'formule': 'COUNTIF', 'args': [('B', 'PM')]},
        {'row': 10, 'formule': 'SUM', 'args': ['E8:E9']},
        
        # Scores V/O/R
        {'row': 14, 'formule': 'COUNTIFS', 'args': [('B', 'PP'), ('D', 'V')]},
        {'row': 15, 'formule': 'COUNTIFS', 'args': [('B', 'PP'), ('D', 'O')]},
        {'row': 16, 'formule': 'COUNTIFS', 'args': [('B', 'PP'), ('D', 'R')]},
        {'row': 17, 'formule': 'COUNTIFS', 'args': [('B', 'PP'), ('D', 'M')]},
        
        # DRC Complet
        {'row': 22, 'formule': 'COUNTIFS', 'args': [('B', 'PP'), ('G', "VRAI")]},
        {'row': 23, 'formule': 'COUNTIFS', 'args': [('B', 'PM'), ('G', "VRAI")]},
        {'row': 24, 'formule': 'SUM', 'args': ['E22:E23']},
        # Focus V/O avec DRC
        {'row': 28, 'formule': 'COUNTIFS', 'args': [('B', 'PP'), ('D', 'V')]},
        {'row': 29, 'formule': 'COUNTIFS', 'args': [('B', 'PM'), ('D', 'V')]},
        {'row': 30, 'formule': 'SUM', 'args': ['E28:E29']},
    ]

    for item in config:
        cell = f'E{item["row"]}'
        
        if item['formule'] == 'COUNTIF':
            col, val = item['args'][0]
            ws[cell] = f'=COUNTIF({data_sheet}!{col}:{col}, "{val}")'
            
        elif item['formule'] == 'COUNTIFS':
            criteria = [f'{data_sheet}!{col}:{col}, "{val}"' for col, val in item['args']]
            ws[cell] = f'=COUNTIFS({", ".join(criteria)})'
            
        elif item['formule'] == 'SUM':
            ws[cell] = f'=SUM({item["args"][0]})'

    

fill_indicators(path_file)

# if __name__ == "__main__" :
