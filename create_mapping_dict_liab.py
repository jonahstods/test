import numpy as np
import pandas as pd
import os
import string
import json
import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter, column_index_from_string

def write_dict_to_file(data, filename):
    """Writes a dictionary to a file in JSON format.
    Args:
        data (dict): The dictionary to write.
        filename (str): The name of the file to write to.
    """
    with open(filename, 'w') as file:
        json.dump(data, file, indent=4)

def excel_column_to_number(column_letter):
    column_number = 0
    for char in column_letter:
        column_number = column_number * 26 +(ord(char.upper()) - ord('A') + 1)
    return column_number

def increment_columns(col_name):
    return 1 + col_name

def triage_trans(df_triage):
    df_triage = df_triage.rename(columns = {"Field Name - Loss Run":'ALR_Field_Name',"Field Name - TTD Report":'ALR_Field_Name',"Field Name - Payment Transaction Report":'ALR_Field_Name','Column Letter':'index_col','Comments / Instructions for Data Team':'Instructions'})
    df_triage = df_triage.dropna(subset=['index_col'])
    df_triage = df_triage[pd.isnull(df_triage['Instructions'])]
    df_triage = df_triage.drop('Instructions', axis=1)
    df_triage['index_col'] = df_triage['index_col'].apply(excel_column_to_number)
    df_triage = df_triage[df_triage['index_col'] <= 200]
    return df_triage

def loss_run_trans(df_loss_run):    
    df_loss_run = df_loss_run.rename(columns=increment_columns)
    df_loss_run = df_loss_run.transpose()
    df_loss_run['index_col'] = df_loss_run.index
    df_loss_run = df_loss_run.rename(columns = {0:'Raw_Field_Name'})
    return df_loss_run

def find_start_row(path,sheet_name):
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except: print("Path Error")
    ws = wb[sheet_name]
    for row in ws.iter_rows(min_col=3,max_col=3):
        for cell in row:
            if cell.value == "Column Letter":
                start_row = row[0].row
    return start_row

def create_mapping_dict_liab(directory):
    mapping_dict_liab = {}
    for root, _, files in os.walk(directory):
        print(f"Folder: {root}")
        print(files)
        df_triage_liab = None
        df_loss_run_liab = None
        triage_path = ''
        for file in files:
            if file.endswith('LIAB_Loss_Run.xlsx'):
                df_loss_run_liab = pd.read_excel(os.path.join(root, file), sheet_name='LIAB_Loss_Run', header=None, nrows=1)
                print(f"Loaded Loss Run file: {file}")
                df_loss_run_liab = loss_run_trans(df_loss_run_liab)
            if file.endswith('Triage.xlsx'):
                triage_path = os.path.join(root, file)
                start_row = find_start_row(triage_path, 'LIAB_Loss_Run')
                df_triage_liab = pd.read_excel(triage_path, sheet_name='LIAB_Loss_Run', skiprows=start_row-1, usecols='B:D')
                print(f"Loaded Triage file: {file}")
                df_triage_liab = triage_trans(df_triage_liab)
        try:
            df_joined_liab = pd.merge(df_triage_liab, df_loss_run_liab, on = 'index_col', how = 'inner')
            joined_dict_liab = dict(zip(df_joined_liab.Raw_Field_Name, df_joined_liab.ALR_Field_Name))
            mapping_dict_liab.update(joined_dict_liab)
        except: print("Transformation Error")
    return mapping_dict_liab

def triage_directory(directory):
    mapping_dict_liab = create_mapping_dict_liab(directory)
    write_dict_to_file(mapping_dict_liab, "Master_Mapping_Dict_LIAB.json")

new_directory = 'W:\\TPA Triage Archive\\'
os.chdir(new_directory)

current_directory = os.getcwd()
print(current_directory)

liab_directory = "LIAB_Updated_Form\\"
triage_directory(liab_directory)