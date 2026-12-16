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
    df_triage = df_triage.rename(columns = {"Field Name - Worker's Compensation Loss Run":'ALR_Field_Name',"Field Name - TTD Report":'ALR_Field_Name',"Field Name - Payment Transaction Report":'ALR_Field_Name','Column Letter':'index_col','Project Manager / Instructions':'Instructions'})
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

def create_mapping_dicts(directory):
    mapping_dict_wc = {}
    mapping_dict_ttd = {}
    mapping_dict_ptr = {}
    # df_loss_run = pd.read_excel('GB\\01162024_Sherwin_Williams\\SW_Loss_Run.xlsx', sheet_name='WC_Loss_Run', header=None,nrows=1)
    # df_loss_run = loss_run_trans(df_loss_run)
    # df_triage = pd.read_excel('GB\\01162024_Sherwin_Williams\\SW_Triage.xlsx', sheet_name='WC Loss Run', skiprows=25, usecols='B:D')
    # df_triage = triage_trans(df_triage)
    for root, _, files in os.walk(directory):
        print(f"Folder: {root}")
        print(files)
        df_loss_run = None
        df_ttd = None
        df_ptr = None
        df_triage_wc = None
        df_loss_run_wc = None
        triage_path = ''
        for file in files:
            if file.endswith('Loss_Run.xlsx'):
                df_loss_run = pd.read_excel(os.path.join(root, file), sheet_name=None)
                loss_run_path = os.path.join(root, file)
                df_loss_run_wc = pd.read_excel(os.path.join(root, file), sheet_name='WC_Loss_Run', header=None, nrows=1)
                print(f"Loaded Loss Run file: {file}")
                df_loss_run_wc = loss_run_trans(df_loss_run_wc)
            if file.endswith('Triage.xlsx'):
                df_triage_wc = pd.read_excel(os.path.join(root, file), sheet_name='WC Loss Run', skiprows=25, usecols='B:D')
                triage_path = os.path.join(root, file)
                print(f"Loaded Triage file: {file}")
                df_triage_wc = triage_trans(df_triage_wc)
        for file in files:
            if file.endswith('_TTD.xlsx'):
                df_ttd = pd.read_excel(os.path.join(root, file), sheet_name='TTD', header=None, nrows=1)
                print(f"Loaded TTD file: {file}")
                df_ttd = loss_run_trans(df_ttd)
                start_row = find_start_row(triage_path,'WC TTD Report')
                df_triage_ttd = pd.read_excel(triage_path, sheet_name='WC TTD Report', skiprows=start_row-1, usecols='B:D')
                df_triage_ttd = triage_trans(df_triage_ttd)
            if file.endswith('_PTR.xlsx'):
                df_ptr = pd.read_excel(os.path.join(root, file), sheet_name='PTR', header=None, nrows=1)
                print(f"Loaded PTR file: {file}")
                df_ptr = loss_run_trans(df_ptr)
                start_row = find_start_row(triage_path,'WC Payment Transaction Report')
                df_triage_ptr = pd.read_excel(triage_path, sheet_name='WC Payment Transaction Report', skiprows=start_row-1, usecols='B:D')
                df_triage_ptr = triage_trans(df_triage_ptr)
        if df_loss_run is not None:
            if df_ttd is None and 'TTD' in df_loss_run:
                df_ttd = pd.read_excel(loss_run_path, sheet_name='TTD', header=None, nrows=1)
                print("Loaded TTD from Loss_Run.xlsx sheet")
                df_ttd = loss_run_trans(df_ttd)
                start_row = find_start_row(triage_path,'WC TTD Report')
                df_triage_ttd = pd.read_excel(triage_path, sheet_name='WC TTD Report', skiprows=start_row-1, usecols='B:D')
                df_triage_ttd = triage_trans(df_triage_ttd)
            if df_ptr is None and 'PTR' in df_loss_run:
                df_ptr = pd.read_excel(loss_run_path, sheet_name='PTR', header=None, nrows=1)
                print("Loaded PTR from Loss_Run.xlsx sheet")  
                df_ptr = loss_run_trans(df_ptr)
                start_row = find_start_row(triage_path,'WC Payment Transaction Report')
                df_triage_ptr = pd.read_excel(triage_path, sheet_name='WC Payment Transaction Report', skiprows=start_row-1, usecols='B:D')
                df_triage_ptr = triage_trans(df_triage_ptr)
        try:
            df_joined_wc = pd.merge(df_triage_wc, df_loss_run_wc, on = 'index_col', how = 'inner')
            joined_dict_wc = dict(zip(df_joined_wc.Raw_Field_Name, df_joined_wc.ALR_Field_Name))
            mapping_dict_wc.update(joined_dict_wc)
            if df_ttd is not None:
                df_joined_ttd = pd.merge(df_triage_ttd, df_ttd, on = 'index_col', how = 'inner')
                joined_dict_ttd = dict(zip(df_joined_ttd.Raw_Field_Name, df_joined_ttd.ALR_Field_Name))
                mapping_dict_ttd.update(joined_dict_ttd)
            if df_ptr is not None:
                df_joined_ptr = pd.merge(df_triage_ptr, df_ptr, on = 'index_col', how = 'inner')
                joined_dict_ptr = dict(zip(df_joined_ptr.Raw_Field_Name, df_joined_ptr.ALR_Field_Name))
                mapping_dict_ptr.update(joined_dict_ptr)
        except: print("Transformation Error")
    return mapping_dict_wc, mapping_dict_ttd, mapping_dict_ptr

def triage_directory(directory):
    mapping_dict_wc, mapping_dict_ttd, mapping_dict_ptr = create_mapping_dicts(directory)
    tpa_name = directory.split("\\")[0]
    write_dict_to_file(mapping_dict_wc, tpa_name + "_Mapping_Dict_WC.json")
    write_dict_to_file(mapping_dict_ttd, tpa_name + "_Mapping_Dict_TTD.json")
    write_dict_to_file(mapping_dict_ptr, tpa_name + "_Mapping_Dict_PTR.json")



new_directory = 'W:\\TPA Triage Archive\\'
os.chdir(new_directory)

current_directory = os.getcwd()
print(current_directory)

corvel_directory = "CorVel\\"
ccmsi_directory = "CCMSI\\"
gb_directory = "GB\\"
helmsman_directory = "Helmsman\\"
esis_directory = "ESIS\\"
broadspire_directory = "Broadspire\\"
sedgwick_directory = "Sedgwick\\"
sentry_directory = "Sentry\\"
travelers_directory = "Travelers\\"
zurich_directory = "Zurich\\"
other_directory = "Other\\"

triage_directory(zurich_directory)
