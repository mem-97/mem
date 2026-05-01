# -*- coding: utf-8 -*-
"""
Created on Thu Jun 12 16:47:22 2025

@author: mem
"""

import pandas as pd
import os 
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


def contar_decimales(num):
    from decimal import Decimal
    d = Decimal(str(round(num, 10)))  # o Decimal(numero).normalize()
    decimal_str = str(d).split('.')[-1]
    return len(decimal_str.rstrip('0')) if '.' in str(d) else 0


def df_CambiarColumns_dictColumns(df, diccionario):
    df_output = df.copy()
    COLUMNAS = [diccionario[col] if col in diccionario.keys() else col 
                                 for col in df.columns ]
    df_output.columns = COLUMNAS
    return df_output


def df_eliminar_filasnull(ws,n_col_ini, n_col_fin, row_excepcion = None):
    for row in range(ws.max_row, 0, -1):
        # Obtener celdas de la fila (desde columna 2 en adelante)
        valores = [ws.cell(row=row, column=col).value for col in range(n_col_ini, n_col_fin + 1)]
        
        # Verificar si todas las celdas excepto la primera están vacías
        if all(v is None or str(v).strip() == "" for v in valores):
            if isinstance(row_excepcion, type(None)):
                ws.delete_rows(row)
            elif isinstance(row_excepcion, list):
                if row not in row_excepcion:
                    ws.delete_rows(row)
            elif isinstance(row_excepcion, int):
                if row != row_excepcion:
                    ws.delete_rows(row)

def dfInfotecnicaLAT_to_dfmem(df):
    df_out = df.copy()
    
    return df_out
    
def dfInfotecnicaTR2_to_dfmem(df):
    import re
    df_CEN = df.copy()
    
    col_pos = df.shape[1]

    col_null = [ '-' for i in range(df.shape[0]) ]
    df_CEN.insert(col_pos, 'Conexión AT', col_null)
    df_CEN.insert(col_pos+1, 'Conexión BT', col_null)
    df_CEN.insert(col_pos+2, 'Desfase', col_null)

    for idx, row in df.iterrows():
        ONAN, ONAF, ONAF2 = row['ONAN[MVA]'], row['ONAF[MVA]'], row['ONAF2[MVA]']
        ## Determinación de la potencia nominal
        for p in [ONAF2, ONAF, ONAN]:
            if isinstance(p, (int,float)):
                pnom = p
                break
        ## Determinación de x1[pu]
        x1 = row['X1[%]'] *pnom/ row['P_x1[MW]']
        x0 = row['X0[%]'] *pnom/ row['P_x0[MW]']
        i0 = row['I0[%]'] *pnom/ row['P_i0[MVA]']
        
        ## Conexión de devanado
        match = re.match(r"([A-Z]+)([a-z]+)(\d+)", row['Grupo'])
        if match:
            dev_hv = match.group(1)
            dev_lv = match.group(2)
            phase = match.group(3)
            
        ## Se reescriben los valores en columnas existentes del DataFrame
        df_CEN.loc[idx, ['ONAN[MVA]', 'X1[%]', 'X0[%]', 'I0[%]']] = [pnom, x1, x0, i0]
        df_CEN.loc[idx, ['Conexión AT', 'Conexión BT', 'Desfase']] = [dev_hv.upper(), dev_lv.upper(), int(phase)]
    
    ## Se eliminan las columnas que no sirven
    df_CEN.drop(columns = ['Grupo', 'ONAF[MVA]', 'ONAF2[MVA]', 'P_x1[MW]', 'P_x0[MW]', 'P_i0[MVA]'], inplace = True)  
    
    dict_reemplazo_CEN = {
        'Nombre CEN': 'Nombre Type',
        'ONAN[MVA]': 'Sn[MVA]',
        }
    
    df_CEN.rename(columns = dict_reemplazo_CEN, inplace = True)
    return df_CEN


def dfInfotecnicaTR3_to_dfmem(df):
    import re
    df_CEN = df.copy()

    col_pos = df.shape[1]

    col_null = [ '-' for i in range(df.shape[0]) ]
    df_CEN.insert(col_pos, 'Conexión AT', col_null)
    df_CEN.insert(col_pos+1, 'Desfase AT', col_null)
    df_CEN.insert(col_pos+2, 'Conexión MT', col_null)
    df_CEN.insert(col_pos+3, 'Desfase MT', col_null)
    df_CEN.insert(col_pos+4, 'Conexión BT', col_null)
    df_CEN.insert(col_pos+5, 'Desfase BT', col_null)

    for idx, row in df.iterrows():
        # Lectura de Variables del df
        onan_AT, onaf1_AT, onaf2_AT= row['ONAN_at[MVA]'], row['ONAF_at[MVA]'], row['ONAF2_at[MVA]']
        onan_MT, onaf1_MT, onaf2_MT= row['ONAN_mt[MVA]'], row['ONAF_mt[MVA]'], row['ONAF2_mt[MVA]']
        onan_BT, onaf1_BT, onaf2_BT= row['ONAN_bt[MVA]'], row['ONAF_bt[MVA]'], row['ONAF2_bt[MVA]']
        x1_ATMT, x1_MTBT, x1_BTAT = row['X1_atmt[%]'], row['X1_mtbt[%]'], row['X1_btat[%]']
        x0_ATMT, x0_MTBT, x0_BTAT = row['X0_atmt[%]'], row['X0_mtbt[%]'], row['X0_btat[%]']
        px1_ATMT, px1_MTBT, px1_BTAT = row['Px1_atmt[MVA]'], row['Px1_mtbt[MVA]'], row['Px1_btat[MVA]']
        px0_ATMT, px0_MTBT, px0_BTAT = row['Px0_atmt[MVA]'], row['Px0_mtbt[MVA]'], row['Px0_btat[MVA]']
        grupo = row['Grupo']
        ## Determinación de la potencia nominal
        for p in [onaf2_AT, onaf1_AT, onan_AT]:
            if isinstance(p, (int,float)) and not np.isnan(p):
                pnom_AT = p
                break
        
        for p in [onaf2_MT, onaf1_MT, onan_MT]:
            if isinstance(p, (int,float)) and not np.isnan(p):
                pnom_MT = p
                break
        
        for p in [onaf2_BT, onaf1_BT, onan_BT]:
            if isinstance(p, (int,float)) and not np.isnan(p):
                pnom_BT = p
                break
        
        ## Determinación de Reactancias de secuencia
        x1_ATMT = x1_ATMT * (min(pnom_AT,pnom_MT)/px1_ATMT)
        x0_ATMT = x0_ATMT * (min(pnom_AT,pnom_MT)/px0_ATMT)
        x1_MTBT = x1_MTBT * (min(pnom_MT,pnom_BT)/px1_MTBT)
        x0_MTBT = x0_MTBT * (min(pnom_MT,pnom_BT)/px0_MTBT)
        x1_BTAT = x1_BTAT * (min(pnom_BT,pnom_AT)/px1_BTAT)
        x0_BTAT = x0_BTAT * (min(pnom_BT,pnom_AT)/px0_BTAT)
        
        #Grupo de conexión
        match = re.match(r"([A-Z]+)([a-z]+)(\d+)([a-z]+)(\d+)", grupo)
        match2 = re.match(r"([A-Z]+)(\d+)([a-z]+)(\d+)([a-z]+)(\d+)", grupo)
        # Casos YNyn0D0
        if match:
            dev_at = match.group(1)
            dev_mt = match.group(2)
            dev_bt = match.group(4)
            phase_at = 0
            phase_mt = match.group(3)
            phase_bt = match.group(5)
            # Especificación para transformadores monofásicos.
            if dev_mt == 'a':
                dev_mt = dev_at
                phase_mt = 0
        # Casos YN0yn0D0
        elif match2:
            dev_at = match2.group(1)
            dev_mt = match2.group(3)
            dev_bt = match2.group(5)
            phase_at = match2.group(2)
            phase_mt = match2.group(4)
            phase_bt = match2.group(6)
            # Especificación para transformadores monofásicos.
            if dev_mt == 'a':
                dev_mt = dev_at
                phase_mt = 0
            
        
        ## Se reescriben los valores en columnas existentes del DataFrame
        df_CEN.loc[idx, ['ONAN_at[MVA]', 'ONAN_mt[MVA]', 'ONAN_bt[MVA]']] = [pnom_AT, pnom_MT, pnom_BT]
        df_CEN.loc[idx, ['X1_atmt[%]', 'X1_mtbt[%]', 'X1_btat[%]']] = [x1_ATMT, x1_MTBT, x1_BTAT]
        df_CEN.loc[idx, ['X0_atmt[%]', 'X0_mtbt[%]', 'X0_btat[%]']] = [x0_ATMT, x0_MTBT, x0_BTAT]
        # df_CEN.loc[idx, ['ONAN_at[MVA]', 'X1[%]', 'X0[%]', 'I0[%]']] = [pnom, x1, x0, i0]
        df_CEN.loc[idx, ['Conexión AT', 'Desfase AT' ,'Conexión MT', 'Desfase MT' ,'Conexión BT', 'Desfase BT']] = [
            dev_at.upper(), int(phase_at) ,dev_mt.upper(), int(phase_mt) , dev_bt.upper() ,int(phase_bt)
            ]

    ## Se eliminan las columnas que no sirven
    columns_drop = ['ONAF_at[MVA]', 'ONAF_mt[MVA]', 'ONAF_bt[MVA]',
                    'ONAF2_at[MVA]', 'ONAF2_mt[MVA]', 'ONAF2_bt[MVA]',
                    'Px1_atmt[MVA]', 'Px1_mtbt[MVA]', 'Px1_btat[MVA]',
                    'Px0_atmt[MVA]', 'Px0_mtbt[MVA]', 'Px0_btat[MVA]',
                    'P_I0[MVA]', 'Grupo']

    df_CEN.drop(columns = columns_drop, inplace = True)
    
    ## Renombre de columnas para generar consistencia
    dict_reemplazo_CEN = {
        'ONAN_at[MVA]': 'Sn_at[MVA]',
        'ONAN_mt[MVA]': 'Sn_mt[MVA]',
        'ONAN_bt[MVA]': 'Sn_bt[MVA]',
        }

    df_CEN.rename(columns = dict_reemplazo_CEN, inplace = True)
    
    return df_CEN

def dict_Infotecnica_to_dfmem_LAT():
    dict_LAT = {'Nombre': 'Nombre Type/Nombre CEN',
               '1.1 Tensión nominal': 'Vnom[kV]',
               '1.2 Longitud conductor': 'Largo[km]',
               '1.3 Resistencia de secuencia positiva a 20°C (50 Hz)': 'R1[Ω/km]',
               '1.4 Reactancia de Secuencia positiva  X (50Hz)' : 'X1[Ω/km]',
               '1.5 Susceptancia de secuencia positiva B (50Hz)' : 'S1[Ω/km]',
               '1.6 Resistencia de secuencia cero  Ro a 20°C (50 Hz)' : 'R0[Ω/km]',
               '1.7 Reactancia de secuencia cero  Xo (50Hz)' :'X0[Ω/km]',
               '1.8 Susceptancia de secuencia cero Bo (50Hz)' : 'S0[Ω/km]',
               '1.9 Límite térmico permanente en verano con sol 25°C' : 'Inom[kA]'
               }
    return dict_LAT


def dict_Infotecnica_to_dfmem_TR2():
    dict_TR2 = {'Nombre': 'Nombre Type/Nombre CEN',
               '2.1 Capacidad nominal AT': 'ONAN[MVA]',
               '2.2 Capacidad máxima con refrigeración forzada AT': 'ONAF[MVA]',
               '2.4 Capacidad nominal con refrigeración forzada (ONAF II, OFWF II, OFAF II, ODAF II u otro,  según corresponda)  (Artículo 17 Anexo Técnico 03/2025)' : 'ONAF2[MVA]',
               '2.7 Tensión nominal AT (f-f) el equipo' : 'Vat[kV]',
               '2.7 Tensión nominal BT (f-f) del equipo' : 'Vbt[kV]',
               '2.8 Impedancia de secuencia positiva tap central Z' :'X1[%]',
               '2.9 Potencia utilizada para calcular impedancias de secuencia positiva tap central' : 'P_x1[MW]',
               '2.10 Impedancia de secuencia cero Tap Central Z' : 'X0[%]',
               '2.11 Potencia utilizada para calcular las impedancias de secuencia cero Tap central' : 'P_x0[MW]',
               '2.16 Pérdidas en el cobre de la prueba de cortocircuito Tap central' : 'Pcu[kW]',
               '2.17 Resistencia de neutro a tierra AT Re' : 'Rn_at[Ω]',
               '2.17 reactancia de neutro a tierra AT Xe': 'Xn_at[Ω]',
               '2.17 Resistencia de neutro a tierra BT Re' : 'Rn_bt[Ω]',
               '2.17 reactancia de neutro a tierra BT Xe' : 'Xn_bt[Ω]',
               '2.23 Grupo de conexión' : 'Grupo',
               '2.24 Corriente en vacío %' : 'I0[%]',
               '2.24 Potencia base utilizada para calcular la corriente en vacío %' : 'P_i0[MVA]',
               '2.24 Pérdidas en vacío sec(+) Pfe' : 'Pfe[kW]'
                }
    return dict_TR2


def dict_Infotecnica_to_dfmem_TR3():
    dict_TR3 = {'Nombre' : 'Nombre Type/Nombre CEN',
               '3.1 Capacidad nominal AT' : 'ONAN_at[MVA]',
               '3.1 Capacidad nominal MT' : 'ONAN_mt[MVA]',
               '3.1 capacidad nominal BT' : 'ONAN_bt[MVA]',
               '3.2 Capacidad máxima con refrigeración forzada AT' : 'ONAF_at[MVA]',
               '3.2 Capacidad máxima con refrigeración forzada MT' : 'ONAF_mt[MVA]',
               '3.2 Capacidad máxima con refrigeración forzada BT' : 'ONAF_bt[MVA]',
               '3.3 Capacidad máxima con refrigeración forzada AT (siguientes etapas)' : 'ONAF2_at[MVA]',
               '3.3 Capacidad máxima con refrigeración forzada MT (siguientes etapas)' : 'ONAF2_mt[MVA]',
               '3.3 Capacidad máxima con refrigeración forzada BT (siguientes etapas)' : 'ONAF2_bt[MVA]',
               '3.7 Tensión nominal AT (f-f) del equipo' : 'Vat[kV]',
               '3.7 Tensión nominal MT (f-f) del equipo' : 'Vmt[kV]',
               '3.7 Tensión nominal BT (f-f) del equipo' : 'Vbt[kV]',
               '3.8 Impedancia secuencia positiva AT-MT tap central Z' : 'X1_atmt[%]',
               '3.9 Potencia utilizada para calcular la impedancia de secuencia positiva AT-MT tap central' : 'Px1_atmt[MVA]',
               '3.8 Impedancia secuencia positiva  MT-BT Tap central Z' : 'X1_mtbt[%]' ,
               '3.9 Impedancia secuencia positiva  MT-BT Tap Central Pbase' : 'Px1_mtbt[MVA]',
               '3.8 Impedancia secuencia positiva  BT-AT tap central Z' : 'X1_btat[%]',
               '3.9 Impedancia secuencia positiva  BT-AT tap central Pbase' : 'Px1_btat[MVA]',
               '3.10 Impedancia secuencia cero AT-MT' : 'X0_atmt[%]',
               '3.11 Potencia utilizada para calcular impedancia secuencia cero AT-MT' : 'Px0_atmt[MVA]',
               '3.10 Impedancia secuencia cero MT-BT' : 'X0_mtbt[%]',
               '3.11 Potencia utilizada para calcular impedancia secuencia cero MT-BT' : 'Px0_mtbt[MVA]',
               '3.10 Impedancia secuencia cero BT-AT' : 'X0_btat[%]',
               '3.11 Potencia utilizada para calcular impedancia secuencia cero BT-AT' : 'Px0_btat[MVA]',
               '3.16 Pérdidas en el cobre AT-MT  tap central' : 'Pcu_atmt[kW]',
               '3.16 Pérdidas en el Cobre MT-BT Tap Central' : 'Pcu_mtbt[kW]',
               '3.16 Pérdidas en el cobre BT-AT tap central' : 'Pcu_btat[kW]',
               '3.23 Grupo de conexión' : 'Grupo',
               '3.17 Reactancia de neutro a tierra AT Xe' : 'Xn_at[Ω]' ,
               '3.17 Resistencia de neutro a tierra AT Re' : 'Rn_at[Ω]',
               '3.17 Reactancia de neutro a tierra MT Xe' : 'Xn_mt[Ω]',
               '3.17 Resistencia de neutro a tierra MT Re' : 'Rn_mt[Ω]',
               '3.17 Reactancia de Neutro a Tierra BT Xe' : 'Xn_bt[Ω]',
               '3.17 Resistencia de neutro a tierra BT Re' : 'Rn_bt[Ω]',
               '3.24 Corriente en vacío %' : 'I0[%]',
               '3.24 Potencia base utilizada para calcular la corriente en vacío %' : 'P_I0[MVA]',
               '3.24 Pérdidas en vacío' : 'Pfe[kW]', 
               }
    return dict_TR3


def dict_PWF_to_dfmem_LAT():
    dict_LAT = {
        'loc_name': 'Nombre PWF',
        'typ_id.loc_name': 'Nombre Type/Nombre CEN',
        'typ_id.uline': 'Vnom[kV]',
        'dline': 'Largo[km]',
        'typ_id.rline': 'R1[Ω/km]',
        'typ_id.xline' : 'X1[Ω/km]',
        'typ_id.bline' : 'S1[Ω/km]',
        'typ_id.rline0' : 'R0[Ω/km]',
        'typ_id.xline0' :'X0[Ω/km]',
        'typ_id.bline0' : 'S0[Ω/km]',
        'typ_id.sline' : 'Inom[kA]'
        }
    return dict_LAT

def dict_PWF_to_dfmem_TR2():
    dict_TR2 = {
        'loc_name': 'Nombre PWF',
        'typ_id.loc_name': 'Nombre Type/Nombre CEN',
        'typ_id.strn' : 'Sn[MVA]',
        'typ_id.utrn_h' : 'Vat[kV]',
        'typ_id.utrn_l' : 'Vbt[kV]',
        'typ_id.uktr' : 'X1[%]',
        'typ_id.pcutr' : 'Pcu[kW]',
        'typ_id.uk0tr' : 'X0[%]',
        'typ_id.tr2cn_h' : 'Conexión AT',
        'typ_id.tr2cn_l' : 'Conexión BT',
        'typ_id.nt2ag' : 'Desfase',
        'typ_id.curmg' : 'I0[%]',
        'typ_id.pfe' : 'Pfe[kW]',
        're0tr_h' : 'Rn_at[Ω]',
        'xe0tr_h' : 'Xn_at[Ω]',
        're0tr_l' : 'Rn_bt[Ω]',
        'xe0tr_l' : 'Xn_bt[Ω]',
        }
    return dict_TR2

def dict_PWF_to_dfmem_TR3():
    dict_TR3 = {
        'loc_name': 'Nombre PWF',
        'typ_id.loc_name': 'Nombre Type/Nombre CEN',
        'typ_id.strn3_h' : 'Sn_at[MVA]',
        'typ_id.strn3_m' : 'Sn_mt[MVA]',
        'typ_id.strn3_l' : 'Sn_bt[MVA]',
        'typ_id.utrn3_h' : 'Vat[kV]',
        'typ_id.utrn3_m' : 'Vmt[kV]',
        'typ_id.utrn3_l' : 'Vbt[kV]',
        'typ_id.tr3cn_h' : 'Conexión AT',
        'typ_id.tr3cn_m' : 'Conexión MT',
        'typ_id.tr3cn_l' : 'Conexión BT',
        'typ_id.nt3ag_h' : 'Desfase AT',
        'typ_id.nt3ag_m' : 'Desfase MT',
        'typ_id.nt3ag_l' : 'Desfase BT',
        'typ_id.uktr3_h' : 'X1_atmt[%]',
        'typ_id.uktr3_m' : 'X1_mtbt[%]',
        'typ_id.uktr3_l' : 'X1_btat[%]',
        'typ_id.pcut3_h' : 'Pcu_atmt[kW]',
        'typ_id.pcut3_m' : 'Pcu_mtbt[kW]',
        'typ_id.pcut3_l' : 'Pcu_btat[kW]',
        'typ_id.uk0hm' : 'X0_atmt[%]',
        'typ_id.uk0ml' : 'X0_mtbt[%]',
        'typ_id.uk0hl' : 'X0_btat[%]',
        'typ_id.curm3' : 'I0[%]',
        'typ_id.pfe' : 'Pfe[kW]',
        're0h' : 'Rn_at[Ω]',
        'xe0h' : 'Xn_at[Ω]',
        're0m' : 'Rn_mt[Ω]',
        'xe0m' : 'Xn_mt[Ω]',
        're0l' : 'Rn_bt[Ω]',
        'xe0l' : 'Xn_bt[Ω]',
        }
    return dict_TR3


def dict_reverse(dict_):
    new_dict = { v: k for k, v in dict_.items()}
    return new_dict

                    
def existehoja(filepath_xlsx, sheet_name):
    xlsx = pd.ExcelFile(filepath_xlsx)
    return True if sheet_name in xlsx.sheet_names else False


def file_CopyPaste(filename, filepath_copy, filepath_paste):
    import shutil
    for root, dirs, files in os.walk(filepath_copy):
        ruta_copy = os.path.join(root, filename)
        existe_archivo = os.path.isfile(ruta_copy)
        if existe_archivo:
            ruta_relativa = os.path.relpath(root, filepath_copy)
            folder_paste = os.path.join(filepath_paste, ruta_relativa)
            ruta_paste= os.path.join(folder_paste, filename)
            shutil.copy2(ruta_copy, ruta_paste)
            print(f"Copiado: {ruta_copy} -> {ruta_paste}")


def GetOrCreateFolder(filepath_folder):
    from pathlib import Path
    carpeta = Path(filepath_folder)
    # Crear la carpeta si no existe
    carpeta.mkdir(parents=True, exist_ok=True)
    return str(carpeta)

def if_able_to_float(num):
    try:
        float(num)
        return(True)
    except (ValueError, TypeError):
        return(False)

def if_int(num):
    if contar_decimales(num) == 0:
        return True
    else:
        return False


def infotecnica_param(df_obj, df_CEN, diccionario):
    ## Columnas adicionales
    df_general = ['Nombre PWF']
    ## Columnas del diccionario
    df_columns = df_general + list(diccionario.values())
    
    ## Creación Matriz DATA
    nrows = len(df_obj)
    ncols = len(diccionario) + len(df_general)
    DATA = np.empty((nrows, ncols), dtype = object)
    
    # Extracción de datos de xlsx Infotecnica según los Inputs
    columns_CEN = list(diccionario.keys())
    for i, row in df_obj.iterrows():
        name_PWF , name_CEN = row['Nombre Digsilent'], row['Nombre Infotecnica']
        # print(f'NamePWF: {name_PWF} - NameCEN: {name_CEN}')
        filtro = (df_CEN['Nombre'] == name_CEN)
        DATA_obj = df_CEN[filtro]
        # Extracción de datos desde xlsx infotécnica
        DATA_CEN = [ DATA_obj[col].iloc[0]  for col in columns_CEN]
        DATA[i,:] = np.array([name_PWF] + DATA_CEN, dtype = object)
    
    df = pd.DataFrame(DATA, columns = df_columns)
    return df

def IsCellMerged(cell, ws):
    for rango in ws.merged_cells.ranges:
        if cell.coordinate in rango:
            return True
    return False

def IsStartOfMergeCell(cell, ws):
    for rango in ws.merged_cells.ranges:
        if cell.coordinate in rango:
            # Si la celda está en un merge cell y es la celda inicial
            if cell.row == rango.min_row and cell.column == rango.min_col:
                return True
            # Si la celda está en un merge cell y no es la celda inicial
            else:
                return False
    return False
                
def IsZeroOrString(x):
    if x == 0 or isinstance(x, str):
        return True
    else:
        return False

def NTSyCS_5_19(kV):
    # Tensiones aceptables para estado normal - NTSyCS 2025
    if kV >=500:
        puMin , puMax = [0.97,1.03]
    elif 500 > kV >= 200:
        puMin , puMax = [0.95,1.05]
    else:
        puMin , puMax = [0.93,1.07]
    return [puMin, puMax]


def NTSyCS_5_23(kV):
    # Tensiones aceptables para estado con contingencia - NTSyCS 2025
    if kV >=500:
        puMin , puMax = [0.95,1.05]
    elif 500 > kV >= 200:
        puMin , puMax = [0.93,1.07]
    else:
        puMin , puMax = [0.90,1.10]
    return puMin, puMax


def obtener_y0(xdata, ydata, x0):
    xdata = np.array(xdata) if isinstance(xdata, list) else xdata
    ydata = np.array(ydata) if isinstance(ydata, list) else ydata
    idx = np.argmin(np.abs(xdata - x0))
    return ydata[idx]

def Print_ComplexNumbre_MagPhase(num_complx, decimals = 3):
    mag = abs(num_complx)
    phase = np.angle(num_complx) * 180 / 3.141592654
    print(f'{mag} /_ {phase}°')
    
def PWF_COCI_ResultadosComparativa(escenario0, escenario1, filepath_output_xlsx,
                               font = 'Times New Roman', fontsize= 12, decimals = 2, bin_round = False):
    print('-- Comienza Procesamiento de Datos para Comparativa Escenarios --')
    # Lectura de Excel
    DATA = pd.read_excel(filepath_output_xlsx, sheet_name = 'raw_data')
    FALLAS = DATA['Falla'].dropna().unique().tolist()
    ESCENARIOS = [escenario0, escenario1]
    BARRAS = DATA['Nombre Digsilent'].dropna().unique().tolist()

    for falla in FALLAS:
        # Se considera una columna más para fallas a tierra
        if 'FT' in falla:
            df_columns = ['Barra','Ikss','Ip','Ib','Idc','Iasi','Ik','Ith','I0x3','XtoR[-]']
        else:
            df_columns = ['Barra','Ikss','Ip','Ib','Idc','Iasi','Ik','Ith','XtoR[-]']
        # Creación de matriz nula
        nbus = len(BARRAS)
        ncols = len(df_columns)
        DATA_comparativa = np.zeros((nbus, ncols*2 +1), dtype = object)
        # Contador de columnas
        j = 0
        for escenario in ESCENARIOS:
            # print(escenario)
            filtro = (DATA['Escenario'] == escenario) & (DATA['Falla'] == falla)
            df = DATA[filtro]
            # Se renombra el index para la lectura de datos
            df.index = (df['Nombre Digsilent'])
            # Contador de filas
            i = 0
            for barra in BARRAS:
                # Extracción de la raw_data
                name_informe = df.at[barra,'Nombre Informe']
                Ikss = max(df.at[barra,'m:Ikss:A'], df.at[barra,'m:Ikss:B'] , df.at[barra,'m:Ikss:C'])
                Ip = max(df.at[barra,'m:Ip:A'], df.at[barra,'m:Ip:B'] , df.at[barra,'m:Ip:C'])
                Ib = max(df.at[barra,'m:Ib:A'], df.at[barra,'m:Ib:B'] , df.at[barra,'m:Ib:C'])
                Idc = df.at[barra,'Idc NTSyCS']
                Iasi = df.at[barra,'Iasy NTSyCS']
                Ik = max(df.at[barra,'m:Ik:A'], df.at[barra,'m:Ik:B'] , df.at[barra,'m:Ik:C'])
                Ith = max(df.at[barra,'m:Ith:A'], df.at[barra,'m:Ith:B'] , df.at[barra,'m:Ith:C'])
                if 'FT' in falla:
                    I0x3 = max(df.at[barra,'m:Ith:A'], df.at[barra,'m:Ith:B'] , df.at[barra,'m:Ith:C'])
                XtoR = df.at[barra,'m:XtoR']
                # Ingreso de datos por escenario y por falla
                if 'FT' in falla:
                    DATA_comparativa[i,j:j+ncols] = np.array([name_informe, Ikss, Ip, Ib, Idc, Iasi, Ik, Ith, I0x3, XtoR], dtype = object)
                else:
                    DATA_comparativa[i,j:j+ncols] = np.array([name_informe, Ikss, Ip, Ib, Idc, Iasi, Ik, Ith, XtoR], dtype = object)
                i += 1
            j += ncols
        
        # Escritura de la columna ΔIkss [%]
        for i in range(nbus):
            DATA_comparativa[i,-1] = 100 * (DATA_comparativa[i,1+ncols] - DATA_comparativa[i,1]) / DATA_comparativa[i,1]
        
        df_ScenFalla = pd.DataFrame(DATA_comparativa, columns = df_columns*2 + ['ΔIkss [%]'])
        # Se recorta el nombre de la hoja para evitar problemas
        ESCENARIOS_NameSheet = [ scen[:] if len(scen) <= 10 else scen[:10] for scen in ESCENARIOS ]
        name_sheet = '_'.join(['COM'] + ESCENARIOS_NameSheet + [f'{falla}']) 
        xlsx_Export(df_ScenFalla, filepath_output_xlsx, name_sheet )
        print(f'->Escritura de Hoja: ResultadosCOCI.xlsx - {name_sheet}' )
        
    # Formato mem Para Resultados
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.styles.borders import Border, Side

    workbook = load_workbook(filename = filepath_output_xlsx)
     
    thin_border = Border(left=Side(style='thin'), 
                         right=Side(style='thin'), 
                         top=Side(style='thin'), 
                         bottom=Side(style='thin'))

    font_normal = Font(name = font, size = fontsize )
    font_resaltado = Font(name = font, size = fontsize, bold = True )
    font_alertaNTSyCS = Font(name = font, size = fontsize , color = '00CC0000')
    fill_alertaNTSyCS = PatternFill(patternType='solid', fgColor='00FFCCCC')
    limite_alertaNTSyCS = 3 # en Porcenaje
    number_format = '#,##0.' + decimals * '0' if decimals > 0 else '#,##0'
    
    for sheet_name in workbook.sheetnames:
        if 'COM_' in sheet_name:
            ws = workbook[sheet_name]
            # Se agrega fila y remueve columna index
            ws.delete_cols(1)
            ws.insert_rows(1)
            # Eliminación de segunda columna de Barra
            ncols_porEscenario = ((ws.max_column-1) /2)
            ws.delete_cols(int(ncols_porEscenario + 1))
            
            ## Escritura de Hoja
            nrow = ws.max_row
            ncol = ws.max_column
            
            nvars_porEscenario = (ws.max_column - 2) / 2
            # Escritura de fila 1
            ws.cell( row = 1, column = 1).value = 'Barra'
            ws.merge_cells(start_row = 1, end_row = 1, start_column = 2, end_column = nvars_porEscenario + 1)
            ws.merge_cells(start_row = 1, end_row = 1, start_column = 2 + nvars_porEscenario, end_column = ncol-1 )
            
            ws.cell( row = 1, column = 2).value = escenario0
            ws.cell( row = 1, column = 2 + nvars_porEscenario).value = escenario1
            ws.cell( row = 1, column = ncol).value = 'ΔIkss [%]'
            
            # MergeCells fila 1 y 2
            ws.merge_cells(start_row = 1, end_row = 2, start_column = 1, end_column = 1)
            ws.merge_cells(start_row = 1, end_row = 2, start_column = ncol, end_column = ncol)
            
            # Formato para todo el excel
            for i in range(1, nrow+1):
                for j in range(1, ncol+1):
                    ws.cell( row = i, column = j).font = font_normal
                    ws.cell( row = i, column = j).border = thin_border
                    # Resaltado de encabezados para primera y segunda fila
                    if i == 1 or i == 2:
                        ws.cell( row = i, column = j).font = font_resaltado
                    # Seteo de alineamiento
                    if isinstance( ws.cell( row = i, column = j).value, str):
                        ws.cell( row = i, column = j).alignment = Alignment(horizontal='center', vertical = 'center', wrap_text=False )
                    elif isinstance( ws.cell( row = i, column = j).value, (float,int)):
                        if bin_round:
                            ws.cell( row = i, column = j).value = round( ws.cell( row = i, column = j).value, decimals )
                        ws.cell( row = i, column = j).number_format = number_format
                        ws.cell( row = i, column = j).alignment = Alignment(horizontal='right', vertical = 'center')
            
            # Formato para NTSyCS
            for i in range(3, nrow+1):
                if ws.cell( row = i, column = ncol).value > limite_alertaNTSyCS:
                    ws.cell( row = i, column = j).font = font_alertaNTSyCS
                    ws.cell( row = i, column = ncol).fill = fill_alertaNTSyCS
                    
            workbook.save(filename = filepath_output_xlsx)
    print('✅✅ Formato de Archivo ResultadosCOCI.xlsx ✅✅')
    print('-----------------------------------------------------------------\n')


def PWF_COCI_ResultadosImaxResumen(filepath_output_xlsx,
                               font = 'Times New Roman', fontsize = 12, decimals = 2, bin_round = False):
    print('-- Comienza Procesamiento de Datos de Tabla General: Imax y falla por Escenario--')
    DATA = pd.read_excel(filepath_output_xlsx, sheet_name = 'raw_data')
    ESCENARIOS = DATA['Escenario'].dropna().unique().tolist()
    BARRAS = DATA['Nombre Informe'].dropna().unique().tolist()
    nbus = len(BARRAS)
    # Nombre de columnas del DataFrame final

    df_columns = ['Barra', 'Ikss', 'Ikss', 'Ip', 'Ip', 'Ib', 'Ib', 'Idc', 'Idc', 'Iasi', 'Iasi',
                  'Ik', 'Ik', 'Ith', 'Ith', 'I0x3', 'I0x3']
    ncols = len(df_columns)

    for escenario in ESCENARIOS:
        # Creación de Matriz de Datos
        DATA_scen = np.zeros((nbus, ncols), dtype = object)
        for i, barra in enumerate(BARRAS):
            # Filtrado del raw_data 
            filtro = (DATA['Escenario'] == escenario) & (DATA['Nombre Informe'] == barra)
            df = DATA[filtro]
            
            # Creación de fila de datos
            DATA_scen[i,0] = barra
            
            # Obtención máxima corriente y Falla por grupo de Corrientes
            COLS = [ ['m:Ikss:A', 'm:Ikss:B', 'm:Ikss:C'],
                     ['m:Ip:A', 'm:Ip:B', 'm:Ip:C'],
                     ['m:Ib:A','m:Ib:B', 'm:Ib:C'],
                     ['Idc NTSyCS'],
                     ['Iasy NTSyCS'],
                     ['m:Ik:A', 'm:Ik:B', 'm:Ik:C'],
                     ['m:Ith:A', 'm:Ith:B', 'm:Ith:C'],
                     ['m:I0x3']
                     ]
            j = 1
            for cols in COLS:
                maximos = df[cols].max(axis=1)
                indice_Imax = maximos.idxmax()
                Imax = maximos.at[indice_Imax]
                falla = df.at[indice_Imax,'Falla']
                DATA_scen[i,j] = Imax
                DATA_scen[i,j+1] = falla
                j += 2

        df_export = pd.DataFrame(DATA_scen, index = BARRAS, columns = df_columns )
        name_sheet = 'Imax_' + escenario
        xlsx_Export(df_export, filepath_output_xlsx, name_sheet)
        print(f'->Escritura de Tabla Resumen: ResultadosCOCI.xlsx - {name_sheet}' )
    
    # Formato mem Para Resultados
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment
    from openpyxl.styles.borders import Border, Side

    workbook = load_workbook(filename = filepath_output_xlsx)
     
    thin_border = Border(left=Side(style='thin'), 
                         right=Side(style='thin'), 
                         top=Side(style='thin'), 
                         bottom=Side(style='thin'))

    font_normal = Font(name = font, size = fontsize )
    font_resaltado = Font(name = font, size = fontsize, bold = True )
    number_format = '#,##0.' + decimals * '0' if decimals > 0 else '#,##0'
    
    for sheet_name in workbook.sheetnames:
        if 'Imax_' in sheet_name:
            ws = workbook[sheet_name]
            # Se agrega fila y remueve columna index
            ws.delete_cols(1)
            ws.insert_rows(2)
            nrow = ws.max_row
            ncol = ws.max_column
            # Escritura de fila 2 
            for j in range(2, ncol+1):
                ws.cell( row = 2, column = j).value = '[kA]' if j % 2 == 0 else 'Falla'
            ## Unir celdas
            ws.merge_cells(start_row=1, end_row = 2, start_column= 1, end_column= 1)
            for j in range(2, ncol+1, 2):
                ws.merge_cells(start_row=1, end_row = 1, start_column= j, end_column= j+1)
            # Formato para todo el excel
            for i in range(1, nrow+1):
                for j in range(1, ncol+1):
                    ws.cell( row = i, column = j).font = font_normal
                    ws.cell( row = i, column = j).border = thin_border
                    # Resaltado de encabezados para primera fila
                    if i == 1:
                        ws.cell( row = i, column = j).font = font_resaltado
                    # Seteo de alineamiento
                    if isinstance( ws.cell( row = i, column = j).value, str):
                        ws.cell( row = i, column = j).alignment = Alignment(horizontal='center', vertical = 'center', wrap_text=False )
                    elif isinstance( ws.cell( row = i, column = j).value, (float,int)):
                        if bin_round:
                            ws.cell( row = i, column = j).value = round( ws.cell( row = i, column = j).value, decimals )
                        ws.cell( row = i, column = j).number_format = number_format
                        ws.cell( row = i, column = j).alignment = Alignment(horizontal='right', vertical = 'center')

    workbook.save(filename = filepath_output_xlsx)
    print('✅✅ Formato de Archivo ResultadosCOCI.xlsx ✅✅')
    print('---------------------------------------------------------------------------------\n')

def PWF_COCI_ResultadosIkss(filepath_output_xlsx,
                                font = 'Times New Roman', fontsize = 12,
                                decimals = 2, bin_round = False,
                                formato = 'Vasco'):
    print('-- Comienza Procesamiento de Datos por Escenario --')
    # Lectura de Excel
    DATA = pd.read_excel(filepath_output_xlsx, sheet_name = 'raw_data')
    ESCENARIOS = DATA['Escenario'].dropna().unique().tolist()
    FALLAS = DATA['Falla'].dropna().unique().tolist()
    BARRAS = DATA['Nombre Informe'].dropna().unique().tolist()
    BARRAS.sort()


    # =============================================================================
    # Seteo de las Columnas
    # =============================================================================
    dict_ = {
        '2FT' : '2F-T',
        '1FT' : '1F-T 0$\Omega$',
        '1FT25' : '1F-T 25$\Omega$',
        '1FT50' : '1F-T 50$\Omega$',
        }
    columns = ['Barra']
    for falla in FALLAS:
        if falla in dict_.keys():
            falla = dict_[falla]
        text = f'Ikss {falla} [kA]'
        columns.append(text)
        
        
    # =============================================================================
    # Extracción de Datos y Exportación
    # =============================================================================
    for escenario in ESCENARIOS:
        ## Extracción de Ikss
        nb = len(BARRAS)
        nf = len(FALLAS)
        DATA_output = np.empty((nb, nf), dtype = object)
        for i, barra in enumerate(BARRAS):
            for j, falla in enumerate(FALLAS):
                df = DATA.copy()
                filtro = (
                    (df['Escenario'] == escenario) & 
                    (df['Nombre Informe'] == barra) &
                    (df['Falla'] == falla) 
                    )
                
                if df[filtro].shape[0] > 1:
                    raise ValueError(
                        f'Existe más de una fila con datos para el Escenario:{escenario}, '
                        f'barra:{barra}, falla:{falla}'
                        )
                
                Ikss = max(df[filtro]['m:Ikss:A'].iloc[0],
                           df[filtro]['m:Ikss:B'].iloc[0],
                           df[filtro]['m:Ikss:C'].iloc[0])
                
                DATA_output[i,j] = Ikss 
        
        ## Generación del df
        np_BARRAS = np.array(BARRAS, dtype = object).reshape(-1, 1)
        df_output = np.hstack((np_BARRAS, DATA_output))
        df_output = pd.DataFrame(df_output, columns = columns, index = None)
            
        name_sheet = '_'.join(['Ikss',escenario])
        xlsx_Export(df_output, filepath_output_xlsx, name_sheet, index = False)
        print(f'->Escritura de Hoja: ResultadosCOCI.xlsx - {name_sheet}' )

    # =============================================================================
    # Formato para el excel
    # =============================================================================
    workbook = load_workbook(filename = filepath_output_xlsx)
     
    thin_border = Border(left=Side(style='thin'), 
                         right=Side(style='thin'), 
                         top=Side(style='thin'), 
                         bottom=Side(style='thin'))

    number_format = '#,##0.' + decimals * '0' if decimals > 0 else '#,##0'

    for sheet_name in workbook.sheetnames:
        if 'Ikss_' in sheet_name:
            ws = workbook[sheet_name]
            nrow = ws.max_row
            ncol = ws.max_column
            
            for row in range(1, nrow+1):
                for col in range(1, ncol+1):
                    cell = ws.cell(row = row , column = col)
                    
                    ## Formato del texto
                    if formato == 'Vasco':
                        align = 'left' if col == 1 else 'center'
                        color_font = 'FFFFFF' if row == 1 else None
                        fill = (
                            PatternFill(patternType='solid', fgColor= '002060') 
                            if row == 1 
                            else PatternFill(fill_type=None)
                            )
                        bold = True if row == 1 else False
                    elif not formato:
                        align = 'center'
                        color_font = None
                        fill = PatternFill(fill_type=None)
                        bold = True if row == 1 else False
                        
                    ## Asignación del formato
                    cell.border = thin_border
                    cell.font = Font(name = font, size = fontsize, color = color_font, bold = bold)
                    cell.fill = fill
                    cell.alignment = Alignment(horizontal= align, vertical = 'center')
                    cell.number_format = number_format
                    
    workbook.save(filename = filepath_output_xlsx)
    print('✅✅ Formato de Archivo ResultadosCOCI.xlsx ✅✅')
    print('---------------------------------------------------\n')
    

def PWF_COCI_ResultadosPorEscenario(filepath_output_xlsx,
                                font = 'Times New Roman', fontsize = 12, decimals = 2, bin_round = False):
    print('-- Comienza Procesamiento de Datos por Escenario --')
    # Lectura de Excel
    DATA = pd.read_excel(filepath_output_xlsx, sheet_name = 'raw_data')
    ESCENARIOS = DATA['Escenario'].dropna().unique().tolist()
    FALLAS = DATA['Falla'].dropna().unique().tolist()

    for escenario in ESCENARIOS:
        for falla in FALLAS:
            # Filtrado del raw_data 
            filtro = (DATA['Escenario'] == escenario) & (DATA['Falla'] == falla)
            df = DATA[filtro]
            BARRAS = DATA['Nombre Digsilent'].dropna().unique().tolist()
            # Se renombra el index para la lectura de datos
            df.index = (df['Nombre Digsilent'])
            # Se considera una columna más para fallas a tierra
            if 'FT' in falla:
                df_columns = ['Barra','Ikss','Ip','Ib','Idc','Iasi','Ik','Ith','I0x3','XtoR[-]']
            else:
                df_columns = ['Barra','Ikss','Ip','Ib','Idc','Iasi','Ik','Ith','XtoR[-]']
            # Creación de matriz nula
            nbus = len(BARRAS)
            ncols = len(df_columns)
            DATA_ScenFalla = np.zeros((nbus, ncols), dtype = object)
            # Contador
            i = 0
            for barra in BARRAS:
                # Extracción de la raw_data
                name_informe = df.at[barra,'Nombre Informe']
                Ikss = max(df.at[barra,'m:Ikss:A'], df.at[barra,'m:Ikss:B'] , df.at[barra,'m:Ikss:C'])
                Ip = max(df.at[barra,'m:Ip:A'], df.at[barra,'m:Ip:B'] , df.at[barra,'m:Ip:C'])
                Ib = max(df.at[barra,'m:Ib:A'], df.at[barra,'m:Ib:B'] , df.at[barra,'m:Ib:C'])
                Idc = df.at[barra,'Idc NTSyCS']
                Iasi = df.at[barra,'Iasy NTSyCS']
                Ik = max(df.at[barra,'m:Ik:A'], df.at[barra,'m:Ik:B'] , df.at[barra,'m:Ik:C'])
                Ith = max(df.at[barra,'m:Ith:A'], df.at[barra,'m:Ith:B'] , df.at[barra,'m:Ith:C'])
                if 'FT' in falla:
                    I0x3 = max(df.at[barra,'m:Ith:A'], df.at[barra,'m:Ith:B'] , df.at[barra,'m:Ith:C'])
                XtoR = df.at[barra,'m:XtoR']
                # Ingreso de datos
                if 'FT' in falla:
                    DATA_ScenFalla[i,:] = np.array([name_informe, Ikss, Ip, Ib, Idc, Iasi, Ik, Ith, I0x3, XtoR], dtype = object)
                else:
                    DATA_ScenFalla[i,:] = np.array([name_informe, Ikss, Ip, Ib, Idc, Iasi, Ik, Ith, XtoR], dtype = object)
                i += 1
                
            df_ScenFalla = pd.DataFrame(DATA_ScenFalla, columns = df_columns)
            name_sheet = '_'.join(['RES',escenario,falla])
            xlsx_Export(df_ScenFalla, filepath_output_xlsx, name_sheet )
            print(f'->Escritura de Hoja: ResultadosCOCI.xlsx - {name_sheet}' )
            

    # Formato mem Para Resultados
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment
    from openpyxl.styles.borders import Border, Side

    workbook = load_workbook(filename = filepath_output_xlsx)
     
    thin_border = Border(left=Side(style='thin'), 
                         right=Side(style='thin'), 
                         top=Side(style='thin'), 
                         bottom=Side(style='thin'))

    font_normal = Font(name = font, size = fontsize )
    font_resaltado = Font(name = font, size = fontsize, bold = True )
    
    number_format = '#,##0.' + decimals * '0' if decimals > 0 else '#,##0'
    
    for sheet_name in workbook.sheetnames:
        if 'RES_' in sheet_name:
            ws = workbook[sheet_name]
            nrow = ws.max_row
            ncol = ws.max_column
        
            for i in range(1, nrow+1):
                for j in range(1, ncol+1):
                    ws.cell( row = i, column = j).font = font_normal
                    ws.cell( row = i, column = j).border = thin_border
                    # Resaltado de encabezados para primera fila
                    if i == 1:
                        ws.cell( row = i, column = j).font = font_resaltado
                    # Seteo de alineamiento
                    if isinstance( ws.cell( row = i, column = j).value, str):
                        ws.cell( row = i, column = j).alignment = Alignment(horizontal='center', vertical = 'center', wrap_text=False )
                    elif isinstance( ws.cell( row = i, column = j).value, (float,int)):
                        if bin_round:
                            ws.cell( row = i, column = j).value = round( ws.cell( row = i, column = j).value, decimals )
                        ws.cell( row = i, column = j).number_format = number_format
                        ws.cell( row = i, column = j).alignment = Alignment(horizontal='right', vertical = 'center')
            # Elimina la columna de los index
            ws.delete_cols(1,1)
    workbook.save(filename = filepath_output_xlsx)
    print('✅✅ Formato de Archivo ResultadosCOCI.xlsx ✅✅')
    print('---------------------------------------------------\n')
        

def PWF_FP_LoadingPorEscenario(filepath_output_xlsx, bin_Inom,
                           font = 'Times New Roman', fontsize = 12, decimals = 2, bin_round = False):
    # Lectura de Excel
    DATA = pd.read_excel(filepath_output_xlsx, sheet_name = 'raw_data')
    ESCENARIOS = DATA['Escenario'].dropna().unique().tolist()
    CONTINGENCIAS = DATA['Contingencia'].dropna().unique().tolist()
    CONTINGENCIAS.sort()

    filtro = (DATA['Elemento'] != 'ElmTerm')
    ELEMENTOS = DATA[filtro]['Nombre Informe'].dropna().unique().tolist()

    # Número de Datos
    nele = len(ELEMENTOS)
    ncont = len(CONTINGENCIAS)
    for escenario in ESCENARIOS:
        DATA_loading = np.zeros((nele, ncont))
        for contingencia in CONTINGENCIAS:
            filtro = ((DATA['Escenario'] == escenario) & 
                      (DATA['Contingencia'] == contingencia) &
                      (DATA['Elemento'] != 'ElmTerm') 
                      )
            df_loading = DATA[filtro]
            df_loading.index = df_loading['Nombre Informe']
            # Index de contingencia
            j = int(contingencia[-1])
            # Extracción de Datos
            for i, elemento in enumerate(ELEMENTOS):
                if bin_Inom and not np.isnan(df_loading.at[elemento, 'DATA_INPUTS_Inom[kA]']):
                    loading = 100 * ( (max(df_loading.at[elemento, 'm:I1:bus1'],  df_loading.at[elemento, 'm:I1:bus2']))
                                     / df_loading.at[elemento, 'DATA_INPUTS_Inom[kA]'])
                else:
                    loading = (df_loading.at[elemento, 'c:loading'] 
                               if not(np.isnan(df_loading.at[elemento, 'c:loading']))
                               else 0 )
                DATA_loading[i,j] = loading
        
        # Export de resultados
        df_export = pd.DataFrame(DATA_loading, index = ELEMENTOS, columns = CONTINGENCIAS )
        name_sheet = 'Loading_' + escenario
        xlsx_Export(df_export, filepath_output_xlsx, name_sheet)
        print(f'->Escritura de Tabla Resumen: ResultadosFP.xlsx - {name_sheet}' )

        # Formato mem Para Resultados
        workbook = load_workbook(filename = filepath_output_xlsx)
         
        thin_border = Border(left=Side(style='thin'), 
                             right=Side(style='thin'), 
                             top=Side(style='thin'), 
                             bottom=Side(style='thin'))

        font_normal = Font(name = font, size = fontsize )
        font_resaltado = Font(name = font, size = fontsize, bold = True )
        number_format = '#,##0.' + decimals * '0' if decimals > 0 else '#,##0'
        
        font_alerta = Font(name = font, size = fontsize , color = '00CC0000')
        fill_alerta = PatternFill(patternType='solid', fgColor='00FFCCCC')
        limite_alerta = 100 # en Porcentaje
        
        for sheet_name in workbook.sheetnames:
            if 'Loading_' in sheet_name:
                ws = workbook[sheet_name]
                nrow = ws.max_row
                ncol = ws.max_column
                # Escritura de fila 1 
                for j in range(2, ncol+1):
                    ws.cell( row = 1, column = 1).value = 'Nombre'
                # Formato para todo el excel
                for i in range(1, nrow+1):
                    for j in range(1, ncol+1):
                        ws.cell( row = i, column = j).font = font_normal
                        ws.cell( row = i, column = j).border = thin_border
                        # Resaltado de encabezados para primera fila
                        if i == 1:
                            ws.cell( row = i, column = j).font = font_resaltado
                        # Seteo de alineamiento
                        if isinstance( ws.cell( row = i, column = j).value, str):
                            ws.cell( row = i, column = j).alignment = Alignment(horizontal='center', vertical = 'center', wrap_text=False )
                        elif isinstance( ws.cell( row = i, column = j).value, (float,int)):
                            if bin_round:
                                ws.cell( row = i, column = j).value = round( ws.cell( row = i, column = j).value, decimals )
                            ws.cell( row = i, column = j).number_format = number_format
                            ws.cell( row = i, column = j).alignment = Alignment(horizontal='right', vertical = 'center')
                            # Formato para alerta de sobrecarga
                            if ws.cell( row = i, column = j).value > limite_alerta:
                                ws.cell( row = i, column = j).font = font_alerta
                                ws.cell( row = i, column = j).fill = fill_alerta
                
        workbook.save(filename = filepath_output_xlsx)
        print('✅✅ Formato de Archivo ResultadosFP.xlsx ✅✅')
        print('---------------------------------------------------------------------------------\n')


def PWF_FP_VpuPorEscenario(filepath_output_xlsx,
                           font = 'Times New Roman', fontsize = 12, decimals = 2, bin_round = False):
    # Lectura de Excel
    DATA = pd.read_excel(filepath_output_xlsx, sheet_name = 'raw_data')
    ESCENARIOS = DATA['Escenario'].dropna().unique().tolist()
    CONTINGENCIAS = DATA['Contingencia'].dropna().unique().tolist()
    CONTINGENCIAS.sort()

    filtro = (DATA['Elemento'] == 'ElmTerm')
    BARRAS = DATA[filtro]['Nombre Informe'].dropna().unique().tolist()

    # Número de Datos
    nbus = len(BARRAS)
    ncont = len(CONTINGENCIAS)

    df_columns = ['Tensión[kV]'] + CONTINGENCIAS
    for escenario in ESCENARIOS:
        DATA_tension = np.zeros((nbus, ncont + 1))
        for contingencia in CONTINGENCIAS:
            filtro = ((DATA['Escenario'] == escenario) & 
                      (DATA['Contingencia'] == contingencia) &
                      (DATA['Elemento'] == 'ElmTerm') 
                      )
            df_tension = DATA[filtro]
            df_tension.index = df_tension['Nombre Informe']
            # Index de contingencia
            j = int(contingencia[-1]) + 1
            # Extracción de Datos
            for i, barra in enumerate(BARRAS):
                tension = df_tension.at[barra, 'm:u1']
                DATA_tension[i,j] = tension
                tension_base = df_tension.at[barra, 'b:unom']
                DATA_tension[i,0] = tension_base
                
        # Export de resultados
        df_export = pd.DataFrame(DATA_tension, index = BARRAS, columns = df_columns )
        name_sheet = 'Vpu_' + escenario
        xlsx_Export(df_export, filepath_output_xlsx, name_sheet)
        print(f'->Escritura de Tabla Resumen: ResultadosFP.xlsx - {name_sheet}' )
        
        # Formato mem Para Resultados
        workbook = load_workbook(filename = filepath_output_xlsx)
         
        thin_border = Border(left=Side(style='thin'), 
                             right=Side(style='thin'), 
                             top=Side(style='thin'), 
                             bottom=Side(style='thin'))

        font_normal = Font(name = font, size = fontsize )
        font_resaltado = Font(name = font, size = fontsize, bold = True )
        number_format = '#,##0.' + decimals * '0' if decimals > 0 else '#,##0'
        
        font_alerta = Font(name = font, size = fontsize , color = '00CC0000')
        fill_alerta = PatternFill(patternType='solid', fgColor='00FFCCCC')
        
        for sheet_name in workbook.sheetnames:
            if 'Vpu_' in sheet_name:
                ws = workbook[sheet_name]
                nrow = ws.max_row
                ncol = ws.max_column
                # Escritura de fila 1 
                ws.cell( row = 1, column = 1).value = 'Nombre'
                # Formato para todo el excel
                for i in range(1, nrow+1):
                    for j in range(1, ncol+1):
                        ws.cell( row = i, column = j).font = font_normal
                        ws.cell( row = i, column = j).border = thin_border
                        # Resaltado de encabezados para primera fila
                        if i == 1:
                            ws.cell( row = i, column = j).font = font_resaltado
                        # Seteo de alineamiento
                        if isinstance( ws.cell( row = i, column = j).value, str):
                            ws.cell( row = i, column = j).alignment = Alignment(horizontal='center', vertical = 'center', wrap_text=False )
                        elif isinstance( ws.cell( row = i, column = j).value, (float,int)):
                            if bin_round:
                                ws.cell( row = i, column = j).value = round( ws.cell( row = i, column = j).value, decimals )
                            ws.cell( row = i, column = j).number_format = '#,##0' if j==2 else number_format
                            ws.cell( row = i, column = j).alignment = Alignment(horizontal='right', vertical = 'center')
                            # Formato para alerta de sobrecarga
                            if j > 2:
                                kV = ws.cell( row = i, column = 2).value
                                if j == 3:
                                    # Alerta para Estado Normal
                                    pu = ws.cell( row = i, column = j).value
                                    puMin, puMax = NTSyCS_5_19(kV)
                                    if puMin > pu or pu > puMax:
                                        ws.cell( row = i, column = j).font = font_alerta
                                        ws.cell( row = i, column = j).fill = fill_alerta
                                else:
                                    # Alerta para Estado de Alerta
                                    pu = ws.cell( row = i, column = j).value
                                    puMin, puMax = NTSyCS_5_23(kV)
                                    if puMin > pu or pu > puMax:
                                        ws.cell( row = i, column = j).font = font_alerta
                                        ws.cell( row = i, column = j).fill = fill_alerta
                                    
                            # if ws.cell( row = i, column = j).value > limite_alerta:
                            #     ws.cell( row = i, column = j).font = font_alerta
                            #     ws.cell( row = i, column = j).fill = fill_alerta
                
        workbook.save(filename = filepath_output_xlsx)
        print('✅✅ Formato de Archivo ResultadosFP.xlsx ✅✅')
        print('---------------------------------------------------------------------------------\n')

def Reles_TablaDeAjustesExistentes_Sobrecorrientes(
        df_SOBRECORRIENTES, df_CTs, filepath_output_folder,
        startrow = 1, startcol = 4,
        ):
    ## Proceso
    PAÑOS = df_SOBRECORRIENTES['Paño'].dropna().unique()
    for paño in PAÑOS:
        df_paño = df_SOBRECORRIENTES.copy()
        
        filtro = df_paño['Paño'] == paño
        df_paño = df_paño[filtro]
        
        RELES_paño = df_paño['Relé'].dropna().unique()
        GRUPOS_paño = df_paño['Grupo'].dropna().unique()
    # =============================================================================
    #     Determinación de columnas
    # =============================================================================
        ncols = 1 
        for rele in RELES_paño:
            filtro = df_paño['Relé'] == rele
            GRUPOS = df_paño[filtro]['Grupo'].dropna().unique()
            ncols += len(GRUPOS)
        
    # =============================================================================
    #     Creación de Tabla Vacía
    # =============================================================================
        DATA = np.empty((0, ncols), dtype = object)
        
    # =============================================================================
    #     Título de la tabla
    # =============================================================================
        ZONAS = df_paño['Zona'].dropna().unique()
        if len(ZONAS) != 1:
            raise ValueError(f'Existen más de 1 zona para el Paño: {paño}')
        zona = ZONAS[0]
        
        if zona == 'Alimentador':
            zona = f'Alimentador {paño}'
        # Escritura
        np_row = np.full((1, ncols), zona, dtype=object)
        DATA = np.vstack((DATA, np_row))

        
    # =============================================================================
    #     Encabezado de Tabla
    # =============================================================================
        row = ['PARÁMETRO']
        
        for grupo in GRUPOS_paño:
            for rele in RELES_paño:
                filtro = (df_paño['Grupo'] == grupo) & (df_paño['Relé'] == rele)
                if not df_paño[filtro].empty:
                    if 'Nor' in grupo:
                        grupo_name = 'Normal'
                    elif 'Alt' in grupo:
                        grupo_name = 'Alternativo'
                    
                    ## Lectura Por si existe Número en el grupo Ej: Alternativo 1
                    HayNumero = any([char.isdigit() for char in grupo])
                    if HayNumero:
                        for char in grupo:
                            if char.isdigit():
                                break
                        numero = char
                    text_numero = ' ' + str(numero) if HayNumero else ''
                    
                    text_row = f'{paño} (Grupo {grupo_name}{text_numero})'
                    row.append(text_row)
        
        np_row = np.array([row], dtype = object)
        DATA = np.vstack((DATA, np_row))
        
    # =============================================================================
    #     Relé
    # =============================================================================
        row = ['Relé']
        for grupo in GRUPOS_paño:
            for rele in RELES_paño:
                filtro = (df_paño['Grupo'] == grupo) & (df_paño['Relé'] == rele) 
                
                if not df_paño[filtro].empty:
                    cell_value = df_paño[filtro]['Relé'].unique()[0]
                    row.append(cell_value)
        
        np_row = np.array([row], dtype = object)
        DATA = np.vstack((DATA, np_row))
        
    # =============================================================================
    #     TTCC
    # =============================================================================
        row = ['TTCC']
        for grupo in GRUPOS_paño:
            for rele in RELES_paño:
                filtro = (df_paño['Grupo'] == grupo) & (df_paño['Relé'] == rele)
                if not df_paño[filtro].empty:
                    ## Obtención del TC
                    CT_list = df_paño[filtro]['CT'].unique()
                    if CT_list.shape[0] > 1:
                        raise ValueError (f'Existe más de 1 TC para el relé {rele} - paño {paño}')
                    CT = CT_list[0]
                    
                    ## Obtención de la razón del TC
                    filtro_CT = (df_CTs['Nombre Digsilent'] == CT)
                    Apri = df_CTs[filtro_CT]['A primario'].iloc[0]
                    Asec = df_CTs[filtro_CT]['A Secundario'].iloc[0]
                    cell_value = f'{Apri}/{Asec} A'
                    ## indexado row
                    row.append(cell_value)
        
        np_row = np.array([row], dtype = object)
        DATA = np.vstack((DATA, np_row))
        
    # =============================================================================
    #     Sobrecorriente de Fase/Residual/Tierra
    # =============================================================================

        PROTECCIONES = [
            'Sobrecorriente de Fase',
            'Sobrecorriente Residual',
            'Sobrecorriente de Tierra'
            ]
        dict_ = {
            'Sobrecorriente de Fase' : 'P',
            'Sobrecorriente Residual': 'N',
            'Sobrecorriente de Tierra' : 'G',
            }
        
        for proteccion in PROTECCIONES:
            prote = dict_[proteccion]
            ## Determinación si existe función fase/residual/tierra
            bool_ = any( prote in func for func in df_paño['Función'] )
            if bool_:        
                row = [proteccion] * DATA.shape[1]    
                np_row = np.array([row], dtype = object)
                DATA = np.vstack((DATA, np_row))
                
                ## Se revisan las 51
                list_51 = []
                for func in df_paño['Función']:
                    if ('51' + prote in func) and (func not in list_51):
                        list_51.append(func)
                
                for func in list_51:
                    ## Se indexa Nombre del elemento
                    row = [f'Elemento de tiempo inverso ({func})'] * DATA.shape[1]    
                    np_row = np.array([row], dtype = object)
                    DATA = np.vstack((DATA, np_row))
                    
                    ## Se crea matriz Vacía
                    DATA_51 = np.full((5, DATA.shape[1]), '-', dtype = object)   
                    ## Se crea primera columna
                    first_col = ['Pickup', 'Curva', 'Time Dial', 'Sumador', 'Dirección']
                    DATA_51[:,0] = np.array([first_col])
                    ## Se crean las columnas de Data
                    j = 0
                    for grupo in GRUPOS_paño:
                        for rele in RELES_paño:
                            filtro = ((df_paño['Grupo'] == grupo) & 
                                      (df_paño['Relé'] == rele)
                                      )
                            
                            j +=1
                            
                            filtro = ((df_paño['Grupo'] == grupo) & 
                                      (df_paño['Relé'] == rele) & 
                                      (df_paño['Función'] == func)
                                      )
                            if not df_paño[filtro].empty:
                                ## Obtención del TC
                                CT_list = df_paño[filtro]['CT'].unique()
                                if CT_list.shape[0] > 1:
                                    raise ValueError (f'Existe más de 1 TC para el relé {rele} - paño {paño}')
                                CT = CT_list[0]
                                ## Obtención de la razón del TC
                                filtro_CT = (df_CTs['Nombre Digsilent'] == CT)
                                Apri = df_CTs[filtro_CT]['A primario'].iloc[0]
                                Asec = df_CTs[filtro_CT]['A Secundario'].iloc[0]
                                
                                ## Obtención de los ajustes según Tabla
                                pickup = df_paño[filtro]['Pickup [Asec]'].iloc[0]
                                curva = df_paño[filtro]['Curva'].iloc[0]
                                dial = df_paño[filtro]['Dial'].iloc[0]
                                sumador = df_paño[filtro]['Sumador [s]'].iloc[0]
                                
                                ## Pickup en Aprim
                                pickup = pickup * Apri/Asec
                                
                                ## Ajuste del formato para los ajustes
                                row = np.array([pickup, curva, dial, sumador, 'Adireccional'], dtype = object)
                                for i, ele in enumerate(row):
                                    if if_able_to_float(ele) and if_int(ele):
                                        row[i] = int(ele)
                                    elif if_able_to_float(ele) and if_int(ele):
                                        row[i] = simplificar_decimales(ele)
                                
                                    ## Formato
                                    # Pickup
                                    if i == 0:
                                        row[i] = str(row[i]) + ' A.prim'
                                    # Sumador
                                    elif i == 3:
                                        row[i] = str(row[i]) + ' s'
                                
                                
                                DATA_51[:,j] = row
                                
                                
                    DATA = np.vstack((DATA, DATA_51)) 
                
                ## Se revisan las 50
                list_50 = []
                for func in df_paño['Función']:
                    if ('50' + prote in func) and (func not in list_50):
                        list_50.append(func)
                
                for func in list_50:
                    ## Se indexa Nombre del elemento
                    row = [f'Elemento de tiempo definido ({func})'] * DATA.shape[1]    
                    np_row = np.array([row], dtype = object)
                    DATA = np.vstack((DATA, np_row))
                    
                    ## Se crea matriz Vacía
                    DATA_50 = np.full((3, DATA.shape[1]), '-', dtype = object)   
                    ## Se crea primera columna
                    first_col = ['Pickup', 'Sumador', 'Dirección']
                    DATA_50[:,0] = np.array([first_col])
                    ## Se crean las columnas de Data
                    j = 0
                    for grupo in GRUPOS_paño:
                        for rele in RELES_paño:
                            filtro = ((df_paño['Grupo'] == grupo) & 
                                      (df_paño['Relé'] == rele) 
                                      )
                            
                            j += 1
                            
                            filtro = ((df_paño['Grupo'] == grupo) & 
                                      (df_paño['Relé'] == rele) & 
                                      (df_paño['Función'] == func)
                                      )
                            if not df_paño[filtro].empty:
                                pickup = df_paño[filtro]['Pickup [Asec]'].iloc[0]
                                sumador = df_paño[filtro]['Sumador [s]'].iloc[0]
                                
                                ## Pickup en Aprim
                                pickup = pickup * Apri/Asec
                                
                                ## Ajuste del formato para los ajustes
                                row = np.array([pickup, sumador, 'Adireccional'], dtype = object)
                                
                                for i, ele in enumerate(row):
                                    if if_able_to_float(ele) and if_int(ele):
                                        row[i] = int(ele)
                                    elif if_able_to_float(ele) and if_int(ele):
                                        row[i] = simplificar_decimales(ele)
                                
                                    ## Formato
                                    # Pickup
                                    if i == 0:
                                        row[i] = str(row[i]) + ' A.prim'
                                    # Sumador
                                    elif i == 1:
                                        row[i] = str(row[i]) + ' s'
                                
                                
                                DATA_50[:,j] = row
                    
                    DATA = np.vstack((DATA, DATA_50)) 
                
    # =============================================================================
    #     SEF
    # =============================================================================
        prote = 'SEF'
        ## Determinación si existe función SEF
        bool_ = any( prote in func for func in df_paño['Función'] )
        if bool_:        
            row = [prote] * DATA.shape[1]    
            np_row = np.array([row], dtype = object)
            DATA = np.vstack((DATA, np_row))
            
            ## Se revisan las SEF
            list_SEF = []
            for func in df_paño['Función']:
                if (prote == func) and (func not in list_SEF):
                    list_SEF.append(func)
            
            for func in list_SEF:
                ## Se crea matriz Vacía
                DATA_SEF = np.full((3, DATA.shape[1]), '-', dtype = object)   
                ## Se crea primera columna
                first_col = ['Pickup', 'Sumador', 'Dirección']
                DATA_SEF[:,0] = np.array([first_col])
                ## Se crean las columnas de Data
                j = 0
                for grupo in GRUPOS_paño:
                    for rele in RELES_paño:
                        filtro = ((df_paño['Grupo'] == grupo) & 
                                  (df_paño['Relé'] == rele) 
                                  )
                        
                        j += 1
                        
                        filtro = ((df_paño['Grupo'] == grupo) & 
                                  (df_paño['Relé'] == rele) & 
                                  (df_paño['Función'] == func)
                                  )
                        if not df_paño[filtro].empty:
                            pickup = df_paño[filtro]['Pickup [Asec]'].iloc[0]
                            sumador = df_paño[filtro]['Sumador [s]'].iloc[0]
                            
                            ## Pickup en Aprim
                            pickup = pickup * Apri/Asec
                            
                            ## Ajuste del formato para los ajustes
                            row = np.array([pickup, sumador, 'Adireccional'], dtype = object)
                            
                            for i, ele in enumerate(row):
                                if if_able_to_float(ele) and if_int(ele):
                                    row[i] = int(ele)
                                elif if_able_to_float(ele) and if_int(ele):
                                    row[i] = simplificar_decimales(ele)
                            
                                ## Formato
                                # Pickup
                                if i == 0:
                                    row[i] = str(row[i]) + ' A.prim'
                                # Sumador
                                elif i == 1:
                                    row[i] = str(row[i]) + ' s'
                            
                            
                            DATA_SEF[:,j] = row
                
                DATA = np.vstack((DATA, DATA_SEF)) 
        
    # =============================================================================
    #     Reconexión
    # =============================================================================
        prote = 'Reconexión'
        ## Determinación si existe función 79
        bool_ = any( prote in func for func in df_paño['Función'] )
        if bool_:
            ## Se crea fila de Reconexión
            row = ['Reconexión'] * DATA.shape[1]    
            np_row = np.array([row], dtype = object)
            DATA = np.vstack((DATA, np_row))
            
            ## Se revisan las reconexiones
            list_reconexion = []
            for func in df_paño['Función']:
                if (prote == func) and (func not in list_reconexion):
                    list_reconexion.append(func)
                    
            for func in list_reconexion:
                ## Se crea matriz Vacía
                DATA_reconexion = np.full((3, DATA.shape[1]), '-', dtype = object)   
                ## Se crea primera columna
                first_col = ['Nº Reconexiones', 'Tiempo reconexión', 'Tiempo de reinicio']
                DATA_reconexion[:,0] = np.array([first_col])
                ## Se crean las columnas de Data
                j = 0
                for grupo in GRUPOS_paño:
                    for rele in RELES_paño:
                        filtro = ((df_paño['Grupo'] == grupo) & 
                                  (df_paño['Relé'] == rele) 
                                  )
                        
                        j += 1
                        
                        filtro = ((df_paño['Grupo'] == grupo) & 
                                  (df_paño['Relé'] == rele) & 
                                  (df_paño['Función'] == func)
                                  )
                        if not df_paño[filtro].empty:
                            numero_reconec = df_paño[filtro]['NºReconexión'].iloc[0]
                            tiempo_reconec = df_paño[filtro]['Tiempo reconexión'].iloc[0]
                            tiempo_reset = df_paño[filtro]['Tiempo de reinicio'].iloc[0]
                            
                            ## Ajuste del formato para los ajustes
                            row = np.array([numero_reconec, tiempo_reconec, tiempo_reset],
                                           dtype = object)
                            
                            for i, ele in enumerate(row):
                                if if_able_to_float(ele) and if_int(ele):
                                    row[i] = int(ele)
                                elif if_able_to_float(ele) and if_int(ele):
                                    row[i] = simplificar_decimales(ele)
                            
                                ## Formato
                                # Pickup
                                if i == 0:
                                    row[i] = str(row[i])
                                # Sumador
                                else:
                                    row[i] = str(row[i]) + ' s'
                            
                            DATA_reconexion[:,j] = row
                
                DATA = np.vstack((DATA, DATA_reconexion))
        
        ## Creación del DataFrame
        df = pd.DataFrame(DATA)
        
        ## Export de xlsx 
        filepath_output_xlsx = os.path.join(filepath_output_folder, 'Tabla de ajustes existentes.xlsx')
        sheet_name = f'Paño {paño}'
        xlsx_Export(df, filepath_output_xlsx, sheet_name,
                                       index = False, header = False,
                                       startcol = startcol, startrow = startrow)
    
    # =============================================================================
    #     Formato y Pintado de colores
    # =============================================================================

    ## Colores tablas
    fontsize = 10
    font = 'Arial'

    ## Formato estandarizado
    wb = load_workbook(filename = filepath_output_xlsx)
    list_sheet_names = wb.sheetnames
    start_row = 2
    start_col = 5

    borde_grueso = Border(
        left=Side(style="medium"),
        right=Side(style="medium"),
        top=Side(style="medium"),
        bottom=Side(style="medium") )

    for sheet_name in list_sheet_names:
        ws = wb[sheet_name]
        
        ## Seteo de las Celdas Combinadas
        for row in ws.iter_rows(min_row = start_row, max_row = ws.max_row,
                                min_col = start_col, max_col = ws.max_column):
            RowValoresIguales = all([ cell.value == row[0].value for cell in row])   
            if RowValoresIguales:
                ws.merge_cells(start_column = start_col, end_column= ws.max_column,
                               start_row = row[0].row, end_row = row[0].row)
                
        ## Seteo de formato
        for row in range(start_row, ws.max_row + 1):
            for col in range(start_col, ws.max_column + 1): 
                cell = ws.cell(row = row , column = col)
                
                ## Formato de texto
                IsMergedCell = IsCellMerged(cell, ws)
                align = 'center' if (col != start_col or IsMergedCell) else 'left'
                number_format = '#,##0'
                bold = True if 'Sobrecorriente' in str(cell.value) else False
                color_font = 'FFFFFF' if row in [start_row, start_row + 1] else None
                fill = (
                    PatternFill(patternType='solid', fgColor= '339966') 
                    if row in [start_row, start_row + 1] 
                    else PatternFill(fill_type=None)
                    )
                
                ## Asignación del formato
                cell.font = Font(name = font, size = fontsize, bold = bold, color = color_font)
                cell.fill = fill
                cell.alignment = Alignment(horizontal= align, vertical = 'center')
                cell.number_format = number_format
                cell.border = borde_grueso
        
    wb.save(filename = filepath_output_xlsx)
    

def Reles_TablaDeAjustesExistentes_Distancias(
        df_DISTANCIAS, df_CTs, df_TPs,
        filepath_output_folder,
        ):
    
    filepath_output_xlsx = os.path.join(filepath_output_folder, 'Tabla de ajustes existentes.xlsx')


    PAÑOS = df_DISTANCIAS['Paño'].dropna().unique()
    for paño in PAÑOS:
        df_paño = df_DISTANCIAS.copy()
        filtro = df_DISTANCIAS['Paño'] == paño
        df_paño = df_paño[filtro]
        
        for _, row in df_paño.iterrows():
            ## Extracción ajustes
            CT, TP = row['CT'], row['TP']
            z0mag, z0ang = row['Z0MAG'], row['Z0ANG']
            z1mag, z1ang = row['Z1MAG'], row['Z1ANG'] 
            znp = [ row['Z1P'], row['Z2P'], row['Z3P'], row['Z4P'] ]
            pp50n = [ row['50PP1'], row['50PP2'], row['50PP3'], row['50PP4'] ]
            znmg = [ row['Z1MG'], row['Z2MG'], row['Z3MG'], row['Z4MG'] ]
            xgn = [ row['XG1'], row['XG2'], row['XG3'], row['XG4'] ]
            rgn = [ row['RG1'], row['RG2'], row['RG3'], row['RG4'] ]
            tang = -row['TANG']
            l50n = [ row['50L1'], row['50L2'], row['50L3'], row['50L4'] ]
            gz50n = [ row['50GZ1'], row['50GZ2'], row['50GZ3'], row['50GZ4'] ]
            k0m1 = row['k0M1']
            k0a1 = row['k0A1']
            k0m = row['k0M']
            k0a = row['k0A']
            znpd = [ row['Z1PD'], row['Z2PD'], row['Z3PD'], row['Z4PD'] ]
            zngd = [ row['Z1GD'], row['Z2GD'], row['Z3GD'], row['Z4GD'] ]
            
            ## Obtención del Título de la tabla
            ZONAS = df_paño['Zona'].dropna().unique()
            if len(ZONAS) != 1:
                raise ValueError(f'Existen más de 1 zona para el Paño: {paño}')
            zona = ZONAS[0]
            
            if zona == 'Alimentador':
                zona = f'Alimentador {paño}'
                
            ## Obtención del CT
            filtro_CT = (df_CTs['Nombre Digsilent'] == CT)
            Apri = df_CTs[filtro_CT]['A primario'].iloc[0]
            Asec = df_CTs[filtro_CT]['A Secundario'].iloc[0]
            cell_value_CT = f'{Apri}/{Asec} A'
            
            ## Obtención del TP
            filtro_TP = (df_TPs['Nombre Digsilent'] == TP)
            Vpri = df_TPs[filtro_TP]['V primario'].iloc[0]
            Vsec = df_TPs[filtro_TP]['V Secundario'].iloc[0]
            cell_value_TP = f'{Vpri}/{Vsec} V'
            
            ## Escritura parámetros
            data_z1 = f"Z1mag= {z1mag} ohm sec \t- \t Z1ang= {z1ang} deg"
            data_z0 = f"Z0mag= {z0mag} ohm sec \t- \t Z0ang= {z0ang} deg"
            data_tang = f'TANG= {tang} deg'
            
            ## Determinación de las zonas
            df = pd.DataFrame()
            for i in range(4):
                
                
                # Se escribe en tabla cuando están todos los datos para el mho fase o mho residual o mho quad.
                bool_ = (
                all([ a != '-' for a in [znp[i], pp50n[i], znpd[i]]]) or
                all([a != '-' for a in [znmg[i]]]) or 
                all([ a != '-' for a in [xgn[i], rgn[i], l50n[i], gz50n[i], zngd[i]]])
                )
                if bool_:
                    ## Formato para Mho
                    Znp_str = f'Z{i+1}P: {znp[i]} ohm sec' if isinstance(znp[i], (int, float)) else '-'
                    
                    pp50_pri = pp50n[i] * Apri/Asec
                    if if_able_to_float(pp50_pri):
                        pp50_pri = int(pp50_pri)
                    
                    pp50n_str = f'50PP{i+1}: {pp50_pri} A prim' if isinstance(pp50n[i], (int, float)) else '-'
                    
                    znpd_str = f'Z{i+1}PD: {znpd[i]} cyc' if isinstance(znpd[i], (int, float)) else '-'
                    ## Mho Residual
                    znmg_str = f'Z{i+1}MG: {znmg[i]} ohm sec' if isinstance(znmg[i], (int, float)) else '-'
                    ## Quad
                    xgn_str = f'XG{i+1}: {xgn[i]} ohm sec' if isinstance(xgn[i], (int, float)) else '-'
                    rgn_str = f'RG{i+1}: {rgn[i]} ohm sec' if isinstance(rgn[i], (int, float)) else '-'
                    l50n_str = f'50L{i+1}: {l50n[i] * Apri/Asec} A prim' if isinstance(l50n[i], (int, float)) else '-'
                    gz50n_str = f'50GZ{i+1}: {gz50n[i] * Apri/Asec} A prim' if isinstance(gz50n[i], (int, float)) else '-'
                    k0m_str = f'k0m1: {k0m1} deg' if i == 0 else f'k0m: {k0m} deg'
                    k0a_str = f'k0a1: {k0a1} deg' if i == 0 else f'k0a: {k0a} deg'
                    zngd_str = f'Z{i+1}GD: {zngd[i]} cyc' if isinstance(zngd[i], (int, float)) else '-'
                    
                    columna_data = [ zona, "Zona "+ str(i+1), f'TTCC: {cell_value_CT} \t- \t TTPP: {cell_value_TP}',
                                    data_z1, data_z0, data_tang,
                                    'Distancia de Fase: Tipo Mho', Znp_str, pp50n_str, znpd_str,
                                    'Distancia Residual: Tipo Mho', znmg_str,
                                    'Distancia Residual: Tipo Quad', xgn_str, rgn_str, l50n_str,
                                    gz50n_str, k0m_str, k0a_str, zngd_str]
                    df[str(i)] = columna_data
        
        
        
        ## Determinación si existe hoja
        wb = load_workbook(filename = filepath_output_xlsx)
        sheet_names = wb.sheetnames
        ExisteHoja = True if f'Paño {paño}' in sheet_names else False
        
        if ExisteHoja:
            hoja = f'Paño {paño}'
            ws = wb[hoja]
            
            ## Se deja la tabla 2 casillas más abajo por debajo de la tabla 
            ## existente, en la misma columna que comienza la primera tabla.
            ## Se exporta la data de la 21 sobre la hoja ya existe (overlay).
            row_start, col_start = ws.max_row + 1, xlsx_InicioDeTabla(ws).column - 1
        else:
            ## Comienza en la casilla E2
            row_start, col_start = 1, 4
            
        ## Exportación del Dataframe
        xlsx_Export(df, filepath_output_xlsx, sheet_name = hoja,
                             index = False, header = False,
                             if_sheet_exists = 'overlay', 
                             startrow = row_start, startcol= col_start, 
                             )
        
        # =========================================================================
        # Formato Excel
        # =========================================================================
        
        ## Colores tablas
        fontsize = 10
        font = 'Arial'
        
        ## Formato estandarizado
        wb = load_workbook(filename = filepath_output_xlsx)
        list_sheet_names = wb.sheetnames

        borde_grueso = Border(
            left=Side(style="medium"),
            right=Side(style="medium"),
            top=Side(style="medium"),
            bottom=Side(style="medium") )
        
        start_row, start_col = row_start + 1, col_start + 1
        end_row, end_col = row_start + df.shape[0], col_start + df.shape[1]
        for sheet_name in list_sheet_names:
            ws = wb[sheet_name]
            
            ## Seteo de las Celdas Combinadas
            for row in ws.iter_rows(min_row = start_row, max_row = end_row,
                                    min_col = start_col, max_col = end_col):
                
                RowValoresIguales = all([ cell.value == row[0].value for cell in row])   
                if RowValoresIguales:
                    ws.merge_cells(start_column = start_col, end_column= end_col,
                                   start_row = row[0].row, end_row = row[0].row)

            ## Seteo de formato
            for row in range(start_row, end_row + 1):
                for col in range(start_col, end_col + 1): 
                    cell = ws.cell(row = row , column = col)
                    
                    ## Formato de texto
                    align = 'center'
                    number_format = '#,##0'
                    bold = True if 'Distancia ' in str(cell.value) else False
                    color_font = 'FFFFFF' if row in [start_row, start_row + 1] else None
                    fill = (
                        PatternFill(patternType='solid', fgColor= '339966') 
                        if row in [start_row, start_row + 1] 
                        else PatternFill(fill_type=None)
                        )
                    
                    ## Asignación del formato
                    cell.font = Font(name = font, size = fontsize, bold = bold, color = color_font)
                    cell.fill = fill
                    cell.alignment = Alignment(horizontal= align, vertical = 'center')
                    cell.number_format = number_format
                    cell.border = borde_grueso
            
        wb.save(filename = filepath_output_xlsx)
    
def simplificar_decimales(num):
    return float(num) if contar_decimales(num) >0 else int(num) 



def xlsx_Export(df, filepath_output_xlsx, sheet_name, header= True, index = True,
                if_sheet_exists = 'replace',
                datetime_format='dd/mm/yyyy',
                startrow = 0, startcol = 0):
    
    if not os.path.exists(filepath_output_xlsx):
        with pd.ExcelWriter(filepath_output_xlsx, engine="openpyxl", 
                            datetime_format = datetime_format, date_format="dd/mm/yyyy" ) as writer:
            df.to_excel(writer, sheet_name = sheet_name, header = header, index = index,
                        startrow = startrow, startcol = startcol)
    else:
        with pd.ExcelWriter(filepath_output_xlsx, engine="openpyxl", mode="a",
                            if_sheet_exists=if_sheet_exists, 
                            datetime_format = datetime_format, date_format="dd/mm/yyyy" ) as writer:
            df.to_excel(writer, sheet_name = sheet_name, header = header, index = index,
                        startrow = startrow, startcol = startcol)


def xlsx_SetDecimals(filepath_xlsx, decimals, bin_round = False , list_sheet_name = []):
    from openpyxl import load_workbook
    
    number_format = '#,##0.' + decimals * '0' if decimals > 0 else '#,##0'
    
    # Lectura del archivo Excel
    workbook = load_workbook(filename = filepath_xlsx)

    # En caso de no tener lista de hojas se revisan todas las hojas
    if not list_sheet_name:
        list_sheet_name = workbook.sheetnames
    
    ## Loop Principal
    for sheet_name in workbook.sheetnames:
        if sheet_name in list_sheet_name:
            ws = workbook[sheet_name]
            nrow = ws.max_row
            ncol = ws.max_column
            
            # Busca valor de float recorriendo columnas -> filas
            for j in range(1, ncol+1):
                for i in range(1, nrow+1):
                    if isinstance(ws.cell( row = i , column = j).value, float):
                        """
                        Si encuentra valor == float todos los números se adaptan a
                        la cantidad de decimales establecidas y se sigue a la siguiente columna
                        """
                        # Loop para modificar número de decimales para la columna j
                        for ii in range(1, nrow+ 1):
                            if isinstance(ws.cell( row = ii , column = j).value, (int,float)):
                                # Redondea si se activa el binario
                                if bin_round:
                                    ws.cell( row = ii, column = j).value = round( ws.cell( row = ii, column = j).value, decimals )
                                # Formato de decimales
                                ws.cell( row = ii, column = j).number_format = number_format
                        # Habiendo cambiado todos los datos de la columna se pasa a la siguiente
                        continue
    
    workbook.save(filename = filepath_xlsx)
    
def xlsx_InicioDeTabla(ws):
    ncol = ws.max_column
    nrow = ws.max_row

    BREAK = False
    ## Itera sobre columnas, luego sobre filas
    for row in range(1, nrow+1):
        for col in range(1, ncol+1):
            cell = ws.cell(row = row, column = col)
            if not pd.isna(cell.value):
                BREAK = True
                break
            
        if BREAK:
            break
    
    return cell
    