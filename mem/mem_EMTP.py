# -*- coding: utf-8 -*-
"""
Created on Tue Jan  6 11:36:50 2026

@author: milen
"""
import pandas as pd
import numpy as np
import emtp_helpers
import re
from pathlib import Path

def Columns_m(filepath_m):
    text = Path(filepath_m).read_text(encoding="utf-8", errors="ignore")
    ## Formato para el primer encuentro
    m0 = re.search(r"Ncontrol='([^']*)';", text)
    COLUMNAS = ['time']
    COLUMNAS += [m0.group(1)]
    ## Formato para los demás
    mn = re.findall(r"Ncontrol=strvcat\(Ncontrol,'([^']*)'\);", text)
    COLUMNAS += mn
    
    return COLUMNAS

def flags_BlackBox_ActivateOnly(activate_flag, EMTP_obj, list_all_flags):
    ModelData = EMTP_obj.getAttribute('ModelData')
    texto_iter = ModelData
    for flag in list_all_flags:
        new_value = 1 if flag == activate_flag else 0
        patron = rf'({re.escape(flag)}\s*=\s*)([^;]+)(\s*;)'
        texto_iter = re.sub(patron, rf'\g<1>{new_value}\g<3>', texto_iter, flags=re.MULTILINE)
    EMTP_obj.setAttribute('ModelData', texto_iter)

def getSignalByName(cct, signal_name):
    signals = cct.signals
    nS = signals.length
    for i in range(nS):
        if signals[i].name == signal_name:
            signal_obj = signals[i]
            return signal_obj
    return None
  

def getSignal_LF_Vphasor(signal):
    text = signal.getAttribute('SSPhasor')
    pattern_V = r'\d\.\d+'
    pattern_ang = r'\d\.\d+$'
    Vpoi_LF = re.search(pattern_V, text)
    ang_LF = re.search(pattern_ang, text)
    V, ang = Vpoi_LF.group(0), ang_LF.group(0)
    return [V,ang]

def NumpyArray_To_String(np_array):
    string = "\r\n".join(" ".join(map(str, fila)) for fila in np_array)
    return string

def Results_mda(filepath_output_csv, cct):
    ## Definición de los filepaths
    filepath_mda = Path(cct.fileDir + Path(cct.filePath).stem + r'_pj') / Path(Path(cct.filePath).stem + '.mda')
    filepath_m = Path(cct.fileDir + Path(cct.filePath).stem + r'_pj') / Path(Path(cct.filePath).stem + 'm.m')
    
    ## Datos del archivo .mda
    DATA = np.array(emtp_helpers.reading_mda(filepath_mda))
    
    ## Columnas del archivo .mda
    columnas = Columns_m(filepath_m)
    
    ## Unión del Dataframe y Export
    df = pd.DataFrame(DATA, columns = columnas)
    return df
    
def Run_LF_TimeDomain(cct, globalObj):
    ## Set Load-Flow
    emtp_helpers.set_device_parameters(globalObj, 'SIMOPT', {'LoadFlow' : '1'})
    cct.runSimulation("lf", 0)
    # Ciclo para revisar si la simulación sigue ejecutándose
    while cct.simulationStatus != 1:
        if cct.simulationStatus == 1:
            break
    ## Simulación dinámica
    emtp_helpers.set_device_parameters(globalObj, 'SIMOPT', {'LoadFlow' : '0'})
    resultsObj = emtp_helpers.run_emtp_simulation(cct, 999)
    
    # Retorna resultados de Simulación dinámica
    return resultsObj


def set_BlackBox_Value(EMTP_obj, var, value):
    ModelData = EMTP_obj.getAttribute('ModelData')
    variables_defined = [ variable_value.split('=')[0] for variable_value in ModelData.split('\n')]

    if var in variables_defined:
        ## Seteo del ModelData
        value_ModelData = str(value).replace(',','') if isinstance(value, list) else value
        ModelData = EMTP_obj.getAttribute('ModelData')
        patron_var = rf'(?m)^[ \t]*{re.escape(var)}\s*=\s*([^;]+)\s*;'
        patron_value = rf'{var}={value_ModelData};'
        texto_iter = re.sub(patron_var, patron_value, ModelData)
        EMTP_obj.setAttribute('ModelData', texto_iter)

        ## Seteo del XMLDataGrids (Para máscara)
        XMLDataGrids = EMTP_obj.getAttribute('XMLDataGrids')
        pattern = re.compile(rf'(CDATA\[{re.escape(var)}\]\]></cell><cell><!\[CDATA\[)(.*?)(\]\]><)')
        replace = rf'\g<1>{value}\g<3>'
        texto_XML = re.sub(pattern, replace, XMLDataGrids)
        EMTP_obj.setAttribute('XMLDataGrids', texto_XML)
        return True

    else:
        raise ValueError(f'La variable "{var}" no existe dentro del BlackBox "{EMTP_obj.name}"')

def StringArray_To_Numpy(string):
    arr = np.array([ fila.split() for fila in string.splitlines()], dtype = float)
    return arr
    
def TB_FormData_ModelData(xdata, ydata):
    if len(xdata) != len(ydata): 
        raise ValueError('Las dimensiones de xdata e ydata no coinciden')
    # Inicialización de texto
    n = len(xdata)    
    FormData = f'@@{n}@'
    ModelData = ''
    # Lectura de DATA
    for i in range(n):
        FormData += f'{xdata[i]}\t{ydata[i]}\n' if i !=(n-1) else f'{xdata[i]}\t{ydata[i]}'
        ModelData += f'{xdata[i]} {ydata[i]}\n' if i !=(n-1) else f'{xdata[i]} {ydata[i]}'
    FormData += '@ON@@@@'
    return FormData, ModelData

# def ExportMDA_to_csv(cct):
#     a = emtp_helpers.reading_mda(path_mdafile)