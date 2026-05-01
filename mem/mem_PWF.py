# -*- coding: utf-8 -*-
"""
Created on Tue Sep  2 10:32:49 2025

@author: milen
"""

import pandas as pd
import os
import numpy as np
import importlib
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.styles import Border, Side
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl.worksheet._reader")

def COCI_CrearElementosComShc(list_fallas, folder_ECC, BARRAS, app,
                              bin_ConsiderarProtecciones = False, metodo = 'IEC 60909 2001'):
    """
    Valors aceptados para el método:
        >IEC 60909 2001
        >complete
    """
    Print(f'-- Comienza creación de carpeta {folder_ECC.loc_name} dentro del StudyCase Activo, SetSelect y ComShc --', app)
    
    # =============================================================================
    # SetSelect    
    # =============================================================================
    ## Crea SetSelect de Barras
    if not any([ obj.GetClassName() == 'SetSelect' for obj in folder_ECC.GetContents() ]):
        set_barras = folder_ECC.CreateObject('SetSelect','barras')
    else:
        set_barras = folder_ECC.GetContents('barras.SetSelect')[0]
    # Elimina el contenido
    set_barras.Clear()
    # Llena el SetSelect barras
    for barra in BARRAS:
        set_barras.AddRef(barra)
    Print('->Creación de SetSelect Exitosa', app)
    
    # =============================================================================
    # Creación COCIs    
    # =============================================================================
    ## Creación de los COCIs
    dict_shc = {'3F': '3psc',
                '2F': '2psc',
                '2FT': '2pgf',
                '1FT': 'spgf'
                }
    # Elimina los ComShc existentes:
    for shc in folder_ECC.GetContents('*.ComShc'):
        shc.Delete()
    
    # Crea ComShc
    dict_metodo = {
        'IEC 60909 2001' : 1,
        'complete' : 3
        }
    int_metodo = dict_metodo[metodo]
    
    FALLAS = []
    for name_cc in list_fallas:
        
        # Lectura de falla y Rfalla solicitada
        if 'FT' not in name_cc and len(name_cc) > 2:
            falla = name_cc[:2]
            rfalla = float(name_cc[2:])
        elif 'FT' in name_cc and len(name_cc) > 3:
            falla = name_cc[:3]
            rfalla = float(name_cc[3:])
        else:
            falla = name_cc
            rfalla = 0.001
            """
            Se setea un rfalla muy pequeño para evitar malas lecturas de
            protecciones de distancia con fallas 3F con r=0. Se verificó
            que incluir este valor pequeño de r no afecta las corriente respecto
            a r=0.
            """
        
        mode = dict_shc[falla]
        
        com_shc = GetOrCreate(name_cc, 'ComShc', folder_ECC, app)
        # Basic options
        com_shc.iopt_shc = mode
        com_shc.iopt_mde = int_metodo 
        if metodo == 'IEC 60909 2001':
            com_shc.iec_pub = 2001
        com_shc.Rf = rfalla
        com_shc.iopt_allbus = 0
        com_shc.shcobj = set_barras
        com_shc.Ta = 0.04
            
        # Advanced options
        if metodo == 'IEC 60909 2001':
            com_shc.iopt_cdef = 1
            com_shc.cfac = 1.1
        com_shc.iopt_prot = 1 if bin_ConsiderarProtecciones else 0
        # Output
        com_shc.iopt_asc = 0
        Print(f'->Creación de Cortocircuito {name_cc} Exitosa', app)
        
        FALLAS.append(com_shc)
    Print('----------------------------------------------------------\n', app)
    
    return FALLAS, set_barras
    
def COCI_Enmallamiento(app):
    print('-- Comienza Enmallamiento --')
    
    for t in app.GetCalcRelevantObjects('*.ElmTr2'):
        t.outserv = 0
    
    for t in app.GetCalcRelevantObjects('*.ElmTr3'):
        t.outserv = 0
        
    for l in app.GetCalcRelevantObjects('*.ElmLne'):
        l.outserv = 0
        
    for s in app.GetCalcRelevantObjects('*.ElmCoup'):
        s.on_off = 1
        
    for c in app.GetCalcRelevantObjects('*.ElmSind'):
        c.outserv = 0
        
    for c in app.GetCalcRelevantObjects('*.ElmScap'):
        c.outserv = 0
    scen = app.GetActiveScenario()    
    scen.Save()
    print(
        'Se cierran todos los interruptores del sistema y se dejan en servicio '
        'los elementos TR2, TR3, Lne, Scap y Sind '  )
    
def COCI_Execute(FALLAS, SET_BARRAS, STUDY_CASES, filepath_output, app,
                 bin_export_diagramas = False, list_diagramas = [], formato_diagrama = 'pdf',
                 IsEngine = False, df_barras = None):
    
    Print('-- Comienza Simulación COCIs y Extracción de Datos --', app)
    import mem_xlsx
    if not IsEngine:
        importlib.reload(mem_xlsx)
        
    VARIABLES = [
        'm:Ikss:A', 'm:Ikss:B', 'm:Ikss:C',
        'm:Ip:A', 'm:Ip:B', 'm:Ip:C',
        'm:Ib:A', 'm:Ib:B', 'm:Ib:C',
        'm:idc', 'Idc NTSyCS',
        'm:Iasy', 'Iasy NTSyCS',
        'm:Ik:A', 'm:Ik:B', 'm:Ik:C',
        'm:Ith:A', 'm:Ith:B', 'm:Ith:C',
        'm:I0x3',
        'm:XtoR'
        ]
    
    # Columnas del DataFrame Final
    df_columns = ['Study Case', 'Escenario','Nombre Digsilent','Nombre Informe','Falla'] + VARIABLES
    n_cols = len(df_columns)

    # Obtención de barras a analizar
    BARRAS = SET_BARRAS.AllBars()
    n_bus = len(BARRAS)
    
    # Obtención de COCIs a analizar
    if not IsEngine:
        for falla in FALLAS:
            falla.shcobj = SET_BARRAS
    n_shc = len(FALLAS)

    for study_case in STUDY_CASES:
        study_case.Activate()
        study_case_name = study_case.loc_name
        ## Escenario
        scen = app.GetActiveScenario()
        scen_name = scen.loc_name
        scen.Activate()
        
        ## Inicialización de Datos
        DATA = np.empty((n_bus* n_shc, n_cols), dtype = object)
        i = 0
        for shc in FALLAS:
            name_falla = shc.loc_name
            Print(f'-> Escenario: {scen_name} - Falla {name_falla}', app)
            shc.Execute()
            ## Exportación de Imágenes de Diagramas
            if bin_export_diagramas:
                for diagrama in list_diagramas:
                    Print(f'> Exportando diagrama: {diagrama.loc_name}', app)
                    NameDiagram = diagrama.loc_name
                    NombreExport = '-'.join([NameDiagram, scen_name, name_falla])
                    ExportDiagram(NameDiagram, diagrama.GetClassName() , NombreExport, formato_diagrama, filepath_output, app)
            
            ## Extracción de datos por barra
            for bus_obj in BARRAS:
                name_bus = bus_obj.loc_name
                ## Definición del Nombre de Informe 
                if IsEngine:
                    filtro = df_barras['Nombre Digsilent'] == bus_obj.loc_name
                    name_informe = df_barras[filtro]['Nombre Informe'].iloc[0]
                else:
                    name_informe = bus_obj.for_name
                    
                Print(f'  Extrayendo datos de barra: {name_bus}', app)
                row_results = [study_case_name, scen_name, name_bus, name_informe, name_falla]
                for var in VARIABLES:
                    ## Extracción de Datos
                    if bus_obj.HasAttribute(var):
                        row_results.append(bus_obj.GetAttribute(var))
                    ## Extracción de datos según NTSyCS
                    elif 'NTSyCS' in var:
                        ikss_max = max(bus_obj.GetAttribute(ikss) for ikss in ['m:Ikss:A', 'm:Ikss:B', 'm:Ikss:C'])
                        XtoR = bus_obj.GetAttribute('m:XtoR')
                        if 'Idc' in var:
                            idc_NTSyCS = ikss_max * np.sqrt(2) * np.exp(- (4 * np.pi)/ XtoR) if bus_obj.IsEnergized() else 0
                            row_results.append(idc_NTSyCS)
                        elif 'Iasy' in var:
                            iasy_NTSyCS = ikss_max * np.sqrt(1+ 2*np.exp(-(8*np.pi)/(XtoR) ) ) if bus_obj.IsEnergized() else 0
                            row_results.append(iasy_NTSyCS)
                    ## np.nan para cuando no existe el atributo
                    else:
                        row_results.append(np.nan)
                
                # Pegado de Resultados al DATAFRAME
                DATA[i,:] = np.array(row_results, dtype = object)
                i += 1
        
        ## Generación del df
        df_DATA = pd.DataFrame(DATA, columns = df_columns)
        
        # Carpeta de resultados por escenario
        filepath_folder_output = os.path.join(filepath_output, 'ResultadosCOCI_PorEscenario')
        mem_xlsx.GetOrCreateFolder(filepath_folder_output)
        
        # Exportación xlsx
        filename = f'ResultadosCOCI_{study_case_name}.xlsx'
        filepath_output_xlsx = os.path.join(filepath_folder_output, filename)
        mem_xlsx.xlsx_Export(df_DATA, filepath_output_xlsx, 'raw_data')
    Print('-----------------------------------------------------', app)

def comparativa_PWF_Infotecnica_LAT(df_LAT, df_CEN_LAT, app):
    import mem_xlsx
    ## Dataframe Digsilent
    df_PWF_raw = ParametrosLAT_to_df(df_LAT, app)
    dict_ = mem_xlsx.dict_PWF_to_dfmem_LAT()
    df_PWF = mem_xlsx.df_CambiarColumns_dictColumns(df_PWF_raw, dict_)

    ## Dataframe Infotecnica
    dict_ = mem_xlsx.dict_Infotecnica_to_dfmem_LAT()
    df_CEN = mem_xlsx.infotecnica_param(df_LAT, df_CEN_LAT, dict_)

    ## Agregado de columna Fuente
    list_fuente_PWF = ['PowerFactory' for i in range(df_PWF.shape[0])]
    list_fuente_CEN = ['Infotécnica' for i in range(df_CEN.shape[0])]
    df_CEN.insert(0, 'Fuente', list_fuente_CEN)
    df_PWF.insert(0, 'Fuente', list_fuente_PWF)

    ## Renombre de columnas para generar consistencia
    dict_reemplazo_CEN = {
        }
    dict_reemplazo_PWF = {
        }
    
    df_CEN.rename(columns = dict_reemplazo_CEN, inplace = True)
    df_PWF.rename(columns = dict_reemplazo_PWF, inplace = True)
    
    ## Generación del DataFrame Comparativo
    df1r = df_PWF.reset_index(drop=True)
    df2r = df_CEN.reset_index(drop=True)

    df_resumen = (
        pd.concat([df1r, df2r], keys=[0, 1])
          .swaplevel(0, 1)
          .sort_index()
          .reset_index(drop=True)
    )
    
    return df_resumen

def comparativa_PWF_Infotecnica_TR2(df_TR2, df_CEN_TR2, app):
    import mem_xlsx
    ## Dataframe Digsilent
    df_PWF_raw = ParametrosTR2_to_df(df_TR2, app)
    dict_ = mem_xlsx.dict_PWF_to_dfmem_TR2()
    df_PWF = mem_xlsx.df_CambiarColumns_dictColumns(df_PWF_raw, dict_)

    ## Dataframe Infotecnica
    dict_ = mem_xlsx.dict_Infotecnica_to_dfmem_TR2()
    df_CEN_raw = mem_xlsx.infotecnica_param(df_TR2, df_CEN_TR2, dict_)
    df_CEN = mem_xlsx.dfInfotecnicaTR2_to_dfmem(df_CEN_raw)

    ## Agregado de columna Fuente
    list_fuente_PWF = ['PowerFactory' for i in range(df_PWF.shape[0])]
    list_fuente_CEN = ['Infotécnica' for i in range(df_CEN.shape[0])]
    df_CEN.insert(0, 'Fuente', list_fuente_CEN)
    df_PWF.insert(0, 'Fuente', list_fuente_PWF)

    ## Renombre de columnas para generar consistencia
    dict_reemplazo_CEN = {
        'ONAN[MVA]': 'Sn[MVA]',
        }
    dict_reemplazo_PWF = {
        
        }
    
    df_CEN.rename(columns = dict_reemplazo_CEN, inplace = True)
    df_PWF.rename(columns = dict_reemplazo_PWF, inplace = True)

    ## Generación del DataFrame Comparativo
    df1r = df_PWF.reset_index(drop=True)
    df2r = df_CEN.reset_index(drop=True)

    df_resumen = (
        pd.concat([df1r, df2r], keys=[0, 1])
          .swaplevel(0, 1)
          .sort_index()
          .reset_index(drop=True)
    )
    
    return df_resumen

def comparativa_PWF_Infotecnica_TR3(df_TR3, df_CEN_TR3, app):
    import mem_xlsx
    ## Dataframe Digsilent
    df_PWF_raw = ParametrosTR3_to_df(df_TR3, app)
    dict_ = mem_xlsx.dict_PWF_to_dfmem_TR3()
    df_PWF = mem_xlsx.df_CambiarColumns_dictColumns(df_PWF_raw, dict_)

    ## Dataframe Infotecnica
    dict_ = mem_xlsx.dict_Infotecnica_to_dfmem_TR3()
    df_CEN_raw = mem_xlsx.infotecnica_param(df_TR3, df_CEN_TR3, dict_)
    df_CEN = mem_xlsx.dfInfotecnicaTR3_to_dfmem(df_CEN_raw)

    ## Agregado de columna Fuente
    list_fuente_PWF = ['PowerFactory' for i in range(df_PWF.shape[0])]
    list_fuente_CEN = ['Infotécnica' for i in range(df_CEN.shape[0])]
    df_CEN.insert(0, 'Fuente', list_fuente_CEN)
    df_PWF.insert(0, 'Fuente', list_fuente_PWF)

    ## Renombre de columnas para generar consistencia
    dict_reemplazo_CEN = {
        'ONAN_at[MVA]': 'Sn_at[MVA]',
        'ONAN_mt[MVA]': 'Sn_mt[MVA]',
        'ONAN_bt[MVA]': 'Sn_bt[MVA]',
        }
    dict_reemplazo_PWF = {
        
        }

    df_CEN.rename(columns = dict_reemplazo_CEN, inplace = True)
    df_PWF.rename(columns = dict_reemplazo_PWF, inplace = True)

    ## Generación del DataFrame Comparativo
    df1r = df_PWF.reset_index(drop=True)
    df2r = df_CEN.reset_index(drop=True)

    df_resumen = (
        pd.concat([df1r, df2r], keys=[0, 1])
          .swaplevel(0, 1)
          .sort_index()
          .reset_index(drop=True)
    )

    return df_resumen



def Create_Or_DeleteAndCreate(NameChildren, ClassChildren, Parent, app):
    ## Elimina el objeto si existe
    for obj in Parent.GetContents():
        if obj.loc_name == NameChildren and obj.GetClassName() == ClassChildren:
            obj.Delete()
            break
    ## Crea el objeto
    new_obj = Parent.CreateObject(ClassChildren, NameChildren)
    return new_obj


def CT_crear(df_CTs, CT_lib,app, bin_CGE = False):
    print("--------------- Creación de CTs -------------")
    ## Obtención del Type Genérico para los CTs
    CT_type = GetOrCreate('CT_Type', 'TypCt', CT_lib, app)
    list_Ipri = CT_type.primtaps
    list_Isec = CT_type.sectaps
    
    dict_orientation ={
        'Branch': 0,
        'Busbar': 1,
        }
    ## Lectura de las filas
    for _, row in df_CTs.iterrows():
        chr_name, paño = row['chr_name'], row['Paño']
        CT_name = row['Nombre Digsilent']
        iprim, isec = row['A primario'], row['A Secundario']
        orientation, n_phases, connection = row['Orientation'], row['No. Phases'], row['Connection'] 
        
        ## Valor de chr_name por defecto
        if pd.isna(chr_name): 
            chr_name = ''
        
        ## Obtención del nombre del Cub de ubicación del CT
        cub_name = "Paño "+ paño if bin_CGE else paño
        
        ## Agregado de  la corriente nominal del primario y secundario
        if iprim not in CT_type.primtaps:
            list_Ipri.append(iprim)
            CT_type.primtaps = sorted(list_Ipri)
        if isec not in CT_type.sectaps:
            list_Isec.append(isec)
            CT_type.sectaps = sorted(list_Isec)
        
        ## Creación/Obtención y seteo del TC
        cub_obj = GetObj_By_chrname(cub_name, 'StaCubic', chr_name,  app)
        CT_obj = GetOrCreate(CT_name, 'StaCT', cub_obj, app)
        CT_obj.typ_id = CT_type
        CT_obj.chr_name = chr_name
        CT_obj.ptapset = iprim
        CT_obj.stapset = isec
        CT_obj.ciorient = dict_orientation[orientation]
        CT_obj.iphase = n_phases
        CT_obj.stapcon = connection
        
        print(f"✅✅ {CT_name} seteado exitosamente ✅✅")   
    print("------------------ Finalizado ----------------\n\n")


def DeleteContents(obj, app):
    for ele in obj.GetContents():
        ele.Delete()
        

def ExportDiagram(NameDiagram, TypeDiagram, NombreExport, formato, filepath_output, app):
    import mem_xlsx
    ## Obtención del Diagrama
    SetDesktop = app.GetFromStudyCase('SetDesktop')
    if SetDesktop.GetContents(NameDiagram + '.' + TypeDiagram):
        diagrama = SetDesktop.GetContents(NameDiagram + '.'+ TypeDiagram)[0]
    else:
        raise ValueError (f'Diagrama {diagrama.loc_name}.{TypeDiagram} no encontrado {SetDesktop.loc_name}.')
    diagrama.Show()

    ## Obtención del Objeto para exportar y
    ComWr = app.GetFromStudyCase('ComWr')
    ComWr.iopt_nonly = 0
    ComWr.drawPageFrame = 1
    ComWr.iopt_md = 1

    ## Asignación de formato
    ComWr.iopt_rd = formato
    ## Nombre de archivo resultante
    if '/' in NombreExport:
        NombreExport = NombreExport.replace('/','')
    ## Creación u obtención de carpeta DIAGRAMAS
    filepath_output_folder = mem_xlsx.GetOrCreateFolder(os.path.join(filepath_output, 'Diagramas_Export'))
    ComWr.f = os.path.join(filepath_output_folder, NombreExport + '.' + formato)

    ## Exportación de Imagen
    ComWr.Execute()



def flags_DSL_ActivateOnly(activate_flag, DSL_obj, list_all_flags, app):
    for var_flag in list_all_flags:
        if var_flag == activate_flag:
            setattr(DSL_obj, var_flag, 1)
        else:
            setattr(DSL_obj, var_flag, 0)
            
def FP_CrearBase(df_EscenariosBase, df_ElementosContingencias, app):
    print('-- Comienza Creación de Escenarios FP y Seteo de Contingencias --')
    import mem_xlsx
    # Lectura de escenarios base y elementos de contingencia
    ESCENARIOS = df_EscenariosBase.dropna().unique().tolist()
    ELEMENTOS = df_ElementosContingencias.dropna().unique().tolist()
    # Creación diccionario de identificación de elemento
    # Creando el diccionario permite tiempos de simulación más rápidos
    dict_obj = {}
    for ele_name in ELEMENTOS:
        #Si es línea
        if app.GetCalcRelevantObjects(ele_name + '.ElmLne'): 
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmLne')[0]
        #Si es Branch
        elif app.GetCalcRelevantObjects(ele_name + '.ElmBranch'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmBranch')[0]
        #Si es Trafo2
        elif app.GetCalcRelevantObjects(ele_name + '.ElmTr2'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmTr2')[0]
        #Si es Trafo3
        elif app.GetCalcRelevantObjects(ele_name + '.ElmTr3'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmTr3')[0]
        #Si es barra
        elif app.GetCalcRelevantObjects(ele_name + '.ElmTerm'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmTerm')[0]
        else:
            raise ValueError(f'No se encuentra el objeto {ele_name} como objeto ElmLne, ElmBranch, ElmTr2'
                             ', ElmTr ni ElmTerm.')
        dict_obj[ele_name] = ele_obj
        
    # Creación de contingencias por escenario
    for scen_name in ESCENARIOS:
        scen_obj = GetOperationScenario(scen_name, app)
        # Obtención del nombre base para escenarios y nombre sufijo
        scen_prefijo = scen_name[:-1] if mem_xlsx.if_able_to_float(scen_name[-1]) else scen_name
        scen_sufijo = str(int(scen_name[-1]) + 1) if mem_xlsx.if_able_to_float(scen_name[-1]) else '1'
        # Carpeta de ubicación del caso base
        carpeta_scen = scen_obj.GetParent()
        for ele_name in ELEMENTOS:
            # Toma el escenario existente o copia el escenario base
            scenContingencia_name = scen_prefijo + scen_sufijo
            scenContingencia_obj = GetOrCreateCopyFrom(scenContingencia_name,
                                                        scen_obj,
                                                        carpeta_scen, app)
            scenContingencia_obj.Activate()
            ## Identificación del elemento
            ele_obj = dict_obj[ele_name]
            # Seteo del fuera de servicio
            if ele_obj.GetClassName() == 'ElmBranch':
                for i in ele_obj.GetContents():
                    i.outserv = 1
            else:
                ele_obj.outserv = 1
            
            # Guardado del escenario
            scenContingencia_obj.Save()
            scen_sufijo = str(int(scen_sufijo) + 1) 
            print(f'->Se setea Escenario: {scenContingencia_name} - Contingencia: {ele_name}')
        scen_obj.Activate()
    print('-----------------------------------------------------------------')


    
def FP_Execute(scenarios, df_inputs, filepath_output, app,
               bin_export_diagramas = False, list_diagramas = [], formato_diagrama = 'pdf'):
    print('-- Comienza Simulación FPs y Extracción de Datos --')
    import mem_xlsx
    # Obtención de Escenarios a analizar
    if type(scenarios) != list:
        scenarios = [scenarios]

    # Definición de Variables 
    VARIABLES_lat = ['c:loading', 'm:I1:bus1', 'm:I1:bus2']
    VARIABLES_tr2 = ['c:loading', 'm:I1:bushv', 'm:I1:buslv']
    VARIABLES_tr3 = ['c:loading', 'm:I1:bushv', 'm:I1:busmv', 'm:I1:buslv']
    VARIABLES_bus = ['b:unom', 'm:u1']
    VARIABLES = ['c:loading', 'm:I1:bus1', 'm:I1:bus2', 'm:I1:bushv', 'm:I1:busmv', 'm:I1:buslv', 'b:unom' ,'m:u1']

    dict_VARIABLES = {
        'ElmLne': VARIABLES_lat,
        'ElmBranch': VARIABLES_lat,
        'ElmTr2': VARIABLES_tr2,
        'ElmTr3': VARIABLES_tr3,
        'ElmTerm': VARIABLES_bus,
        }

    # Columnas del DataFrame Final
    df_columns_general = ['Escenario','Contingencia','Nombre Digsilent','Nombre Informe','Elemento', 'DATA_INPUTS_Inom[kA]']
    ncol_gen = len(df_columns_general)
    df_columns = df_columns_general + VARIABLES

    # Creación diccionario de identificación de elemento (mejores tiempos de simulación)
    dict_obj = {}
    for _, row in df_inputs.iterrows():
        ele_name = row['Nombre Digsilent']
        #Si es línea
        if app.GetCalcRelevantObjects(ele_name + '.ElmLne'): 
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmLne')[0]
        #Si es Branch
        elif app.GetCalcRelevantObjects(ele_name + '.ElmBranch'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmBranch')[0]
        #Si es Trafo2
        elif app.GetCalcRelevantObjects(ele_name + '.ElmTr2'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmTr2')[0]
        #Si es Trafo3
        elif app.GetCalcRelevantObjects(ele_name + '.ElmTr3'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmTr3')[0]
        #Si es barra
        elif app.GetCalcRelevantObjects(ele_name + '.ElmTerm'):
            ele_obj = app.GetCalcRelevantObjects(ele_name + '.ElmTerm')[0]
        else:
            raise ValueError(f'No se encuentra el objeto {ele_name} como objeto ElmLne, ElmBranch, ElmTr2'
                             ', ElmTr ni ElmTerm.')
        dict_obj[ele_name] = ele_obj
        
    # Creación de DATA
    n_ele= len(df_inputs)
    n_scen = len(scenarios)
    n_cols = len(df_columns)
    DATA = np.empty(( n_ele * n_scen, n_cols), dtype = object)

    # Obtención de ComLdf
    ldf = app.GetFromStudyCase('ComLdf')
    # Extracción de Resultados
    i = 0
    for scen in scenarios:
        scen.Activate()
        scen_name = scen.loc_name
        escenario, contingencia = scen_name.rsplit('.',1)
        flag_ldf = ldf.Execute()
        
        ## Exportación de Imágenes de Diagramas
        if bin_export_diagramas:
            for diagrama in list_diagramas:
                print(f'> Exportando diagrama: {diagrama.loc_name}')
                name_scen = app.GetActiveScenario().loc_name
                NameDiagram = diagrama.loc_name
                NombreExport = '-'.join([NameDiagram, name_scen])
                ExportDiagram(NameDiagram, 'SetDeskpage' , NombreExport, formato_diagrama, filepath_output, app)
                
        # Aviso de no convergencia
        if flag_ldf:
            print(f'Escenario "{scen.loc_name}" no converge.')
            continue
        else:
            print(f'✅✅ Escenario "{scen.loc_name}" calculado ✅✅')
              
        ## Iteración por cada elemento
        for _, row in df_inputs.iterrows():
            ele_name = row['Nombre Digsilent']
            ele_obj = dict_obj[ele_name]
            ClaseElemento = ele_obj.GetClassName()
            # Adición de Inom
            if ClaseElemento in ['ElmLne','ElmBranch']:
                index = df_columns_general.index('DATA_INPUTS_Inom[kA]')
                Inom = row['Inom[kA]'] if mem_xlsx.if_able_to_float(row['Inom[kA]']) else np.nan
            else:
                Inom = np.nan
            # Datos Generales
            DATA[i,:ncol_gen] = np.array([escenario, contingencia, ele_name,
                                          row['Nombre Informe'], ClaseElemento, Inom], dtype = object)
            # Datos PWF
            for var in dict_VARIABLES[ClaseElemento]:
                index = VARIABLES.index(var) + ncol_gen
                DATA[i, index] = ele_obj.GetAttribute(var) if ele_obj.HasAttribute(var) else np.nan
            
            i += 1

    # Exportación de Datos
    df_DATA = pd.DataFrame(DATA, columns = df_columns)

    filepath_output_xlsx = os.path.join(filepath_output, 'ResultadosFP.xlsx')
    mem_xlsx.xlsx_Export(df_DATA, filepath_output_xlsx, 'raw_data')
    print('---------------------------------------------------')

def getattr_chain(obj, path, default=None):
    cur = obj
    for part in path.split("."):
        if cur is None:
            return default
        if hasattr(cur, part):
            cur = getattr(cur, part)
        else:
            return default
    return cur

def GetObj_By_chrname(obj_name, obj_class, chr_name, app):
    if len(chr_name) > 20:
        print(
            f'el atributo "chr_name: {chr_name}" contiene más de 20 caractéres.'
             'Esto puede generar errores en la obtención del objeto.'
            )
    OBJS = [c for c in app.GetCalcRelevantObjects(obj_name +"." + obj_class) if chr_name == c.chr_name]
    ## Caso que no se encuentre el Cub -> Error
    if not OBJS:
        raise ValueError(
            f'El Objeto "{obj_name}.{obj_class}" con Charasteristic Name "{chr_name}" no existe.'
            )
    ## Caso que se encuentre más de 1 Cub -> Error
    elif len(OBJS) > 1 :
        n = sum(OBJS)
        raise ValueError(
            f'Existen "{n}" objetos "{obj_name}.{obj_class}" con Charasteristic Name "{chr_name}".'
            )
    ## Retorno del Cub buscado
    else:
        obj = OBJS[0]
        return obj
        
def GetObject_ByName_InListOfDataObject(name, lista, app):
    lista_name = [obj.loc_name for obj in lista]
    if name in lista_name:
        return lista[lista_name.index(name)]
    else:
        return None 

def GetObject_ByChrName_InListOfDataObject(chr_name, lista, app):
    lista_name = [obj.chr_name for obj in lista]
    obj = lista[lista_name.index(chr_name)]
    return obj

def GetAndEraseAndRecreateOrCreate(NameChildren, ClassChildren, Parent, app):
    if Parent.GetContents(NameChildren):
        obj = Parent.GetContents(NameChildren)[0]
        obj.Delete()
        return Parent.CreateObject(ClassChildren, NameChildren)
    else:
        return Parent.CreateObject(ClassChildren, NameChildren)

def GetOrCreate(NameChildren, ClassChildren, Parent, app):
    if Parent.GetContents(NameChildren):
        return Parent.GetContents(NameChildren)[0]
    else:
        return Parent.CreateObject(ClassChildren, NameChildren)

def GetOrCreateCopyFrom(NameChildren, CopyObject ,Parent, app):
    if Parent.GetContents(NameChildren):
        return Parent.GetContents(NameChildren)[0]
    else:
        obj = Parent.AddCopy(CopyObject)
        obj.loc_name = NameChildren
        return obj
    
def GetOperationScenario(name_scen, app):
    scens = app.GetProjectFolder('scen')
    ESCENARIOS = scens.GetContents(name_scen + '.IntScenario', 1)
    if len(ESCENARIOS) > 1:
        raise ValueError(f'Existen {len(ESCENARIOS)} escenarios de nombre {name_scen}')
    elif len(ESCENARIOS) == 0:
        raise ValueError(f'No existen escenarios de nombre {name_scen}')
    else:
        return ESCENARIOS[0]
    
def GetOperationScenarioOfFolder(name_folder, app):
    scens = app.GetProjectFolder('scen')
    CARPETAS = scens.GetContents(name_folder + '.IntFolder', 1)
    
    ## Casos de Error
    if len(CARPETAS) > 1:
        raise ValueError(f'Existen {len(CARPETAS)} carpetas de nombre "{name_folder}"')
    elif len(CARPETAS) == 0:
        raise ValueError(f'No existen carpetasa de nombre "{name_folder}"')
    
    ## Obtención de todos los Operation Scenarios dentro del folder
    folder = CARPETAS[0]
    contenido = folder.GetContents(1)
    ESCENARIOS = [obj for obj in contenido if obj.GetClassName() == 'IntScenario']    
    return ESCENARIOS


def GetOperationScenarios_From_Dataframe(df, app):
    scenarios = []
    for _, row in df.iterrows():
        name, categoria = row['Nombre'], row['Categoría']
        if categoria == 'Escenario':
            scenarios.append( GetOperationScenario(name, app) )
        elif categoria == 'Carpeta de Escenarios':
            scenarios = scenarios + GetOperationScenarioOfFolder(name, app)
    return scenarios

def GetStudyCase(name_study, app):
    study_prjfolder = app.GetProjectFolder('study')
    STUDY_CASES = study_prjfolder.GetContents(name_study + '.IntCase', 1)
    if len(STUDY_CASES) > 1:
        raise ValueError(f'Existen {len(STUDY_CASES)} escenarios de nombre {name_study}')
    elif len(STUDY_CASES) == 0:
        raise ValueError(f'No existen escenarios de nombre {name_study}')
    else:
        return STUDY_CASES[0]
    
def GetStudyCaseOfFolder(name_folder, app):
    study_prjfolder = app.GetProjectFolder('study')
    CARPETAS = study_prjfolder.GetContents(name_folder + '.IntFolder', 1)
    
    ## Casos de Error
    if len(CARPETAS) > 1:
        raise ValueError(f'Existen {len(CARPETAS)} carpetas de nombre "{name_folder}"')
    elif len(CARPETAS) == 0:
        raise ValueError(f'No existen carpetasa de nombre "{name_folder}"')
    
    ## Obtención de todos los Operation Scenarios dentro del folder
    folder = CARPETAS[0]
    contenido = folder.GetContents('*.IntCase',1)
    
    STUDY_CASES = [obj for obj in contenido]    
    return STUDY_CASES
    
def GetStudyCase_From_Dataframe(df, app):
    STUDY_CASES = []
    for _, row in df.iterrows():
        name, categoria = row['Nombre'], row['Categoría']
        if categoria == 'Study Case':
            STUDY_CASES.append( GetStudyCase(name, app) )
        elif categoria == 'Carpeta de Study Cases':
            STUDY_CASES = STUDY_CASES + GetStudyCaseOfFolder(name, app)
    return STUDY_CASES

def fusible_crear(df_FUSIBLES, fuse_lib, app, bin_CGE = False):
    print("--------------- Creación de Fusibles -------------")
    for _, row in df_FUSIBLES.iterrows():
        chr_name, name = row['chr_name'], row['FuseName']
        paño, fuse_type_name = row['Paño'], row['Type']
        
        ## Obtención del nombres del relé y del cub
        fuse_name = "-".join([paño, name, 'Fuse', 'Normal'])
        cub_name = "Paño "+ paño if bin_CGE else paño
        
        ## Busca Type del Fusibles en fuse_lib
        if fuse_lib.GetContents("*" + fuse_type_name + ".TypFuse"):
            fuse_type_obj = fuse_lib.GetContents("*" + fuse_type_name + ".TypFuse")[0]
        else:
            raise ValueError(
                f' El Type "{fuse_type_name}" no fue encontrado en la carpeta {fuse_lib.loc_name}.'
                f' No permite crear el fusible "{fuse_name}"'
                )
        
        ## Creación del Fusible
        cub_obj = GetObj_By_chrname(cub_name, 'StaCubic', chr_name, app)
        fuse_obj = GetOrCreate(fuse_name, 'RelFuse', cub_obj, app)
        fuse_obj.typ_id = fuse_type_obj
        fuse_obj.chr_name = chr_name
        print(f'✅✅ Fusible {fuse_name} creado correctamente✅✅')
    print("------------------ Finalizado ----------------\n\n")
    
    
def infotecnica_ajustar_LAT(df_LAT, df_CEN_LAT,
                            bin_largo, app, line_lib):
    print('-- Inicio de ajustes para LATs --')
    app.PrintPlain('-- Inicio de ajustes para LATs --')
    import mem_xlsx
    
    ## Obtención parámetros infotecnica to PWF
    dict_ = mem_xlsx.dict_Infotecnica_to_dfmem_LAT()
    df_CEN_raw = mem_xlsx.infotecnica_param(df_LAT, df_CEN_LAT, dict_)

    df = mem_xlsx.dfInfotecnicaLAT_to_dfmem(df_CEN_raw)
    
    dict_ = mem_xlsx.dict_reverse( mem_xlsx.dict_PWF_to_dfmem_LAT() )
    df = mem_xlsx.df_CambiarColumns_dictColumns(df, dict_)
    
    ATRIBUTOS = df.columns.tolist()

    for _, row in df.iterrows():
        lat_name, type_name = row['loc_name'], row['typ_id.loc_name']
        # Búsqueda de la línea
        lat_obj = app.GetCalcRelevantObjects('*'+ lat_name + '.ElmLne')[0]
        
        ## Obtención del Type
        #Se crea el type si no existe 
        if lat_obj.typ_id is None:
            new_type = line_lib.CreateObject("TypLne", type_name)  
            lat_obj.typ_id = new_type
        #En el caso que dentro de la librería ya exista el Type se modifica ese Type
        elif line_lib.GetContents('*' + type_name +'.TypLne'):
            new_type = line_lib.GetContents('*' + type_name +'.TypLne')[0]
            lat_obj.typ_id = new_type
        #Se crea el type si el Type no es tipo TypLne (Ej: TypTow)
        elif lat_obj.typ_id.GetClassName() != 'TypLne':
            new_type = line_lib.CreateObject("TypLne", type_name)
            # lat_obj.desc = [f'mem_{nameCEN}_{lat_obj.dline}']
            lat_obj.typ_id = new_type
        #Si tiene type fuera de la carpeta asignada -> se copia y se guarda con el nombre CEN en la carpeta asignada.
        elif lat_obj.typ_id.GetClassName() == 'TypLne' and lat_obj.typ_id.GetParent().loc_name != line_lib.loc_name:
            # lat_obj.desc = [f'mem_{nameCEN}_{lat_obj.dline}']
            new_type = line_lib.AddCopy(lat_obj.typ_id, type_name)
            lat_obj.typ_id = new_type
        else:
            raise ValueError(f'Revisar LAT type:"{lat_obj.loc_name}"')
        
        # Se ajustan todas las líneas como OverHeadline
        lat_obj.typ_id.cohl_ = 1
        
        ## Ajuste de parámetros
        # Si bin_largo == False -> No se actualiza largo LAT
        # Si bin_largo == True  -> Se actualiza largo LAT
        if not bin_largo:
            ATRIBUTOS.remove('dline')
        
        for attr in ATRIBUTOS:
            # No se Actualiza el nombre del objeto ni el Nombre del Type
            if attr not in ['loc_name','typ_id.loc_name']:
                ## Verificación de tipo de dato para evitar errores:
                flag_error = False
                if isinstance(getattr_chain(lat_obj, attr), str) :
                    if type(row[attr]) != str:
                        flag_error = True
                elif isinstance(getattr_chain(lat_obj, attr), (float, int)):
                    if not isinstance(row[attr], (float, int)):
                        flag_error = True
                
                if flag_error:
                    raise ValueError(f'Error al setear Atributos::\n'
                                     f'Objeto:{lat_name} \n'
                                     f'Atributo:{attr} \n'
                                     f'Valor:{row[attr]}')
                # Seteo de Atributos
                setAttr_chain(lat_obj, attr, row[attr])
                
                
        print(f'✅✅ LAT:"{lat_name}" ajustada correctamente ✅✅')
        app.PrintPlain(f'LAT:"{lat_name}" ajustada correctamente')
    print('------------------------')
    app.PrintPlain('------------------------')
    
def infotecnica_ajustar_TR2(df_TR2, df_CEN_TR2,
                            app, tr2_lib):
    import mem_xlsx
    print('-- Inicio de ajustes para TR2D --')
    app.PrintPlain('-- Inicio de ajustes para TR2D --')

    ## Obtención parámetros infotecnica to PWF
    dict_ = mem_xlsx.dict_Infotecnica_to_dfmem_TR2()
    df_CEN_raw = mem_xlsx.infotecnica_param(df_TR2, df_CEN_TR2, dict_)

    df = mem_xlsx.dfInfotecnicaTR2_to_dfmem(df_CEN_raw)

    dict_ = mem_xlsx.dict_reverse( mem_xlsx.dict_PWF_to_dfmem_TR2() )
    df = mem_xlsx.df_CambiarColumns_dictColumns(df, dict_)

    ATRIBUTOS = df.columns.tolist()
    for _, row in df.iterrows():
        tr2_name, type_name = row['loc_name'], row['typ_id.loc_name']
        
        tr2_obj = app.GetCalcRelevantObjects('*'+ tr2_name + '.ElmTr2')[0]
        
        ## Obtención del Type
        # Se reemplazan comas por puntos para no generar errores.
        type_name = type_name.replace(',','.')
        # Se crea el type si no existe
        if tr2_obj.typ_id is None:
            new_type = tr2_lib.CreateObject("TypTr2", type_name)
            tr2_obj.typ_id = new_type
        #En el caso que dentro de la librería ya exista el Type se modifica ese Type
        elif tr2_obj.typ_id.GetParent() == tr2_lib:
            new_type = tr2_obj.typ_id
        #Si tiene type se copia y se guarda con el nombre CEN en la carpeta lib.
        elif tr2_obj.typ_id.GetClassName() == 'TypTr2':
            new_type = tr2_lib.AddCopy(tr2_obj.typ_id, type_name)
            tr2_obj.typ_id = new_type
        else:
            raise ValueError(f'Revisar trafo Type: {tr2_obj.loc_name}')
        
        ## Ajuste de parámetros
        for attr in ATRIBUTOS:
            # No se Actualiza el nombre del objeto ni el Nombre del Type
            if attr not in ['loc_name','typ_id.loc_name',
                            're0tr_h', 'xe0tr_h', 're0tr_l', 'xe0tr_l']:
                
                ## Verificación de tipo de dato para evitar errores:
                flag_error = False
                if isinstance(getattr_chain(tr2_obj, attr), str) :
                    if type(row[attr]) != str:
                        flag_error = True
                elif isinstance(getattr_chain(tr2_obj, attr), (float, int)):
                    if not isinstance(row[attr], (float, int)):
                        flag_error = True
                
                if flag_error:
                    raise ValueError(f'Error al setear Atributos::\n'
                                     f'Objeto:{tr2_name} \n'
                                     f'Atributo:{attr} \n'
                                     f'Valor:{row[attr]}')
                    
                setAttr_chain(tr2_obj, attr, row[attr])
            
        rn_at, xn_at = row['re0tr_h'], row['xe0tr_h']
        rn_bt, xn_bt = row['re0tr_l'], row['xe0tr_l']
        
        ## Asignación Rn y Xn
        if ( (mem_xlsx.if_able_to_float(rn_at) and (rn_at != 0 and not(np.isnan(rn_at)))) or 
             (mem_xlsx.if_able_to_float(xn_at) and (xn_at != 0 and not(np.isnan(xn_at)))) ):
            tr2_obj.cneutcon = 0
            tr2_obj.cgnd_h = 0
            if xn_at != 0 and not isinstance(xn_at, str):
                tr2_obj.xe0tr_h = xn_at
            if rn_at != 0 and not isinstance(rn_at, str):  
                tr2_obj.re0tr_h = rn_at
        
        if ((mem_xlsx.if_able_to_float(rn_bt) and (rn_bt != 0 and not(np.isnan(rn_bt)))) or 
            (mem_xlsx.if_able_to_float(xn_bt) and (xn_bt != 0 and not(np.isnan(xn_bt)))) ):
            tr2_obj.cneutcon = 0
            tr2_obj.cgnd_l = 0
            if xn_bt != 0 and not isinstance(xn_bt, str):
                tr2_obj.xe0tr_l = xn_bt
            if rn_bt != 0 and not isinstance(rn_bt, str):
                tr2_obj.re0tr_l = rn_bt
                
        print(f'✅✅ Trafo2D: "{tr2_name}" ajustado correctamente ✅✅')
        app.PrintPlain(f'Trafo2D:"{tr2_name}" ajustado correctamente ')
    
    print('------------------------')
    app.PrintPlain('------------------------')

def infotecnica_ajustar_TR3(df_TR3, df_CEN_TR3,
                            app, tr3_lib):
    import mem_xlsx
    print('-- Inicio de ajustes para TR3D --')
    app.PrintPlain('-- Inicio de ajustes para TR3D --')

    ## Obtención parámetros infotecnica to PWF
    dict_ = mem_xlsx.dict_Infotecnica_to_dfmem_TR3()
    df_CEN_raw = mem_xlsx.infotecnica_param(df_TR3, df_CEN_TR3, dict_)

    df = mem_xlsx.dfInfotecnicaTR3_to_dfmem(df_CEN_raw)

    dict_ = mem_xlsx.dict_reverse( mem_xlsx.dict_PWF_to_dfmem_TR3() )
    df = mem_xlsx.df_CambiarColumns_dictColumns(df, dict_)

    ATRIBUTOS = df.columns.tolist()

    for _, row in df.iterrows():
        tr3_name, type_name = row['loc_name'], row['typ_id.loc_name']
        
        tr3_obj = app.GetCalcRelevantObjects('*'+ tr3_name + '.ElmTr3')[0]
        
        ##Se crea el type si no existe
        # Se reemplazan comas por puntos para no generar errores.
        type_name = type_name.replace(',','.')
        if tr3_obj.typ_id is None:
            new_type = tr3_lib.CreateObject("TypTr3", type_name)
            tr3_obj.typ_id = new_type
        #En el caso que dentro de la librería ya exista el Type se modifica ese Type
        elif tr3_obj.typ_id.GetParent() == tr3_lib:
            new_type = tr3_obj.typ_id
        #Si tiene type se copia y se guarda con el nombre CEN en la carpeta lib.
        elif tr3_obj.typ_id.GetClassName() == 'TypTr3':
            new_type = tr3_lib.AddCopy(tr3_obj.typ_id, type_name)
            tr3_obj.typ_id = new_type
        else:
            raise ValueError(f'Revisar trafo Type: {tr3_obj.loc_name}')
        
        ## Ajuste de parámetros
        for attr in ATRIBUTOS:
            # No se Actualiza el nombre del objeto ni el Nombre del Type
            if attr not in ['loc_name','typ_id.loc_name',
                            're0h', 'xe0h', 're0m', 'xe0m', 're0l', 'xe0l'
                            ]:
                ## Verificación de tipo de dato para evitar errores:
                flag_error = False
                if isinstance(getattr_chain(tr3_obj, attr), str) :
                    if type(row[attr]) != str:
                        flag_error = True
                elif isinstance(getattr_chain(tr3_obj, attr), (float, int)):
                    if not isinstance(row[attr], (float, int)):
                        flag_error = True
                
                if flag_error:
                    raise ValueError(f'Error al setear Atributos::\n'
                                     f'Objeto:{tr3_name} \n'
                                     f'Atributo:{attr} \n'
                                     f'Valor:{row[attr]}')
                   
                # Seteo de atributos
                setAttr_chain(tr3_obj, attr, row[attr])
        
        rn_AT, xn_AT = row['re0h'], row['xe0h']
        rn_MT, xn_MT = row['re0m'], row['xe0m']
        rn_BT, xn_BT = row['re0l'], row['xe0l']
        
        ## Asignación Rn y Xn 
        if (mem_xlsx.if_able_to_float(rn_AT) and rn_AT != 0) or (mem_xlsx.if_able_to_float(xn_AT) and xn_AT != 0):
            tr3_obj.cneutcon = 0
            tr3_obj.cgnd_h = 0
            if xn_AT != 0:
                tr3_obj.xe0h = xn_AT
            if rn_AT != 0:  
                tr3_obj.re0h = rn_AT
        
        if (mem_xlsx.if_able_to_float(rn_MT) and rn_MT != 0) or (mem_xlsx.if_able_to_float(xn_MT) and xn_MT != 0):
            tr3_obj.cneutcon = 0
            tr3_obj.cgnd_m = 0
            if xn_MT != 0:
                tr3_obj.xe0m = xn_MT
            if rn_MT != 0:  
                tr3_obj.re0m = rn_MT
        
        if (mem_xlsx.if_able_to_float(rn_BT) and rn_BT != 0) or (mem_xlsx.if_able_to_float(xn_BT) and xn_BT != 0):
            tr3_obj.cneutcon = 0
            tr3_obj.cgnd_l = 0
            if xn_BT != 0:
                tr3_obj.xe0l = xn_BT
            if rn_BT != 0:  
                tr3_obj.re0l = rn_BT
                
        print(f'✅✅ Trafo3D: "{tr3_name}" ajustado correctamente ✅✅')
        app.PrintPlain(f'Trafo3D:"{tr3_name}" ajustado correctamente ')
    print('------------------------')
    app.PrintPlain('------------------------')

def ParametrosLAT_to_df(df_LAT, app):
    import mem_xlsx
    ## Columnas
    ATRIBUTOS = list(mem_xlsx.dict_PWF_to_dfmem_LAT().keys())
    
    ## Contrucción de DATA
    n = len(df_LAT)    
    ncol = len(ATRIBUTOS)
    DATA = np.empty((n, ncol), dtype = object)
    ## Escritura de la DATA
    for i, row in df_LAT.iterrows():
        lat_name = row['Nombre Digsilent']
        ## Ingreso DATA PWF
        lat_obj = app.GetCalcRelevantObjects(lat_name + '.ElmLne')[0]
        if lat_obj.typ_id.GetClassName() == 'TypLne':
            DATA_PWF = [getattr_chain(lat_obj, attr) for attr in (ATRIBUTOS)]
        else:
            clase = lat_obj.GetClassName()
            DATA_PWF = [ attr if 'loc_name' in attr else clase for attr in ATRIBUTOS]
        # Escritura a Matriz DATA
        DATA[i,:] = DATA_PWF
            
    df = pd.DataFrame(DATA, columns = ATRIBUTOS)
    return df

def ParametrosTR2_to_df(df_TR2, app):
    import mem_xlsx
    ATRIBUTOS = list(mem_xlsx.dict_PWF_to_dfmem_TR2().keys())
    
    n = len(df_TR2)
    ncol = len(ATRIBUTOS)
    DATA = np.empty((n, ncol), dtype = object)
    for i, row in df_TR2.iterrows():
        tr_name = row['Nombre Digsilent']
        ## Ingreso DATA PWF
        tr_obj = app.GetCalcRelevantObjects(tr_name + '.ElmTr2')[0]
        DATA_PWF = [getattr_chain(tr_obj, attr) for attr in (ATRIBUTOS)]
        # Escritura a Matriz DATA
        DATA[i,:] = DATA_PWF
        
    df = pd.DataFrame(DATA, columns = ATRIBUTOS)
    return df

def ParametrosTR3_to_df(df_TR3, app):
    import mem_xlsx
    ATRIBUTOS = list(mem_xlsx.dict_PWF_to_dfmem_TR3().keys())
    
    n = len(df_TR3)
    ncol = len(ATRIBUTOS)
    DATA = np.empty((n, ncol), dtype = object)
    for i, row in df_TR3.iterrows():
        tr_name = row['Nombre Digsilent']
        ## Ingreso DATA PWF
        tr_obj = app.GetCalcRelevantObjects(tr_name + '.ElmTr3')[0]
        DATA_PWF = [getattr_chain(tr_obj, attr) for attr in (ATRIBUTOS)]
        # Escritura a Matriz DATA
        DATA[i,:] = DATA_PWF
        
    df = pd.DataFrame(DATA, columns = ATRIBUTOS)
    return df

def Print(text, app):
    app.PrintPlain(str(text))
    print(text)

def recap_xls_to_Vascoxls(filepath_DATA,filepath_output):
    import mem_xlsx
    
    DATA = pd.read_excel(filepath_DATA, sheet_name='sobrecorrientes')
    DATA_CT = pd.read_excel(filepath_DATA, sheet_name='CT')
    PAÑOS = DATA['Paño'].dropna().unique().tolist()

    # dict_funcion hace que escriba el primer elemento del dicc y tome como referencia la fila del segundo.
    dict_funcion = {"51P":["Sobrecorriente de Fase","Elemento de tiempo inverso (51P)"],
                    "50P":["Sobrecorriente de Fase","Elemento de tiempo definido (50P)"],
                    "51N":["Sobrecorriente Residual","Elemento de tiempo inverso (51N)"],
                    "50N":["Sobrecorriente Residual","Elemento de tiempo definido (50N)"],
                    "51G":["Sobrecorriente Residual","Elemento de tiempo inverso (51G)"],
                    "50G":["Sobrecorriente Residual","Elemento de tiempo definido (50G)"],
                    "SEF":["SEF","SEF"],
                    "Reconexión":["Reconexión","Reconexión"]}

    #Creación de Excel
    wb = Workbook()
    wb.remove(wb["Sheet"]) 

    # Offset para colocar info
    col_offset = 4
    row_offset = 1

    for paño in PAÑOS:
        DATA_paño = DATA[ DATA["Paño"] == paño]
        RELES = DATA_paño['Relé'].dropna().unique().tolist()
        GRUPOS = DATA_paño['Grupo'].dropna().unique().tolist()
        
        # Determinación N°columnas
        ncol = 0
        for rele in RELES:
            ncol += len(DATA_paño[DATA_paño["Relé"] == rele]['Grupo'].dropna().unique().tolist())
            
        # Título de la Tabla
        if len(DATA_paño['Zona'].dropna().unique().tolist()) == 1:
            TITULO = DATA_paño['Zona'].dropna().unique().tolist()[0]
            if "Alimentador" in TITULO:
                TITULO = TITULO + " " + paño
        else:
            raise ValueError(f'Existe más de una zona para el paño {paño}')

        # Se escribe la primera columna
        col1_text = [TITULO,'PARÁMETRO','Relé','TTCC','Sobrecorriente de Fase','Elemento de tiempo inverso (51P)','Pickup','Curva','Time Dial','Sumador','Dirección','Elemento de tiempo definido (50P)','Pickup','Sumador','Dirección','Sobrecorriente Residual','Elemento de tiempo inverso (51N)','Pickup','Curva','Time Dial','Sumador','Dirección','Elemento de tiempo definido (50N)','Pickup','Sumador','Dirección','Elemento de tiempo inverso (51G)','Pickup','Curva','Time Dial','Sumador','Dirección','Elemento de tiempo definido (50G)','Pickup','Sumador','Dirección','SEF','Pickup','Sumador','Dirección','Reconexión','Nº Reconexiones','Tiempo reconexión','Tiempo de reinicio']
        df = pd.DataFrame(col1_text)
        
        # Se escriben los ajustes
        for rele in RELES:
            for grupo in GRUPOS:
                AJUSTES = DATA_paño[ (DATA_paño['Relé'] == rele) & (DATA_paño['Grupo'] == grupo)]
                # Se crea una columna vacía y se rellenan los datos
                columna_data = np.zeros(len(col1_text), dtype = 'object')
                columna_data[columna_data == 0] = "-"
                columna_data[col1_text.index(TITULO)] = TITULO
                if "Nor" in grupo:
                    text_group = "(Grupo Normal)"
                elif "Alt" in grupo:
                    text_group = "(Grupo Alternativo)"
                columna_data[col1_text.index('PARÁMETRO')] = paño+ ' ' + text_group
                columna_data[col1_text.index('Relé')] = rele
                
                # Se busca y escribe la info del TC asociado al relé
                if len(AJUSTES["CT"].dropna().unique().tolist()) == 1:
                    name_ct = AJUSTES["CT"].dropna().unique().tolist()[0]
                    filtro = (DATA_CT["Nombre"] == name_ct)
                    iprim, isec = DATA_CT.loc[filtro, "A primario"].iloc[0], DATA_CT.loc[filtro, "A Secundario"].iloc[0] 
                    columna_data[col1_text.index('TTCC')] = str(int(iprim)) +"/" +  str(int(isec)) +" A"
                    
                # Se escriben los ajustes del relé
                for func in AJUSTES['Función'].dropna().unique().tolist():
                    PARAMETROS = AJUSTES[AJUSTES['Función'] == func]
                    # print(f" {rele} {func}")
                    columna_data[col1_text.index(dict_funcion[func][0])] = dict_funcion[func][0]
                    columna_data[col1_text.index(dict_funcion[func][1])] = dict_funcion[func][1]
                    index = col1_text.index(dict_funcion[func][1])
                    if "51" in func:
                        aux = 1
                        #Se escribe el pickup aparte
                        columna_data[ index + aux ] = PARAMETROS["Pickup [Asec]"].values.tolist()[0] * iprim/isec
                        #Se escribe el resto de ajustes
                        for parametro in PARAMETROS[["Curva", "Dial", "Sumador [s]"]].values.tolist()[0] + ["Adireccional"]:
                            aux += 1
                            columna_data[ index + aux ] = parametro
                    elif "50" in func or "SEF" in func:
                        aux = 1
                        #Se escribe el pickup aparte
                        columna_data[ index + aux ] = PARAMETROS["Pickup [Asec]"].values.tolist()[0] * iprim/isec
                        #Se escribe el resto de ajustes
                        for parametro in PARAMETROS[["Sumador [s]"]].values.tolist()[0] + ["Adireccional"]:
                            aux += 1
                            columna_data[ index + aux ] = parametro
                    elif "Reconexión" in func:
                        aux = 0
                        for parametro in PARAMETROS[["NºReconexión", "Tiempo reconexión","Tiempo de reinicio"]].values.tolist()[0]:
                            aux += 1
                            columna_data[ index + aux] = parametro
                
                df[f"{rele}{grupo}"] = columna_data
                
        ### Creación del openpyxl
        ws = wb.create_sheet(title= "Paño " + paño)
        for col in range(1 , df.shape[1]+1):
            for row in range(1, df.shape[0]+1):
                if df.iloc[row-1,col-1] != "-":
                    ws.cell(row = row + row_offset, column = col + col_offset, value = df.iloc[row-1,col-1])   
        
        # Eliminar filas sin Data                  
        mem_xlsx.df_eliminar_filasnull(ws,2 + col_offset , ws.max_column, 1)


        # Formato de forma al openpyxl
        fondo_verde = PatternFill(patternType='solid', fgColor='00339966')
        texto_blanco = '00FFFFFF'

        borde_grueso = Border(
            left=Side(style="medium"),
            right=Side(style="medium"),
            top=Side(style="medium"),
            bottom=Side(style="medium") )
        
        for row in range(1 + row_offset,ws.max_row+1):     
            for col in range(ws.max_column, col_offset,-1):
                ws.cell( row = row, column = col).border = borde_grueso
                ws.cell( row = row, column = col).font = Font(name="Arial", size=10)
                
                #Formato de corriente Pickup. Referido a Aprim
                if ws.cell( row = row, column = 1 + col_offset).value == "Pickup" and ws.cell( row = row, column = col).value is not None and col != (1 + col_offset):
                    if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                        valor_celda = int(ws.cell( row = row, column = col).value)
                    else:
                        valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                    ws.cell( row = row, column = col, value= str(valor_celda).replace(".",",") + " A.prim" )
                #Asigna la unidadad [s] a los ajustes.
                elif ws.cell( row = row, column = 1 + col_offset).value in ["Sumador","Nº Reconexiones","Tiempo reconexión","Tiempo de reinicio"] and ws.cell( row = row, column = col).value is not None and col != (1 + col_offset):
                    if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                        valor_celda = int(ws.cell( row = row, column = col).value)
                    else:
                        valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        
                    if ws.cell( row = row, column = col_offset+1).value != "Nº Reconexiones":
                        ws.cell( row = row, column = col, value= str(valor_celda).replace(".",",") + " s")
                        
                #Fondo y color de texto a la Fila "PARÁMETROS"
                elif ws.cell( row = row, column = 1 + col_offset).value == "PARÁMETRO":
                    ws.cell( row = row, column = col).fill = fondo_verde
                    ws.cell( row = row, column = col).font = Font( color = texto_blanco)
                              
                if col == 1 + col_offset:    
                    ws.cell( row = row, column = col).alignment = Alignment(horizontal = "left", vertical = 'center')
                    # Resaltado y fondo a Filas de Sobrecorriente, Reconexión y SEF
                    if "Sobrecorriente" in ws.cell( row = row, column = col).value or "Reconexión" in ws.cell( row = row, column = col).value or "SEF" in ws.cell( row = row, column = col).value:
                        ws.cell( row = row, column = col).font = Font( bold = True )
                        ws.cell( row = row, column = col).alignment = Alignment(horizontal='center', vertical = 'center')
                        ws.merge_cells(start_column = 1 + col_offset, end_column = ws.max_column, start_row = row, end_row = row)
                    # Merge cells a los valores "Elemento de tiempo..." 
                    elif ws.cell( row = row, column = col).value in [v[1] for v in dict_funcion.values() if isinstance(v, list) and len(v) == 2] or ws.cell( row = row, column = col).value in [v[0] for v in dict_funcion.values() if isinstance(v, list) and len(v) == 1]:
                        ws.cell( row = row, column = col).alignment = Alignment(horizontal='center', vertical = 'center')
                        ws.merge_cells(start_column = 1 + col_offset, end_column = ws.max_column, start_row = row, end_row = row)
                    # Formato al título de la Tabla
                    elif ws.cell( row = row, column = 1 + col_offset).value == TITULO:
                        ws.cell( row = row, column = col).fill = fondo_verde
                        ws.cell( row = row, column = col).font = Font( color = texto_blanco)
                        ws.cell( row = row, column = col).alignment = Alignment(horizontal='center', vertical = 'center')
                        ws.merge_cells(start_column = 1 + col_offset, end_column = ws.max_column, start_row = row, end_row = row)                
                else:
                    ws.cell( row = row, column = col).alignment = Alignment(horizontal = "center", vertical = 'center')
        
        ## Rellenar celdas vacías en el caso de existir más de 2 relés en la tabla.
        for row in range(1 + row_offset,ws.max_row+1):     
            for col in range(ws.max_column, col_offset,-1):
                celda = f"{get_column_letter(col)}{row}"
                if not any([celda in merged_range for merged_range in ws.merged_cells.ranges]):
                    if ws.cell( row = row , column = col).value ==  None:
                        ws.cell( row = row , column = col, value = '-')
        
        ####################### DISTANCIA ########################
        
        
        DATA_dist = pd.read_excel(filepath_DATA, sheet_name='distancia', header = None)
        DATA_dist = DATA_dist.T
        DATA_dist.columns = DATA_dist.iloc[0]   # La primera fila ahora es el encabezado
        DATA_dist = DATA_dist[1:]
        
        DATA_CT = pd.read_excel(filepath_DATA, sheet_name='CT')
        DATA_TP = pd.read_excel(filepath_DATA, sheet_name='TP')
        
        for data in DATA_dist[DATA_dist['Paño'] == paño].values.tolist():
            TITULO = data[2]
            name, paño, name_ct, name_tp, func, group, typ, e32 = data[3:11]
            z0mag, z0ang, z1mag, z1ang = data[11:15]
            znp = data[15:19]
            pp50n = data[19:23]
            znmg = data[23:27]
            xgn = data[27:31]
            rgn = data[31:35]
            tang = data[35]
            l50n = data[36:40]
            gz50n = data[40:44]
            k0m1 = data[44]
            k0a1 = data[45]
            k0m = data[46]
            k0a = data[47]
            znpd = data[48:52]
            zngd = data[52:]
            
            filtro = (DATA_CT["Nombre"] == name_ct)
            iprim, isec = DATA_CT.loc[filtro, "A primario"].iloc[0], DATA_CT.loc[filtro, "A Secundario"].iloc[0] 
            data_CT = str(int(iprim)) +"/" +  str(int(isec)) +" A"
            
            filtro = (DATA_TP["Nombre"] == name_tp)
            vprim, vsec = DATA_TP.loc[filtro, "V primario"].iloc[0], DATA_TP.loc[filtro, "V Secundario"].iloc[0] 
            data_TP = str(int(vprim)) +"/" +  str(int(vsec)) +" V"
            
            data_z1 = f"Z1mag= {z1mag} ohm sec \t- \t Z1ang= {z1ang} deg"
            data_z0 = f"Z0mag= {z0mag} ohm sec \t- \t Z0ang= {z0ang} deg"
            data_tang = f'TANG= {tang} deg'
            
            df = pd.DataFrame()
            for i in range(4):
                if i == 0:
                    k0m_aux = k0m1
                    k0a_aux = k0a1
                else:
                    k0m_aux= k0m
                    k0a_aux = k0a
                
                # Se escribe en tabla cuando están todos los datos para el mho fase o mho residual o mho quad.
                if all([ a != '-' for a in [znp[i], pp50n[i], znpd[i]]]) or all([a != '-' for a in [znmg[i]]]) or all([ a != '-' for a in [xgn[i], rgn[i], l50n[i], gz50n[i], zngd[i]]]):
                    
                    if isinstance(pp50n[i],(int,float)):
                        pp50n_prim = pp50n[i] * iprim/isec
                    else:
                        pp50n_prim = '-'
                    if isinstance(gz50n[i],(int,float)):
                        gz50n_prim = gz50n[i]* iprim/isec
                    else:
                        gz50n_prim = '-'
                    if isinstance(l50n[i], (int,float)):
                        l50n_prim = l50n[i] * iprim/isec
                    else:
                        l50n_prim = '-'
                    
                    columna_data = [ TITULO, "Zona "+ str(i+1), f'TTCC: {data_CT} \t- \t TTPP: {data_TP}', data_z1, data_z0, data_tang,
                                    'Distancia de Fase: Tipo Mho', znp[i], pp50n_prim, znpd[i],
                                    'Distancia Residual: Tipo Mho', znmg[i],
                                    'Distancia Residual: Tipo Quad', xgn[i], rgn[i], l50n_prim, gz50n_prim, k0m_aux, k0a_aux, zngd[i]]
                    df[str(i)] = columna_data
            
            df.index =[TITULO,'Zona','TTCC','z1','z0','tang','Distancia de fase: Tipo Mho','ZnP','50PPn','ZnPD','Distancia residual: Tipo Mho','ZnMG','Distancia Residual: Tipo Quad','XGn','RGn','50Ln','50GZn','k0m1','k0a1','ZnGD']
           
            ## Creación del xlsx
            col_offset_dist = 4
            row_offset_dist = ws.max_row + 2 
            for col in range(1 , df.shape[1]+1):
                for row in range(1, df.shape[0]+1):
                    if df.iloc[row-1,col-1] != "-":
                        ws.cell(row = row + row_offset_dist, column = col + col_offset_dist, value = df.iloc[row-1,col-1])   
            
            ## Formato de forma al openpyxl
            fondo_verde = PatternFill(patternType='solid', fgColor='00339966')
            texto_blanco = '00FFFFFF'

            borde_grueso = Border(
                left=Side(style="medium"),
                right=Side(style="medium"),
                top=Side(style="medium"),
                bottom=Side(style="medium") )
            
            for col in range(col_offset_dist + df.shape[1], col_offset_dist,-1):
                col_aux = col-col_offset_dist

                for row in range(1 + row_offset_dist,ws.max_row+1):  
                    row_aux = row-row_offset_dist
                    ws.cell( row = row, column = col).border = borde_grueso
                    ws.cell( row = row, column = col).font = Font(name="Arial", size=10)
                    ws.cell( row = row, column = col).alignment = Alignment(horizontal = "center", vertical = 'center')
                    
                    if row_aux <= 6 and all(df.iloc[row_aux-1:row_aux].nunique(axis=1) == 1) or ( isinstance(ws.cell( row = row, column = col).value,str) and 'Distancia ' in ws.cell( row = row, column = col).value):
                        if df.index[row_aux-1] == TITULO:
                           ws.cell( row = row, column = col).fill = fondo_verde
                           ws.cell( row = row, column = col).font = Font( color = texto_blanco)
                        elif isinstance(ws.cell( row = row, column = col).value, str) and 'Distancia' in ws.cell( row = row, column = col).value:
                            ws.cell( row = row, column = col).font = Font( bold = True )
                            
                        ws.cell( row = row, column = col).alignment = Alignment(horizontal='center', vertical = 'center')
                        ws.merge_cells(start_column = 1 + col_offset_dist, end_column = col_offset_dist + df.shape[1], start_row = row, end_row = row)
                    
                    if  'Zona' in df.index[row_aux-1]:
                        ws.cell( row = row, column = col).fill = fondo_verde
                        ws.cell( row = row, column = col).font = Font( color = texto_blanco)
                    
                    ### Escritura mho-fase:
                    if df.index[row_aux-1] in ['ZnP'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if ws.cell( row = row, column = col).value and mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        ws.cell( row = row, column = col, value = df.index[row_aux-1].replace('n', str(col_aux))+ ': ' + str(valor_celda) + ' ohm sec')
                    elif df.index[row_aux-1] in ['50PPn'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        ws.cell( row = row, column = col, value = df.index[row_aux-1].replace('n',str(col_aux))+ ': ' + str(valor_celda) + ' A prim')
                    elif df.index[row_aux-1] in ['ZnPD'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        ws.cell( row = row, column = col, value = df.index[row_aux-1].replace('n',str(col_aux))+ ': ' + str(valor_celda) + ' cyc')
                    
                    ### Escritura mho-residual
                    if df.index[row_aux-1] in ['ZnMG'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if ws.cell( row = row, column = col).value and mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        ws.cell( row = row, column = col, value = df.index[row_aux-1].replace('n', str(col_aux))+ ': ' + str(valor_celda) + ' ohm sec')
                    ### Escritura Quad:
                    if df.index[row_aux-1] in ['XGn','RGn'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if ws.cell( row = row, column = col).value and mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        ws.cell( row = row, column = col, value = df.index[row_aux-1].replace('n', str(col_aux))+ ': ' + str(valor_celda) + ' ohm sec')  
                    elif df.index[row_aux-1] in ['50Ln','50GZn'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        ws.cell( row = row, column = col, value = df.index[row_aux-1].replace('n',str(col_aux))+ ': ' + str(valor_celda) + ' A prim') 
                    elif df.index[row_aux-1] in ['k0a1'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        if col_aux == 1:
                            prefijo = df.index[row_aux-1]
                        else:
                            prefijo = df.index[row_aux-1][:-1]
                        ws.cell( row = row, column = col, value = prefijo + ': ' + str(valor_celda) + ' deg')
                    elif df.index[row_aux-1] in ['k0m1'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        if col_aux == 1:
                            prefijo = df.index[row_aux-1]
                        else:
                            prefijo = df.index[row_aux-1][:-1]
                        ws.cell( row = row, column = col, value = prefijo + ': ' + str(valor_celda) + ' deg')
                    elif df.index[row_aux-1] in ['ZnGD'] and isinstance(ws.cell( row = row, column = col).value, (int,float)):
                        if mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value) == 0:
                            valor_celda = int(ws.cell( row = row, column = col).value)
                        else:
                            valor_celda = round(ws.cell( row = row, column = col).value, mem_xlsx.contar_decimales(ws.cell( row = row, column = col).value))
                        ws.cell( row = row, column = col, value = df.index[row_aux-1].replace('n',str(col_aux))+ ': ' + str(valor_celda) + ' cyc')   
                        
            ## Rellenar celdas vacías en el caso de existir más de 2 relés en la tabla.
            for row in range(1 + row_offset_dist,ws.max_row+1):     
                for col in range(col_offset_dist + df.shape[1], col_offset_dist,-1):
                    celda = f"{get_column_letter(col)}{row}"
                    if not any([celda in merged_range for merged_range in ws.merged_cells.ranges]):
                        if ws.cell( row = row , column = col).value ==  None:
                            ws.cell( row = row , column = col, value = '-')  
                            
    wb.save(filepath_output)  
    print(f'Excel de ajustes correctamaente exportado en {filepath_output}') 

def rele_ajustar_CTyTP(rele_obj, rele_type_name, meas_obj, str_CToTP ,app,
                       dev = 'primario' ):
    """
    str_CToTP debe ser "CT" o "TP"
    """
    dict_devanado ={
        'primario' : 0,
        'secundario' : 1,
        'terciario' : 2,
        }
    
    ## Se genera una alerta en caso que el type no tenga definida
    ## la posición de los CT/TP
    if (None, None) == rele_posCTyTP(rele_type_name):
        Print((
            f' > No se setean los CTs/TPs del relé: {rele_obj.loc_name} - Type: '
            f'{rele_type_name}, dado que no está definida la posición en la función '
            f'"rele_postCTyTP".')
            , app
            )
    ## Si el Type está definido se setean los CT/TP
    else:
        if str_CToTP == 'CT':
            Indexs_CT, _ = rele_posCTyTP(rele_type_name)
            matriz = rele_obj.pdiselm
            Indexs_CT_winding = Indexs_CT[dict_devanado[dev]]
            for index in Indexs_CT_winding: 
                matriz[index] = meas_obj
            rele_obj.pdiselm = matriz
        
        elif str_CToTP == 'TP':
            _, Indexs_TP = rele_posCTyTP(rele_type_name)
            matriz = rele_obj.pdiselm
            for index in Indexs_TP:
                matriz[index] = meas_obj
            rele_obj.pdiselm = matriz

def rele_ajustar_distancia(df_DISTANCIA,app):   
    import Types_reles
    importlib.reload(Types_reles)
    
    for _, row in df_DISTANCIA.iterrows():
        chr_name = row['chr_name']
        rele_name = row['Nombre Digsilent']
        typ = row['Type'] 
        # func = row['Función'] 
        
        ## Valor de chr_name por defecto
        if pd.isna(chr_name): 
            chr_name = ''
            
        ## Obtención del nombres del relé 
        rele_obj = GetObj_By_chrname(rele_name, 'ElmRelay', chr_name, app)
        
        check = 0
        if typ in ['SEL 311C-1A','SEL 311C-5A']:
            check = Types_reles.ajustar_SEL311C_distancia(rele_obj, row, app)
        
        if check == True:
            print(f'✅✅ Relé {rele_name} ajustado correctamente ✅✅')
        else:
            print(f'❌❌ Relé {rele_name} No fue ajustado correctamente ❌❌')
    print("------------------ Finalizado ----------------\n\n")

    
def rele_ajustar_sobrecorriente(df_SOBRECORRIENTES,app):
    print("--------------- Ajuste de Relés Sobrecorriente-------------")
    import Types_reles
    importlib.reload(Types_reles)
    
    dict_direccion = {
        'None' : 0,
        'Forward' : 1,
        'Reverse' : 2,
        }
    
    for _, row in df_SOBRECORRIENTES.iterrows():
        chr_name = row['chr_name']
        rele_name = row['Nombre Digsilent']
        typ, func = row['Type'], row['Función']
        pickup, curva, dial = row['Pickup [Asec]'], row['Curva'], row['Dial']
        time_sum, direccion = row['Sumador [s]'], row['Dirección']
        
        ## 79 únicamente para Exporación de Tablas
        if func == 'Reconexión':
            continue
        
        ## Valor de chr_name por defecto
        if pd.isna(chr_name): 
            chr_name = ''
        
        ## Obtención del nombres del relé 
        rele_obj = GetObj_By_chrname(rele_name, 'ElmRelay', chr_name, app)
        
        ## Obtención de la Dirección
        dir_pwf = dict_direccion[direccion]
        
        # Ajuste de relés sobrecorriente#
        check = 0
        if typ in ["SEL 351-5A-300V", "SEL 351-1A-150V", "SEL 351-1A-300V", "SEL 351-5A-150V", "SEL 351-5A-300V"]:
            check = Types_reles.ajustar_SEL351(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ["SEL 351R-1A"]:
            check = Types_reles.ajustar_SEL351R(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)

        elif typ in ["Form 6"]:
            check = Types_reles.ajustar_Form6(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
            
        elif typ in ["Form 5"]:
            check = Types_reles.ajustar_Form5(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)

        elif typ in ["Form 4C"]:
            check = Types_reles.ajustar_Form4C(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
            
        elif typ in ["SEL 751-5A","SEL 751-1A"]:
            check = Types_reles.ajustar_SEL751(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ["SEL 311C-1A","SEL 311C-5A"]:
            check = Types_reles.ajustar_SEL311C(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ["SEL 387-1A","SEL 387-5A"]:
            check = Types_reles.ajustar_SEL387(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['REF 615']:
            check = Types_reles.ajustar_REF615(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['UR F60']:
            check = Types_reles.ajustar_GEF60(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
            check = 0
        
        elif typ in ['UR D60']:
            check = Types_reles.ajustar_GED60(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['SEL 551-5A', 'SEL 551-1A']:
            check = Types_reles.ajustar_SEL551(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['P43x 5A', 'P43x 1A']:
            check = Types_reles.ajustar_P43x(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['7SA513 1A', '7SA513 5A']:
            check = Types_reles.ajustar_7SA513(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['7SJ62_1-1A', '7SJ62_1-5A', '7SJ62_5-1A', '7SJ62_5-5A']:
            check = Types_reles.ajustar_7SJ62_2018(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['7SJ62 5A 5A', '7SJ62 5A 1A', '7SJ62 1A 1A']:
            check = Types_reles.ajustar_7SJ62_2022(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['F50_F51 Phase overcurrent',]:
            check = Types_reles.ajustar_Generic50P51P(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['F50N_F51N Neutral overcurrent',]:
            check = Types_reles.ajustar_Generic50N51N(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        ### PROBAR CORRECTO FUNCIONAMIENTO
        elif typ in ['7SJ512 1A', '7SJ512 5A',]:
            check = Types_reles.ajustar_7SJ512(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['7UT512',]:
            check = Types_reles.ajustar_7UT512(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['7UT6xx 5A', '7UT6xx 1A',]:
            check = Types_reles.ajustar_UT6xx(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['7SJ63 1A 1A', '7SJ63 5A 1A', '7SJ63 5A 5A']:
            check = Types_reles.ajustar_7SJ63(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['F650']:
            check = Types_reles.ajustar_F650(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        elif typ in ['7SD610 1A', '7SD610 5A']:
            check = Types_reles.ajustar_7SD610(rele_obj, func, pickup, curva, dial, time_sum, dir_pwf, app)
        
        
        if check == True:
            print(f'✅✅ Relé {rele_name} ajustado correctamente ✅✅')
        else:
            print(f'❌❌ Relé {rele_name} No fue ajustado correctamente ❌❌')


def rele_crear(df_RELES, rele_lib, app, 
               bin_CGE = False, bin_diferencial = False):
    print("--------------- Creación de Relés -------------")
    ## Lectura de cada fila
    for _, row in df_RELES.iterrows():
        chr_name, paño = row['chr_name'], row['Paño']
        rele_name, CT_name = row['Nombre Digsilent'], row['CT']
        rele_type_name, func = row['Type'], row['Función'] 
        
        ## 79 únicamente para Exporación de Tablas
        if func == 'Reconexión':
            continue
        
        ## Valor de chr_name por defecto
        if pd.isna(chr_name): 
            chr_name = ''
            
        ## Obtención del nombres del cub
        cub_name = "Paño "+ paño if bin_CGE else paño
        
        ## Busca Type de Relé en Lib Vasco
        if rele_lib.GetContents("*" + rele_type_name + ".TypRelay"):
            rele_type = rele_lib.GetContents("*" + rele_type_name + ".TypRelay")[0]
        else:
            raise ValueError(
                f' El Type "{rele_type_name}" no fue encontrado en la carpeta {rele_lib.loc_name}.'
                f' No permite crear el relé "{rele_name}"'
                )
        
        ## Creación del Relé
        cub_obj = GetObj_By_chrname(cub_name, 'StaCubic', chr_name, app)
        rele_obj = GetOrCreate(rele_name, 'ElmRelay', cub_obj, app)
        rele_obj.chr_name = chr_name
        
        ## Asignación del Type
        """
        No se modifica setea el type del relé cuando:
            -el relé ya tiene type,
            -el type no tiene el mismo nombre que lo ingresado en excel.
            -el type tiene el mismo chr_name que el type ingresado en excel.
        De esta manera se pueden ingresar types particulares modificados 
        a partir del original.
        """
        bool_ = (bool(rele_obj.typ_id) and
                 rele_obj.typ_id.loc_name != rele_type_name and
                 rele_obj.typ_id.chr_name == rele_type.chr_name)
        
        if bool_:
            print(f'No se modifica el type del relé: {rele_name}, dado que se', 
                  f'encuentra un type modificado: "{rele_obj.typ_id.loc_name}"')
        else:
            rele_obj.typ_id = rele_type
        
        ## Asociación del CT al relé
        """
        Se asume que el chr_name del relé es el mismo que el del CT.
        """
        CT_obj = GetObj_By_chrname(CT_name, 'StaCt', chr_name, app)
        rele_ajustar_CTyTP(rele_obj, rele_type_name, CT_obj, 'CT', app)
        
        ## Seteo del CT del W2 para diferenciales
        if bin_diferencial:
            CTW2_name = row['CT W2']
            CTW2_obj = GetObj_By_chrname(CTW2_name, 'StaCt', chr_name, app)
            rele_ajustar_CTyTP(rele_obj, rele_type_name, CTW2_obj, 'CT', app,
                               dev='secundario')
            
        ## Asociación del TP al relé
        """
        Se asume que el chr_name del relé es el mismo que el del TP.
        """
        if 'TP' in row.index:
            TP_name = row['TP']
            TP_obj = GetObj_By_chrname(TP_name, 'StaVt', chr_name, app)
            rele_ajustar_CTyTP(rele_obj, rele_type_name, TP_obj, 'TP', app)        
        print(f'✅✅ Relé {rele_name} creado correctamente✅✅')
    print("------------------ Finalizado ----------------\n\n")

def rele_GetDictCTsUnom(rele, app):
    SLOTS = rele.pdiselm
    CTs = []
    for slot in SLOTS:
        if slot and slot.GetClassName() == 'StaCt' and slot not in CTs:
            CTs.append(slot)

    dict_ = {}
    for ct in CTs:
        dict_[ct] = ct.cn_bus.GetUnom()
        
    dict_ = dict(sorted(dict_.items(), key=lambda x: x[1], reverse=True))
    return dict_


def rele_posCTyTP(typ):
    """
    key: Nombre del Type del relé
    Value: Lista con las posiciones del CT para cada devanado
    """
    posCT = {
        'Form 4C' : [ [0] ],
        'Form 5' : [ [0] ],
        'Form 6' : [ [0,2] ],
        'P43x 5A': [ [0,2] ],
        'REF 615' : [ [0,1] ],
        'SEL 311C-1A' : [ [0] ],
        'SEL 311C-5A' : [ [0] ],
        'SEL 351-1A-150V' : [ [0,1] ],
        'SEL 351-1A-300V' : [ [1] ],
        'SEL 351-5A-150V' : [ [1] ],
        'SEL 351-5A-300V' : [ [1] ],
        'SEL 351R-1A' : [ [0,1] ],
        'SEL 387-1A' : [ [0,1], [2,3], ],
        'SEL 387-5A' : [ [0,1], [2,3], ],
        'SEL 751-1A' : [ [0,1] ],
        'SEL 751-5A' : [ [0,1] ],
        'UR D60' : [ [0,2,3] ],
        'UR F60' : [ [0,2,4,5] ],
        'SEL 551-1A' : [ [0,1] ],
        'SEL 551-5A' : [ [0,1] ],
        'F50_F51 Phase overcurrent' : [ [0] ],
        'F50N_F51N Neutral overcurrent' : [ [0] ],
        '7SA513 1A' : [ [0, 2] ],
        '7SA513 5A' : [ [0, 2] ],
        '7SJ62 1A 1A' : [ [0,1] ],
        '7SJ62 1A 5A' : [ [0,1] ],
        '7SJ62 5A 5A' : [ [0,1] ],
        '7SJ62_1-1A' : [ [0,1] ],
        '7SJ62_1-5A' : [ [0,1] ],
        '7SJ62_5-1A' : [ [0,1] ],
        '7SJ62_5-5A' : [ [0,1] ],
        '7UT6xx 1A' : [ [0,1], [4] ],
        '7UT6xx 5A' : [ [0,1], [4] ],
        '7UT512' : [ [0,1], [2] ],
        'F87REF Restricted Earth Fault' : [ [0], [1] ],
        '7SJ512 5A' : [ [0,1] ],
        '7SJ512 1A' : [ [0,1] ],
        '7SJ63 1A 1A' : [ [0,1] ],
        '7SJ63 5A 1A' : [ [0,1] ],
        '7SJ63 5A 5A' : [ [0,1] ],
        'F650' : [ [0,1,2] ],
        '7SD610 1A' : [ [0,1] ],
        '7SD610 5A' : [ [0,1] ],
        }
    
    posTP = {
        'Form 4C' : None,
        'Form 5' : [1],
        'Form 6' : [1],
        'P43x 5A': [1,3],
        'REF 615' : [2],
        'SEL 311C-1A' : [1],
        'SEL 311C-5A' : [1],
        'SEL 351-1A-150V' : [2],
        'SEL 351-1A-300V' : [2],
        'SEL 351-5A-150V' : [2],
        'SEL 351-5A-300V' : [2],
        'SEL 351R-1A' : [2],
        'SEL 387-1A' : None,
        'SEL 387-5A' : None,
        'SEL 751-1A' : [2],
        'SEL 751-5A' : [2],
        'UR D60' : [1],
        'UR F60' : [1,3,6,7],
        'SEL 551-1A' : [2],
        'SEL 551-5A' : [2],
        'F50_F51 Phase overcurrent' : None,
        'F50N_F51N Neutral overcurrent' : None,
        '7SA513 1A' : [1],
        '7SA513 5A' : [1],
        '7SJ62 1A 1A' : [2],
        '7SJ62 1A 5A' : [2],
        '7SJ62 5A 5A' : [2],
        '7SJ62_1-1A' : [2],
        '7SJ62_1-5A' : [2],
        '7SJ62_5-1A' : [2],
        '7SJ62_5-5A' : [2],
        '7UT6xx 1A' : [3],
        '7UT6xx 5A' : [3],
        '7UT512' : None,
        'F87REF Restricted Earth Fault' : None,
        '7SJ512 5A' : [ [2] ],
        '7SJ512 1A' : [ [2] ],
        '7SJ63 1A 1A' : [ [2] ],
        '7SJ63 5A 1A' : [ [2] ],
        '7SJ63 5A 5A' : [ [2] ],
        'F650' : [ [3] ],
        '7SD610 1A' : [ [2,3] ],
        '7SD610 5A' : [ [2,3] ],
        }
    
    ## Si el type no está definido, no se setea nada.
    if typ not in posCT.keys() and typ not in posTP.keys():
        return None, None
    
    return posCT[typ], posTP[typ]
 

def setAttr_chain(obj, path, value, default=None):
    cur = obj
    parts = path.split(".")
    # navegar hasta el "padre" del último atributo
    for part in parts[:-1]:
        if cur is None or not hasattr(cur, part):
            return default
        cur = getattr(cur, part)

    # setear solo el último atributo
    attr_last = parts[-1]
    if cur is None or not hasattr(cur, attr_last):
        return default

    setattr(cur, attr_last, value)
    return True


def Set_ComTask(list_study_cases, list_script, app):
    study_case_folder = app.GetProjectFolder('study')
    # Creación del ComTasks
    ComTask_obj = GetAndEraseAndRecreateOrCreate('Task Automation', 'ComTasks', study_case_folder, app)
    ComTask_obj.RemoveStudyCases()
    
    ns = len(list_study_cases)
    for n, study in enumerate(list_study_cases):
        for m, script in enumerate(list_script):
            # Copia del archivo Python dentro del StudyCase
            script_study_case = GetOrCreateCopyFrom(script.loc_name, script, study, app)
            # Asignación de Study Cases y Script
            ComTask_obj.AppendStudyCase(study)
            ComTask_obj.AppendCommand(script_study_case)
            
            str_print = ''.join([ ' >' + study.loc_name +'\n' for study in list_study_cases])
            print(
                f'ComTask Seteado para el script: "{script_study_case.loc_name}',
                f'.{script.GetClassName()}" para el Study Case:\n{str_print}'
                )
        
    # Ajustes del ComTask
    ComTask_obj.minTasks4Par = ns
    ComTask_obj.iEnableParal = 1
    ComTask_obj.parMethod = 0
    ComTask_obj.transDbChanges = 1
    ComTask_obj.isForcedDbSync = 0
    
    

def TP_crear(df_TPs, TP_lib, app, bin_CGE = False):
    print("--------------- Creación de TPs -------------")
    
    ## Obtención de los Types Genéricos para los TPs
    TP_type_pri = GetOrCreate('TPPri_Type', 'TypVt', TP_lib, app)
    TP_type_sec = GetOrCreate('TPSec_Type', 'TypVtsec', TP_lib, app)
    
    list_pri = TP_type_pri.primtaps
    list_sec = TP_type_sec.sectaps

    for _, row in df_TPs.iterrows():
        chr_name, paño = row['chr_name'], row['Paño']
        TP_name = row['Nombre Digsilent']
        vprim, vsec = row['V primario'], row['V Secundario']
        n_phases, connection = row['No. Phases'], row['Connection'] 
        ## Valor de chr_name por defecto
        if pd.isna(chr_name): 
            chr_name = ''
        
        ## Obtención del nombre del Cub de ubicación del TP
        cub_name = "Paño "+ paño if bin_CGE else paño
        
        ## Agregado de  la corriente nominal del primario y secundario
        if vprim not in TP_type_pri.primtaps:
            list_pri.append(vprim)
            TP_type_pri.primtaps = sorted(list_pri)
        if vsec not in TP_type_sec.sectaps:
            list_sec.append(vsec)
            TP_type_sec.sectaps = sorted(list_sec)
        
        ## Creación/Obtención y seteo del TP
        cub_obj = GetObj_By_chrname(cub_name, 'StaCubic', chr_name, app)
        TP_obj = GetOrCreate(TP_name, 'StaVt', cub_obj, app)
        TP_obj.typ_id = TP_type_pri
        TP_obj.chr_name = chr_name
        TP_obj.staptyp = TP_type_sec
        TP_obj.ptapset = vprim
        TP_obj.stapset = vsec
        TP_obj.iphase = n_phases
        TP_obj.stapcon = connection
        
        print(f"✅✅ {TP_name} seteado exitosamente ✅✅")   
                
    print("------------------ Finalizado ----------------\n\n")

def TypesReles_CopyFromGlobalLibrary(rele_lib, list_types_name, app):
    print("------- Copia types relés de Librería General -------")
    ## Reles en carpeta rele_lib
    TYPES_obj = rele_lib.GetContents('*.TypRelay')
    types_existentes = [ typ.loc_name for typ in TYPES_obj] 

    ## Si todos los types ya están dentro de rele_lib no lee nada
    check = all([ typ in types_existentes for typ in list_types_name])
    
    ## Si no están todos los relés copia los que falten
    if not check:
        ## Lectura librería general
        general_lib = app.GetGlobalLibrary()
        protection_devices_lib = general_lib.GetContents('Prot.IntFolder')[0]
        relays_lib = protection_devices_lib.GetContents('ProtRelay.IntFolder')[0]
        RELES = relays_lib.GetContents('*.TypRelay', 1)
        ## Busca el type y lo copia a rele_lib    
        for typ in list_types_name:
            if typ not in types_existentes:
                print(f' >Se copia Type {typ}.TypRelay')
                type_obj = GetObject_ByName_InListOfDataObject(typ, RELES, app)     
                type_copy_obj = rele_lib.AddCopy(type_obj)
                type_copy_obj.chr_name = typ
    print("------------------ Finalizado ----------------\n\n")
    
def TypesReles_RelajarAjustes(rele_lib,app):  
    import mem_xlsx
    TYPES = rele_lib.GetContents()
    for typ in TYPES:
        for slot in typ.GetContents("*.TypIoc", 1):  
            if slot.sfansi in ["50","51","50N","51N"]:
                if slot.GetClassName() == "TypIoc":                    
                    slot.idirpos = 2
                    slot.rIpset = "0.0-9999;0.0001"
                    slot.rTset = "0.0-9999;0.0001"
                    slot.iunit = 1
                    slot.itunit = 0
                    slot.Ts = 0.02
                    slot.iincTs = 0
        for slot in typ.GetContents("*.TypToc", 1): 
            if slot.sfansi in ["50","51","50N","51N",'67','67N']:
                slot.idirpos = 2
                slot.rIpset = "0.0-9999;0.0001"
                slot.iunit = 1
                slot.cpslayout = 1
                slot.rTadder = "0.0-9999;0.0001"
                slot.rminresptime = "0.0-9999;0.0001"
                slot.itaddunit = 0
                slot.imrtunit = 0            
                slot.iincTs = 1
                slot.Ts = 0.02
                
        for slot in typ.GetContents('*.TypDispoly',1):
            if slot.sfansi in ['21N']:
                slot.rXmax = "0.0-9999;0.0001"
                slot.rphi = '0-90;0.001'
        
        for slot in typ.GetContents('*.TypBiasidiff',1):
            """
            Solo se relajan los valores de ajuste cuando el type por defecto
            permite ajustar el parámetro.
            """
            ATTR = [
                ## Basic Options
                'rItap', 'rIdiff', 'rIpset1', 'rIpset2',
                'rIrestrpercent1', 'rIrestrpercent2',
                'rIdiffunrest', 'rTset',
                ## Tap
                'rtap1', 'rtap2', 'rtap3', 
                'rtap4', 'rtap5', 'rtap6',
                'rmaxpower'
                ]
            for attr in ATTR:
                attr_value = getattr_chain(slot, attr)
                if attr_value and not mem_xlsx.if_able_to_float(attr_value):
                    setAttr_chain(slot, attr, "0.0-9999;0.0001")
            
            
        print(f"%%%% Type: {typ.loc_name} estandarizado %%%%")
        app.PrintPlain(f"%%%% Type: {typ.loc_name} estandarizado %%%%")
    print('----------------------------')

