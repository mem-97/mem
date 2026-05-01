# -*- coding: utf-8 -*-
"""
Created on Mon Mar 23 11:25:53 2026

@author: milen
"""

import numpy as np
import pandas as pd
import os 
from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple
import mem_xlsx

tab = '    '

def Color_ThemeToRGB(theme_num):
    """
    Se traducen los colores del tema a RGB. el diccionario corresponde a
    los colores de la paleta "Office". Esta se asigna en:
        Excel > Disposición de página > Colores > Office
    """    
    dict_theme = {
        0 : '##FFFFFF',
        1 : '##000000',
        2 : '##E8E8E8',
        3 : '##0E2841',
        4 : '##156082',
        5 : '##E97132',
        6 : '##196B24',
        7 : '##0F9ED5',
        8 : '##A02B93',
        9 : '##4EA72E',
        }
    return dict_theme[theme_num]
    
def DefaultShape(ws, start_row, end_row, start_col, end_col):
    start_row = 0 if start_row == None else start_row
    end_row = ws.max_row if end_row == None else end_row
    start_col = 0 if start_col == None else start_col
    end_col = ws.max_column if end_col == None else end_col
    return start_row, end_row, start_col, end_col

def GetGeneralAlignment(ws, start_row = None, end_row = None, start_col = None, end_col = None):
    
    ## Valores por defecto para la iteración sobre la Tabla
    start_row, end_row, start_col, end_col = DefaultShape(
        ws, 
        start_row = start_row, end_row = end_row, 
        start_col = start_col, end_col = end_col
        )
    
    ## Creación de Matriz Vacía
    nrows = int(end_row - start_row)
    ncols = int(end_col - start_col)
    ALIGN = np.empty((nrows, ncols), dtype = str)
    
    ## Lectura de los Alignment del df
    for i in range(start_row + 1, end_row + 1):
        for j in range(start_col + 1, end_col + 1):
            cell = ws.cell( row = i, column = j)
            ## Si la celda no es MergeCell o si es mergecell y es la celda inicial
            filtro = (not mem_xlsx.IsCellMerged(cell, ws) or 
                      mem_xlsx.IsCellMerged(cell, ws) and mem_xlsx.IsStartOfMergeCell(cell, ws))
            
            if filtro:
                ## Se obtiene la primera letra del alignment
                if cell.alignment.horizontal:
                    ALIGN[i-1, j-1] = cell.alignment.horizontal[0]
                ## En caso de número se deja alineación a la derecha
                elif cell.data_type == 'n':
                    ALIGN[i-1, j-1] = 'r'

    ## Conteo de alineamientos para establecer alineación de la mayoría
    alineamientos, cantidad = np.unique(ALIGN, return_counts=True)
    alineamientos, cantidad = list(alineamientos), list(cantidad)
    ## Se eliminan alineamientos vacíos (de las Merge Cells)
    if '' in alineamientos:
        index_align_vacio = alineamientos.index('')
        alineamientos.pop(index_align_vacio)
        cantidad.pop(index_align_vacio)

    ## Obtención align general
    index_mayoria = cantidad.index(max(cantidad))
    align_mayoria = str(alineamientos[index_mayoria])

    return align_mayoria


def GetCellAlignment(ws, cell):
    ## Si la celda no es MergeCell o si es mergecell y es la celda inicial
    filtro = (not mem_xlsx.IsCellMerged(cell, ws) or 
              mem_xlsx.IsCellMerged(cell, ws) and mem_xlsx.IsStartOfMergeCell(cell, ws))
    align = ''
    if filtro:
        ## Se obtiene la primera letra del alignment
        if cell.alignment.horizontal:
            align = cell.alignment.horizontal[0]
        ## En caso de número se deja alineación a la derecha
        elif cell.data_type == 'n':
            align = 'r'
        
    return align


def GetColorsDefinitions(ws, wb, start_row = None, end_row = None, start_col = None, end_col = None):
    ## Valores por defecto para la iteración sobre la Tabla
    start_row, end_row, start_col, end_col = DefaultShape(
        ws, 
        start_row = start_row, end_row = end_row, 
        start_col = start_col, end_col = end_col
        )
    
    text_color_definitions = ''
    ## Iteración sobre la Tabla
    for i in range(start_row + 1, end_row + 1):
        for j in range(start_col + 1, end_col + 1):
            cell = ws.cell( row = i, column = j)
            
            ## Si la celda no es MergeCell o si es mergecell y es la celda inicial
            filtro = (not mem_xlsx.IsCellMerged(cell, ws) or 
                      mem_xlsx.IsCellMerged(cell, ws) and mem_xlsx.IsStartOfMergeCell(cell, ws))
            
            if filtro:
                color_str = ''
                # Obtención del color RGB
                if cell.font.color and cell.font.color.type == 'rgb':
                    color_str = cell.font.color.rgb[2:]
                ## Obtencipon del color para colores del tema
                elif cell.font.color and cell.font.color.type == 'theme':
                    color_str = Color_ThemeToRGB(cell.font.color.theme)[2:]
                # Si el texto tiene color, se obtiene el texto de RGB
                if color_str:
                    r = str( int(color_str [0:2], 16) )
                    g = str( int(color_str [2:4], 16) )
                    b = str( int(color_str [4:6], 16) )
                    name_color = 'Color' + ''.join([ f'{int(color):03d}'for color in [r, g, b]])
                    # Se agrega el la definición del color al preámbulo
                    if name_color not in text_color_definitions:
                        string_rgb = ','.join([r, g, b])
                        text_color_definitions += f'\\definecolor{{{name_color}}}{{RGB}}{{{string_rgb}}} \n'
                
                color_str = ''
                # Obtención del color RGB
                if cell.fill.fill_type and cell.fill.fgColor.type == 'rgb':
                    color_str = cell.fill.fgColor.rgb[2:]
                ## Obtencipon del color para colores del tema
                elif cell.fill.fill_type and cell.fill.fgColor.type == 'theme':
                    color_str = Color_ThemeToRGB(cell.fill.fgColor.theme)[2:]
                # Si el texto tiene color, se obtiene el texto de RGB
                if color_str:
                    r = str( int(color_str [0:2], 16) )
                    g = str( int(color_str [2:4], 16) )
                    b = str( int(color_str [4:6], 16) )
                    name_color = 'Color' + ''.join([ f'{int(color):03d}'for color in [r, g, b]])
                    # Se agrega el la definición del color al preámbulo
                    if name_color not in text_color_definitions:
                        string_rgb = ','.join([r, g, b])
                        text_color_definitions += f'\\definecolor{{{name_color}}}{{RGB}}{{{string_rgb}}} \n'
                    
    return text_color_definitions
                        
                
def GetCellFillColor(wb, ws, cell):
    color_fondo = ''
    
    ## Si la celda no es MergeCell o si es mergecell y es la celda inicial
    filtro = (not mem_xlsx.IsCellMerged(cell, ws) or 
              mem_xlsx.IsCellMerged(cell, ws) and mem_xlsx.IsStartOfMergeCell(cell, ws))
    if filtro:
        color_str = ''
        # Obtención del color RGB
        if cell.fill.fill_type and cell.fill.fgColor.type == 'rgb':
            color_str = cell.fill.fgColor.rgb[2:]
        ## Obtencipon del color para colores del tema
        elif cell.fill.fill_type and cell.fill.fgColor.type == 'theme':
            color_str = Color_ThemeToRGB(cell.fill.fgColor.theme)[2:]
        # Si el texto tiene color, se obtiene el texto de RGB
        if color_str:
            r = str( int(color_str [0:2], 16) )
            g = str( int(color_str [2:4], 16) )
            b = str( int(color_str [4:6], 16) )
            name_color_fill = 'Color' + ''.join([ f'{int(c):03d}'for c in [r, g, b]])
            # Se define el texto
            color_fondo = f'{name_color_fill}'
    
    return color_fondo

def GetCellTextColor(wb, ws, cell):
    ## Si la celda no es MergeCell o si es mergecell y es la celda inicial
    color_texto = ''
    
    filtro = (not mem_xlsx.IsCellMerged(cell, ws) or 
              mem_xlsx.IsCellMerged(cell, ws) and mem_xlsx.IsStartOfMergeCell(cell, ws))
    if filtro:
        color_str = ''
        # Obtención del color RGB
        if cell.font.color and cell.font.color.type == 'rgb':
            color_str = cell.font.color.rgb[2:]
        ## Obtencipon del color para colores del tema
        elif cell.font.color and cell.font.color.type == 'theme':
            color_str = Color_ThemeToRGB(cell.font.color.theme)[2:]
        # Si el texto tiene color, se obtiene el texto de RGB
        if color_str:
            r = str( int(color_str [0:2], 16) )
            g = str( int(color_str [2:4], 16) )
            b = str( int(color_str [4:6], 16) )
            name_color_text = 'Color' + ''.join([ f'{int(c):03d}'for c in [r, g, b]])
            # Se define el texto
            color_texto = f'{name_color_text}'
    
    return color_texto

def GetCellRangeOfMergeCell(ws, cell):
    text_merged_cells = ''
    if mem_xlsx.IsStartOfMergeCell(cell, ws):
        for rango in ws.merged_cells.ranges:
            if cell.coordinate in rango:
                celda_ini, celda_fin = str(rango).split(':')
                row_ini, col_ini = coordinate_to_tuple(celda_ini)
                row_fin, col_fin = coordinate_to_tuple(celda_fin)
                # Celda combinada solo en las columnas    
                if col_fin - col_ini != 0 and row_fin - row_ini == 0:
                    length_mergecell_col = col_fin - col_ini + 1
                    text = f'c={length_mergecell_col}'
                # Celda combinada solo en las filas
                elif col_fin - col_ini == 0 and row_fin - row_ini != 0:
                    length_mergecell_row = row_fin - row_ini + 1
                    text = f'r={length_mergecell_row}'
                # Celda combinada en fila y columnas
                elif col_fin - col_ini != 0 and row_fin - row_ini != 0:
                    length_mergecell_col = col_fin - col_ini + 1
                    length_mergecell_row = row_fin - row_ini + 1
                    text = f'c={length_mergecell_col}, r={length_mergecell_row}'
                text_merged_cells = text
    return text_merged_cells

def GetTableFormat(wb, ws, fontsize, start_row = None, end_row = None, start_col = None, end_col = None):
    
    ## Valores por defecto para la iteración sobre la Tabla
    start_row, end_row, start_col, end_col = DefaultShape(
        ws, 
        start_row = start_row, end_row = end_row, 
        start_col = start_col, end_col = end_col
        )

    ## Obtención del Alineamiento de la mayoría
    align_mayoria  = GetGeneralAlignment(
        ws,
        start_row, end_row, start_col, end_col
        )

    text_formato = ''
    for i in range(start_row + 1, end_row + 1):
        for j in range(start_col + 1, end_col + 1):
            ## Evaluación de Funciones para el formato
            cell = ws.cell( row = i, column = j)
            color_texto = GetCellTextColor(wb, ws, cell)
            color_fondo = GetCellFillColor(wb, ws, cell)
            align = GetCellAlignment(ws, cell)
            IsNotAlignGeneral = align != align_mayoria
            merge_cell = GetCellRangeOfMergeCell(ws, cell)
            IsBold = True if cell.font.bold else False
            IsCursiva = True if cell.font.italic else False 
            
            ## Texto de tex según el tipo de formato
            text_mergecell = f'{merge_cell}' if bool(merge_cell) else ''
            text_color_fondo = f'{color_fondo}' if bool(color_fondo) else ''
            text_align = f'{align}' if IsNotAlignGeneral else ''
            text_color_texto = f'fg={color_texto}' if bool(color_texto) else ''
            
            text_font = 'font=' if IsBold or IsCursiva else ''
            if IsBold:
                text_font += '\\bfseries'
            if IsCursiva:
                text_font += '\\itshape'
            if (IsCursiva or IsBold) and fontsize:
                text_font += fontsize
            
            # Adaptación para texto negro y fondo blanco.
            if text_color_texto == 'fg=Color000000000' and not text_color_fondo:
                # Se deja sin color
                text_color_texto = ''
            
            ## Lectura de los textos y escritura del formato
            list_all_text = [
                text_color_fondo, text_align,
                text_color_texto, 
                text_font
                ]
            
            list_text_row = [ text for text in list_all_text if bool(text)]
            text_format = ",".join(list_text_row)
            
            if text_mergecell and not text_format:
                text_row = f'{{{text_mergecell}}}{{}}'
            elif not text_mergecell and text_format:
                text_row = f'{{{text_format}}}'
            elif text_mergecell and text_format:
                text_row = f'{{{text_mergecell}}}{{{text_format}}}'
            else:
                text_row = ''
            
            # ## Reemplaza la , en el font=
            # if 'font=,' in text_row:
            #     text_row = text_row.replace('font=,', 'font=')
            
            ## Escritura final del formato para la celda
            if text_row:
                text_formato += tab + f'cell{{{i}}}{{{j}}} = {text_row}, \n'
    
    return text_formato
    

def GetTableTex(wb, ws, df, 
                caption = '', label = '',
                formato_adicional = None,
                fontsize = None,
                start_row = None, end_row = None,
                start_col = None, end_col = None,
                bin_ConvertIntToFloat = False, 
                bin_RoundDecimals = False, decimals = 2
                ):

    ## Valores por defecto para la iteración sobre la Tabla
    start_row, end_row, start_col, end_col = DefaultShape(
        ws, 
        start_row, start_col, 
        end_row, end_col
        )
        
    ## Extracción Textos de las Funciones
    
    text_color_definitions = GetColorsDefinitions(ws, wb, start_row, end_row, start_col, end_col)
    align_mayoria  = GetGeneralAlignment(ws, start_row, end_row, start_col, end_col)
    text_formato = GetTableFormat(wb, ws, fontsize, start_row, end_row, start_col, end_col, )
    
    ## Elimina la definición del color negro en el caso que no exista dentro del formato
    if ('Color000000000' in text_color_definitions) and ('Color000000000' not in text_formato):
        texto_eliminar = '\definecolor{Color000000000}{RGB}{0,0,0} \n'
        text_color_definitions = text_color_definitions.replace(texto_eliminar,'')    
        
    # =============================================================================
    # Comienzo de Escritura de La Tabla
    # =============================================================================
    tabla_tex = ''
    tabla_tex += text_color_definitions 
    
    tabla_tex += '\\begin{longtblr} \n'
    tabla_tex += '[ \n'
    ## Se incluye el caption
    if '_' in caption:
        caption = caption.replace('_', '-')
    tabla_tex += f'caption = {{{caption}}}, \n'
    ## Se incluye el label
    if '_' in label:
        label = label.replace('_', '-')
    tabla_tex += f'label = {{tab:{label}}}, \n'
    tabla_tex += '] \n'
    
    # =============================================================================
    # Escritura del formato
    # =============================================================================
    tabla_tex += '{ \n'
    
    ## Formato Adicional por usuario
    tabla_tex += tab + '%% Formato Adicional \n'
    tabla_tex += tab + formato_adicional
    ## Formato por código
    if fontsize:
        tabla_tex += tab + '%% Tamaño de Texto \n'
        tabla_tex += tab + f'rows = {{font = {fontsize}}}, \n'
    tabla_tex += tab + '%% Alineamiento General \n'
    tabla_tex += tab + f'cells = {{{align_mayoria}}}, \n' # Alineamiento mayorías
    tabla_tex += tab + '%% Detalle Formato \n'
    tabla_tex += text_formato
    tabla_tex += tab + 'hlines, \n'
    tabla_tex += tab + 'vlines, \n'
    tabla_tex += '} \n'
    
    # =============================================================================
    # Escritura de Valores
    # =============================================================================
    for row in range(df.shape[0]):
        tabla_tex += tab
        text_row = []
        for col in range(df.shape[1]):
            value = df.iloc[row,col]
            
            ### Seteo del valor por el tipo de dato
            # Si es que el valor es int
            if mem_xlsx.if_able_to_float(value) and mem_xlsx.if_int(value) and not np.isnan(value):
                if bin_RoundDecimals and bin_ConvertIntToFloat:
                    value = f'{value:.{decimals}f}'
                elif bin_RoundDecimals and not bin_ConvertIntToFloat:
                    value = str(int(value))
                elif not bin_RoundDecimals:
                    value = str(value)
            # Si es que el valor es float
            elif mem_xlsx.if_able_to_float(value) and not mem_xlsx.if_int(value) and not np.isnan(value):
                if bin_RoundDecimals:
                    value = f'{value:.{decimals}f}'
                else:
                    value = str(value)
            # Si el valor es nulo
            elif pd.isna(value):
                value = ''
                
            text_row.append(value)
            
        tabla_tex += " & ".join(text_row)
        tabla_tex += ' \\\\ \n'        
    
    ## Cierre de Escritura
    
    tabla_tex += '\\end{longtblr} \n'
    return tabla_tex
    

if __name__ == "__main__":
    a = 1
    
    
    