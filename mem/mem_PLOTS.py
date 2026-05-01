# -*- coding: utf-8 -*-
"""
Created on Mon Aug 11 17:04:56 2025

@author: milen
"""

import matplotlib.pyplot as plt
import os
import numpy as np

plt.rcParams.update({
    ## General
    "mathtext.fontset": "cm",   # Computer Modern
    "font.family": "serif",
    'font.serif': ['Times New Roman'],
    ## Figure
    # 'figure.figsize': (10, 5)
    'figure.dpi': 120,               # Mayor nitidez en pantalla
    'figure.facecolor': '#F5F5F5',  # Un gris muy tenue de fondo
    ## Axs
    'axes.facecolor': '#E6ECFE',
    'axes.edgecolor': 'None',
    'axes.grid': True,
    'grid.color': 'white',
    'grid.linestyle': '--',
    'axes.spines.top': False,
    'axes.spines.right': False,
    'xtick.labelsize': 6,    # Tamaño de los números del eje X
    'ytick.labelsize': 6,    # Tamaño de los números del eje Y
    ## Leyenda
    'legend.fontsize': 10,   # Tamaño de la letra en la leyenda
    'legend.facecolor': 'white', # Color fondo
    'legend.edgecolor': '#86A2FA', # Color borde
    'legend.framealpha': 1, # Transparencia caja de leyenda
    'legend.fancybox': True, # Bordes redondeados
    'legend.shadow': False, # Sombra debajo de la leyenda
})


def AddWatermark(fig, image_path, zoom=0.3, alpha=0.3, offset_xy=(-100, -65)):
    import matplotlib.image as mpimg
    from matplotlib.offsetbox import AnnotationBbox, OffsetImage
    """
    Agrega una imagen como marca de agua en la esquina superior derecha de la figura.
    
    Args:
        fig: Objeto Figure de matplotlib.
        image_path: Ruta al archivo de imagen (PNG, JPG, etc.).
        zoom: Factor de escala de la imagen (0.1 = 10% del tamaño original).
        alpha: Transparencia (0.0 transparente, 1.0 opaco).
        offset_xy: Tupla (x, y) en pixeles para separar el logo de las esquinas.
                   Valores negativos mueven hacia adentro desde arriba/derecha.
    """
    try:
        # 1. Cargar la imagen
        img = mpimg.imread(image_path)
        
        # 2. Crear el contenedor de la imagen aplicando el zoom y el alpha
        imagebox = OffsetImage(img, zoom=zoom, alpha=alpha)
        
        # 3. AnnotationBbox permite posicionar el imagebox en coordenadas relativas.
        # 'axes fraction' (1, 1) es la esquina superior derecha del área de los ejes,
        # pero como la leyenda es de figura, usaremos 'figure fraction' si es necesario.
        # Usamos 'axes fraction' referenciado al objeto 'fig' para que sea global.
        
        ab = AnnotationBbox(imagebox, (1, 1), # Coordenada de anclaje (arriba, derecha)
                            xycoords='figure fraction', # Referencia a toda la figura
                            xybox=offset_xy, # Desplazamiento en pixeles desde el anclaje
                            boxcoords="offset points", # Tipo de desplazamiento
                            frameon=False, # Quitar recuadro negro
                            box_alignment=(1, 1) # Alinear la esquina de la imagen con el anclaje
                            )

        # 4. Agregar el artista a la figura
        fig.gca().add_artist(ab)
        
    except FileNotFoundError:
        print(f"Error: No se encontró el archivo de imagen en {image_path}")
    
    return fig


def autoscale_ylim_postx0(ax, x0):
    xmaxs = []
    ymins, ymaxs = [], []
    ##
    for line in ax.get_lines():
        x = np.asarray(line.get_xdata(), dtype=float)
        y = np.asarray(line.get_ydata(), dtype=float)
        filtro = (x >= x0)
        ## Si no hay data (solución para plot.axhline)
        if not np.any(filtro):
            continue
        xmaxs.append(np.nanmax(x[filtro]))
        ymins.append(np.nanmin(y[filtro]))
        ymaxs.append(np.nanmax(y[filtro]))
    
    ## En caso que no haya data filtrada
    if not(ymins):
        ylims = ax.get_ylim()
    ## Caso que exista Data filtrada
    else:
        ymin, ymax= min(ymins), max(ymaxs)
        margen = max(1e-12, 0.05*(abs(ymax)+abs(ymin)) if ymax != 0 else 0.05)
        ylims = [ymin - margen, ymax + margen]
        
    return ylims




    
def GetDictAllLegends(fig, axs):
    dict_linea = {}
    for ax in axs:
        LINEAS = ax.get_lines()
        for linea in LINEAS:
            if linea.get_label() not in dict_linea:
                dict_linea[linea.get_label()] = linea
    return dict_linea

def get_ylim_postx0(ax, x0):
    xmaxs = []
    ymins, ymaxs = [], []
    ##
    for line in ax.get_lines():
        x = np.asarray(line.get_xdata(), dtype=float)
        y = np.asarray(line.get_ydata(), dtype=float)
        filtro = (x >= x0)
        ## Si no hay data (solución para plot.axhline)
        if not np.any(filtro):
            continue
        xmaxs.append(np.nanmax(x[filtro]))
        ymins.append(np.nanmin(y[filtro]))
        ymaxs.append(np.nanmax(y[filtro]))
    
    ## En caso que no haya data filtrada
    if not(ymins):
        ylims = ax.get_ylim()
    ## Caso que exista Data filtrada
    else:
        ymin, ymax= min(ymins), max(ymaxs)
        ylims = [ymin, ymax]
    return ylims

def SetYlabel_ByDict(dict_, fig , axs):
    ## Recorrido de todos los plots 
    for ax in axs:
        ylabel = ax.get_ylabel()
        ## Cambio de nombre según diccionario
        if ylabel in dict_.keys():
            ylabel = dict_[ylabel]
            ax.set_ylabel(ylabel)
    return fig, axs

def SetYlabel_LatexEquation(fig, axs):
    ## Recorrido de todos los plots 
    for ax in axs:
        ## Cambio a formato LaTex
        ylabel = ax.get_ylabel()
        ylabel = f'${ylabel}$'
        ax.set_ylabel(ylabel)
    return fig, axs

def SetLegends(dict_linea, fig,
               loc = 'upper center', bbox_to_anchor = (0.5, 0.95), ncol = None, fontsize = 8,
               frameon = True, borderpad = 0.3, handlelength = 2, handletextpad = 0.4):
    
    ## Cantidad de columnas para la leyenda
    if not ncol:
        ncol = len(dict_linea)
    
    legends_name = list(dict_linea.keys()) 
    list_lineas = list(dict_linea.values())
    fig.legend(list_lineas, legends_name,
               loc ='upper center', bbox_to_anchor = bbox_to_anchor,
               ncol = ncol, fontsize = fontsize,
               frameon = frameon, borderpad = borderpad,
               handlelength = handlelength, handletextpad = handletextpad)
    return fig 
    

def subfigure(Xdata, Ydata, xlabel = '', ylabels = [],
               legends = None,
               bin_export = None, filepath_output_plots = None):
    
    if not(len(Xdata) == len(Ydata)):
        raise ValueError ('Dimensiones de inputs Xdata y Ydata no calzan')
        
    N = int(len(Ydata)) # Número de plots

    fig, axs = plt.subplots(N,1, sharex = True)
    fig.subplots_adjust(hspace=0.1)

    ## Código para que funcione en los casos que solo se necesita 1 plot.
    if N == 1:
        axs = np.atleast_1d(axs)
        
    ## Ploteo 
    for n in range(N):
        M = int(len(Ydata[n]))
        for m in range(M):
            axs[n].plot(Xdata[n][m], Ydata[n][m]) 
        # Seteo del ylabel
        axs[n].set_ylabel(ylabels[n])
        # Seteo de la grid
        axs[n].grid()
        
    # Seteo del xlim
    axs[-1].set_xlabel(xlabel)
    plt.xlabel(xlabel)
    
    # Alineación de ylabels
    fig.align_ylabels(axs)        
    
    ## Escritura de la leyenda
    list_legends = [ axs[0].lines[m] for m in range(M)] 
    fig = SetLegends(legends, list_legends, fig)
    
    ## Export del plot. 
    # Ingresar filepath con el nombre del archivo en formato pdf.
    if bin_export:
        plt.savefig(os.path.join(filepath_output_plots), bbox_inches="tight") 
    return fig, axs

def TimeDomain_Subfigures(Data_Tiempo, Data_Variables, fig, axs, 
                          label = None, linestyle = None, linewidth = None):
    
    ## Código para que funcione en los casos que solo se necesita 1 plot.
    if len(axs) == 1:
        axs = np.atleast_1d(axs)
        
    for n in range(Data_Variables.shape[1]):
        Data_var = Data_Variables.iloc[:,n]
        axs[n].plot(Data_Tiempo, Data_var, 
                    label = label, linestyle = linestyle, lw= linewidth) 
        ## Asignación Nombre del ax
        axs[n].set_label(Data_var.name)
        ## Asignación del Ylabel
        axs[n].set_ylabel(Data_var.name)
        
        # axs[n].grid(True)
        
        # Alineación de ylabels
        fig.align_ylabels(axs) 
        
    return fig, axs 

    