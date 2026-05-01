
import mhi.pscad
import mhi.psout
import numpy as np
import pandas as pd
import os 

def clear_dsteps(list_dcomponents):
    for d_component in list_dcomponents:
        #Reset Value steps
        for i in range(11):
            d_component.parameters(**{f'y{i}': 0})
        
        #Reset Time steps
        for i in range(1,11):
            d_component.parameters(**{f't{i}': 9999})
            
def ref_dsteps(d_component, list_dsteps, list_tsteps):
    # Seteo de Valores y tiempo steps
    d_component.parameters(y0 = 0)
    for n, step in enumerate(list_dsteps):
        d_component.parameters(**{f'y{n+1}': step})

    for n, t_step in enumerate(list_tsteps):
        d_component.parameters(**{f't{n+1}': t_step})
        
def psout_to_csv(filepath_psout, filepath_csv, vars_export):
    DATA_export = []
    header = []
    for var_exp in vars_export:
        header.append(var_exp.split('/')[-2])
        # Proceso para obtener la data de un archivo .psout
        # https://www.youtube.com/watch?v=PNU8xGOJ5ww&t=138s
        # Se extraen los valores de las señales del proyecto
        with mhi.psout.File(filepath_psout) as file:
            data_var = file.call(var_exp)
            run = file.run(0)
            for call in data_var.calls():
                trace = run.trace(call)
                time = trace.domain
                tiempo = list(time.data) # Se agrega ya que el append time.data generaba errores
            DATA_export.append(np.array(trace.data, dtype = float))
    
    header.append('time')
    # Se agrega el tiempo al df y se acomoda el df para el export.
    DATA_export.append(np.array(tiempo, dtype = float))
    DATA_export = np.array(DATA_export).T

    df_DATA_export = pd.DataFrame(DATA_export, columns = header, index = None)
    df_DATA_export.to_csv(os.path.join(filepath_csv))
    