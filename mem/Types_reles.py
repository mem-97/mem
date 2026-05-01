"""

@author: milen
"""

import math
def ajustar_SEL311C(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_SEL311C = {
        "51P":"51P", 
        "51N":"51N",
        "50P":"50P1",
        "50N":"50G1",
        "51G":"51N",
        "50G":"50G1",
        }
    
    on = [
        'LogZG','Logic','Logic Z2G',
        'Measure delta','Measurement','Measurement Seq','Meas Freq'
        ]
    off =[
        'Out of step','Ph-G1','Ph-G2','Ph-G3','Ph-G4',
        'Ph-Ph 1','Ph-Ph 2','Ph-Ph 3','Ph-Ph 4',
        'Ph-Q1','Ph-Q2','Ph-Q3','Ph-Q4',
        '50G1/50L1','50G2/50L2','50G3/50L3','50G4/50L4',
        '50PP1','50PP2','50PP3','50PP4',
        '81D1','81D2','81D3','81D4','81D5',
        '50G1','50G2','50G3','50G4',
        '50P1','50P2','50P3','50Q1','50Q2','50Q3','50Q4',
        '67G1','67G2','67G3','67G4','67P1','67P2','67P3',
        '67Q1','67Q2','67Q3','67Q4',
        'LogZG','Logic','Logic Z2G','Sel Dir',
        'Z1GD','Z1PD','Z2GD','Z2PD','Z3GD','Z3PD','Z4GD','Z4PD',
        '51N','51P','51Q','27L','27PP','59L','59N1','59N2','59PP','59Q','59V1'
        ]
    
    slot_obj = dict_SEL311C[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if func in ("51P", "51N" ,"51G"):
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        
        func_obj.ModFrame = 1
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50N","50G","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_SEL311C_distancia(rele_obj, row, app):
    on = [
        'LogZG','Logic','Logic Z2G'
        ]
    
    off =[
        'Out of step','Ph-G1','Ph-G2','Ph-G3','Ph-G4',
        'Ph-Ph 1','Ph-Ph 2','Ph-Ph 3','Ph-Ph 4',
        'Ph-Q1','Ph-Q2','Ph-Q3','Ph-Q4',
        '50G1/50L1','50G2/50L2','50G3/50L3','50G4/50L4',
        '50PP1','50PP2','50PP3','50PP4',
        '81D1','81D2','81D3','81D4','81D5',
        '50G1','50G2','50G3','50G4',
        '50P1','50P2','50P3',
        '50Q1','50Q2','50Q3','50Q4',
        '67G1','67G2','67G3','67G4',
        '67P1','67P2','67P3',
        '67Q1','67Q2','67Q3','67Q4',
        'Z1GD','Z1PD','Z2GD','Z2PD','Z3GD','Z3PD','Z4GD','Z4PD',
        '51N','51P','51Q','27L','27PP',
        '59L','59N1','59N2','59PP','59Q','59V1'
        ]
    
    ## Lectura parámetros
    z0mag, z0ang = [ row['Z0MAG'], row['Z0ANG']]
    z1mag, z1ang = [ row['Z1MAG'], row['Z1ANG'] ]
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
    isec = rele_obj.pdiselm[0].stapset
    
    ## Parámetros según manual 
    z2f = z1mag/2
    a2 = 0.1
    k2 = 0.2
    a0 = 0.1
    z0f = z0mag/2
    
    ## Encendido/Apagado de los slots
    for slot in off: 
            rele_obj.GetSlot(slot).outserv = 1
    for slot in on:
            rele_obj.GetSlot(slot).outserv = 0
            
    ## Parámetros Sel-Dir
    if isec == 5:
        z2r = z1mag/2 + 0.1
        qfp50 = 0.5
        qrp50 = 0.25
        gfp50 = 0.5
        grp50 = 0.25
        z0r = z0mag/2 + 0.1
    elif isec == 1:
        z2r = z1mag/2 + 0.5
        qfp50 = 0.10
        qrp50 = 0.05
        gfp50 = 0.1
        grp50 = 0.05
        z0r = z0mag/2 + 0.5
    
    for i in range(1,5):
        #PhGn
        slot_obj = rele_obj.GetSlot(f'Ph-G{i}')
        if isinstance(znmg[i-1], (int,float)):
            slot_obj.outserv = 0
            slot_obj.Zm = znmg[i-1]
            slot_obj.phi = z0ang 
        elif isinstance(znmg[i-1], str):
            slot_obj.outserv = 1
            
        #Ph-Ph n
        slot_obj = rele_obj.GetSlot(f'Ph-Ph {i}')
        if isinstance(znp[i-1], (int,float)):
            slot_obj.outserv = 0
            slot_obj.Zm = znp[i-1]
            slot_obj.phi = z1ang
        elif isinstance(znp[i-1], str):
            slot_obj.outserv = 1
            
        #Ph-Qn
        slot_obj = rele_obj.GetSlot(f'Ph-Q{i}')
        if all( isinstance(x, (int,float)) for x in (xgn[i-1], rgn[i-1])):
            # Se establece el cuadrilateral Z
            if slot_obj.typ_id.ichatp != 0:
               slot_obj.typ_id.ichatp = 0
            slot_obj.outserv = 0
            Xreach_corregido = xgn[i-1]*math.sin(math.radians(tang)+math.radians(z1ang))/math.sin(math.radians(90)-math.radians(tang))
            slot_obj.Zmax = Xreach_corregido
            slot_obj.Rmax = rgn[i-1]
            slot_obj.phi = z1ang
            slot_obj.beta = tang
        elif any( isinstance(x, str) for x in (xgn[i-1], rgn[i-1])):
            slot_obj.outserv = 1
            
        #50Gn/50Ln
        slot_obj = rele_obj.GetSlot(f'50G{i}/50L{i}')
        if all( isinstance(x, (int,float)) for x in (l50n[i-1], gz50n[i-1])):
            slot_obj.outserv = 0
            slot_obj.Ip2 = l50n[i-1]
            slot_obj.Ie = gz50n[i-1]
        elif any( isinstance(x, str) for x in (l50n[i-1], gz50n[i-1])):
            slot_obj.outserv = 1
        #50PPn
        slot_obj = rele_obj.GetSlot(f'50PP{i}')
        if isinstance(pp50n[i-1], (int,float)):
            slot_obj.outserv = 0
            slot_obj.Ip2 = pp50n[i-1]
        elif isinstance(pp50n[i-1], str):
            slot_obj.outserv = 1
        #Z1GD
        slot_obj = rele_obj.GetSlot(f'Z{i}GD')
        if isinstance(zngd[i-1], (int,float)):
            slot_obj.outserv = 0
            slot_obj.Tcdelay = zngd[i-1]
        elif isinstance(zngd[i-1], str):
            slot_obj.outserv = 1
        #Z1PD
        slot_obj = rele_obj.GetSlot(f'Z{i}PD')
        if isinstance(znpd[i-1], (int,float)):
            slot_obj.outserv = 0
            slot_obj.Tcdelay = znpd[i-1]
        elif isinstance(znpd[i-1], str):
            slot_obj.outserv = 1
            
    if i == 1:
        slot_obj = rele_obj.GetSlot('Pol-Z')
        slot_obj.k0 = k0m1
        slot_obj.phik0 = k0a1
    else:
        slot_obj = rele_obj.GetSlot('Pol-Z 2-3-4')
        slot_obj.k0 = k0m
        slot_obj.phik0 = k0a
        
    #Sel Dir
    slot_obj = rele_obj.GetSlot('Sel Dir')
    slot_obj.outserv = 0
    slot_obj.s50QF = qfp50
    slot_obj.s50QR = qrp50
    slot_obj.Z2F = z2f
    slot_obj.Z2R = z2r
    slot_obj.a2 = a2
    slot_obj.k2 = k2
    slot_obj.Zm = z1mag
    slot_obj.phi = z1ang
    slot_obj.s50GFP = gfp50
    slot_obj.s50GRP = grp50
    slot_obj.Z0F = z0f
    slot_obj.Z0R = z0r
    # slot_obj.s50LP -- VALOR NO ENCONTRADO EN LOS AJUSES, se deja valor por defecto del SelDir
    slot_obj.a0 = a0
    slot_obj.Z0 = z0mag
    slot_obj.phi0 = z0ang
    check = True
    return check

def ajustar_SEL351(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    curva = str(curva) if isinstance(curva, int) else curva
    
    dict_SEL351 = {
        "51P":"51P", 
        "51N":"51N",
        "51G":"51G",
        "50P": "50P5",
        "50N": "50N5",
        "50G": "50G5",
        "SEF": "50G5"
        }
    
    on = [
        "Load encroachment","load enc i threshold","Logic",
        ]
    off =[
        "81D1","81D2","81D3","81D4","81D5","81D6","50G5","50G6","50N5","50N6",
        "50P5","50P6","50PP1","50PP2","50PP3","50PP4","50Q5","50Q6","67G1",
        "67G2","67G3","67G4","67N1","67N2","67N3","67N4","67P1","67P2","67P3",
        "67P4","67Q1","67Q2","67Q3","67Q4","51A","51B","51C","51G","51N","51P",
        "51Q","27P1","27P2","27PP","59N1","59N2","59P1","59P2","59PP","59Q","59V1"
        ]
    
    slot_obj = dict_SEL351[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if func in ("51P", "51N", "51G"):
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            
            if (curva in c.loc_name):
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé '
                             f'{rele_obj.loc_name}. Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50N","50G","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_SEL351R(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    curva = str(curva) if isinstance(curva, int) else curva
    
    dict_SEL351R = {
        "51P":"51P1", 
        "51N":"51N1",
        "51G":"51G1",
        "50P": "50/67P1",
        "50N": "50/67N1",
        "50G": "50/67G1",
        "SEF": "50/67N1"
        }
    
    on = [
        'Meas Freq', 'Logic', 'Closing logic', 'Meas Delta',
        'Meas Neutral I', 'MeasU-I', 'Measurement Seq', 
        'Ground recllogic', 'Phase recllogic', 'Sel Dir'
        ]
    
    off =[
        '81D1', '81D2', '81D3', '81D4', '81D5', '81D6', '50/67G1', 
        '50/67G2', '50/67G3', '50/67G4', '50/67N1', '50/67N2', '50/67N3', '50/67N4', 
        '50/67P1', '50/67P2', '50/67P3', '50/67P4', '50/67Q1', '50/67Q2', '50/67Q3', '50/67Q4',
        '50G5', '50G6', '50N5', '50N6', '50P5', '50P6', '50PP1', '50PP2', '50PP3', '50PP4',
        '50Q5', '50Q6', '51G1', '51G2', '51N1', '51N2', '51P1', '51P2', '51Q',
        '27P', '27P1', '27P2', '59N1', '59N2', '59P', '59P1', '59P2', '59Q', '59V1'
          ]
    
    slot_obj = dict_SEL351R[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if func in ("51P", "51N", "51G"):
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            
            if (curva in c.loc_name):
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50N","50G","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_SEL387(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_SEL387 = {
        "51P":"51P", 
        "51N":"51N",
        "50P": "50P1",
        "50N": "50N1",
        "51G": "51N",
        "50G": '50N1'
        }
                   
    on = [
        "Logic",'Wd-1 Meas',"Wd-1 OC"
        ]
    off =[
        'Differential','Diff RMS Meas','Diff RMS Meas-2nd-H',
        'Diff RMS Meas-4th-H','Diff RMS Meas-5th-H',
        'Wd-1 Meas','Wd-2 Meas','Wd-2 OC','Wd-3 Meas',
        'Wd-3 OC','Wd-4 Meas','Wd-4 OC'
        ]
    
    
    #Cambio de nombre
    slot_obj = "Wd-1 OC"
    rename_rele = rele_obj.loc_name
    if rele_obj.GetSlot(slot_obj):
        rele_obj.GetSlot(slot_obj).loc_name = rename_rele
    
    
    
    ### Apagar bloques de funciones de relès
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    # Encender/Apagar bloques de sobrecorriente  
    relFunc_obj = rele_obj.GetSlot("Wd-1 OC")
    off =['50N1','50N2','50P1','50P2','50P3','50P4','50Q1','50Q2','51N','51P','51Q']
    slot_obj = dict_SEL387[func]
    for slot in off:
        if slot != slot_obj and relFunc_obj.GetSlot(slot).outserv != 1:    
            relFunc_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and relFunc_obj.GetSlot(slot).outserv == 1:
            relFunc_obj.GetSlot(slot).outserv = 0
    
    func_obj = relFunc_obj.GetSlot(slot_obj)
    
    
    if func in ("51P", "51N", "51G"):
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50N","50G","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_SEL551(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_SEL551 = {
        "51P":"51P1", 
        "51N":"51N1",
        "51G":"51G1",
        "50P": "50P1",
        "50N": "50N1",
        "50G": "50G1",
        "SEF": "50G1"
        }
    
    on = [
        'Logic','Closing logic','Meas Delta','Meas I',
        'Meas Neutral I','Measurement Seq',
        'Ground recllogic','Phase recllogic'
        ]
    off =[
        '50A','50B','50C','50G1','50G2','50N1','50N2',
        '50P1','50P2','50P3','50P4','50P5','50P6',
        '50Q1','50Q2','51G1', '51N1','51P1','51P2','51Q1','51Q2'
        ]
    
    slot_obj = dict_SEL551[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if func in ("51P","51N","51G"):
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50N","50G","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_SEL751(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_SEL751 = {
        "51P":"51P1", 
        "51N":"51N1",
        "51G":"51G1",
        "50P": "50P1",
        "50N": "50N1",
        "50G": "50G1",
        "SEF": "50G1"
        }
    
    on = [
        'Meas Freq','Logic','Closing Logic','Sup logic',
        'Meas Delta','Meas Neutral I','MeasU-I','Measurement Seq',
        'Ground Reclosing','Negative seq. Reclosing',
        'Neutral Reclosing','Phase Reclosing'
        ]
    off =[
        '81D1','81D2','81D3','81D4','81D5','81D6',
        '81R1','81R2','81R3','81R4','50G1','50G2','50G3','50G4',
        '50N1','50N2','50N3','50N4','50P1','50P2','50P3','50P4',
        '50Q1','50Q2','50Q3','50Q4','81R I sup','51A','51B','51C',
        '51G1','51G2','51N1','51N2','51P1','51P2','51Q',
        '27P1','27P2','27PP1','27PP2','59G1','59G2','59P1','59P2',
        '59PP1','59PP2','59Q1','59Q2','81R V sup'
        ]
    
    slot_obj = dict_SEL751[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if '51' in func:
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    elif '50' in func or 'SEF' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_Form6(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_F6 = {
        "51P":["Phase min trip","Phase TCC1"], 
        "51P2":["Phase min trip","Phase TCC2"], 
        "51P3":["Phase min trip","Phase TCC3"], 
        "51P4":["Phase min trip","Phase TCC4"], 
        "51G":["Ground min trip", "Ground TCC1"],
        "51G2":["Ground min trip", "Ground TCC2"],
        "51G3":["Ground min trip", "Ground TCC3"],
        "51G4":["Ground min trip", "Ground TCC4"],
        "50P":["Phase HC 1"] ,
        "50P2":["Phase HC 2"] ,
        "50P3":["Phase HC 3"] ,
        "50P4":["Phase HC 4"] ,
        "50G":["Ground HC 1"],
        "50G2":["Ground HC 2"],
        "50G3":["Ground HC 3"],
        "50G4":["Ground HC 4"],
        "SEF":["Sensitive Ground"]
        }
    
    on = [
        'Closing Logic','Ground Output Logic','Ground recllogic',
        'HCblocklogic1','HCblocklogic10','HCblocklogic11','HCblocklogic12',
        'HCblocklogic2','HCblocklogic3','HCblocklogic4','HCblocklogic5',
        'HCblocklogic6','HCblocklogic7','HCblocklogic8','HCblocklogic9',
        'Negative seq Output Logic','Phase 0 current detector',
        'Phase output Logic','Phase recllogic','SEF recllogic','StartLogic',
        'V&F Output Logic',
        ]
    off = [
        'Cold Load Ground HC','Cold Load Ground HC Lockout',
        'Cold Load Phase HC','Cold Load Phase HC Lockout','Cold Load Q HC',
        'Cold Load QHC Lockout','Dir Ground','Dir phase',
        'Ground 0 current detector','Ground ColdLoadTCC',
        'Ground FTDTCC','Ground HC 1','Ground HC 2','Ground HC 3',
        'Ground HC 4','Ground HC lockout','Ground min trip',
        'Ground TCC1','Ground TCC2','Ground TCC3','Ground TCC4',
        'Negative seq min trip','Overfrequency 1','Overfrequency 2',
        'Overfrequency alarm','Overvoltage 1p','Overvoltage 3p',
        'Overvoltage alarm','Phase ColdLoadTCC','Phase FTDTCC',
        'Phase HC 1','Phase HC 2','Phase HC 3','Phase HC 4',
        'Phase HC lockout','Phase min trip',
        'Phase TCC1','Phase TCC2','Phase TCC3','Phase TCC4',
        'Q ColdLoadTCC','Q FTDTCC','Q HC 1','Q HC 2','Q HC 3','Q HC 4',
        'Q HC lockout','Q TCC1','Q TCC2','Q TCC3','Q TCC4',
        'Sensitive Ground','Underfrequency 1','Underfrequency 2',
        'Underfrequency alarm','Undervoltage 1p',
        'Undervoltage 3p','Undervoltage alarm',
        ]
    
    slot_obj = dict_F6[func]
    for slot in off:
        if slot not in slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot in slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
            
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    if '51' in func:
        minphase_obj = rele_obj.GetSlot(slot_obj[0])
        minphase_obj.Ipsetr = pickup 
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if str(int(curva)) in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break   
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
            
        func_obj = rele_obj.GetSlot(slot_obj[1])
        func_obj.idir = dir_pwf
        func_obj.pcharac = curva_obj
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.Tpset = dial
        func_obj.Tadder = time
        func_obj.minresptime = 0
        check = 1
    elif '50' in func or 'SEF' in func:
        func_obj = rele_obj.GetSlot(slot_obj[0])
        func_obj.Ipsetr = pickup 
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_Form5(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_F5 = {
        "51P":["Phase TCC1"],
        "51P2":["Phase TCC2"],
        "51P3":["Phase TCC3"],
        "51P4":["Phase TCC4"],
        "51G":["Ground TCC1"],
        "51G2":["Ground TCC2"],
        "51G3":["Ground TCC3"],
        "51G4":["Ground TCC4"],
        "50P":["Phase HC"] ,
        "50G":["Ground HC"],
        "SEF":["Sensitive Ground"]
        }
    
    on = [
        'Closing Logic','Ground recllogic', 'Output Logic',
        'Phase recllogic','SEF recllogic'
        ]
    off = [
        'Cold Load Ground HC Lockout','Cold Load Phase HC Lockout',
        'Dir 1Ph','Ground ColdLoadTCC','Ground FTDTCC','Ground HC',
        'Ground HC lockout','Ground TCC1','Ground TCC2',
        'Ground TCC3','Ground TCC4','Ground threshold',
        'Phase ColdLoadTCC','Phase FTDTCC','Phase HC',
        'Phase HC lockout','Phase TCC1','Phase TCC2','Phase TCC3',
        'Phase TCC4','Phase threshold','Sensitive Ground'
        ]
    
    slot_obj = dict_F5[func]
    for slot in off:
        if slot not in slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot in slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
       
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    if '51' in func:
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if str(int(curva)) in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break   
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj = rele_obj.GetSlot(slot_obj[0])
        func_obj.idir = dir_pwf
        func_obj.pcharac = curva_obj
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.Tpset = dial
        func_obj.Tadder = time
        func_obj.minresptime = 0
        check = 1
    elif '50' in func or 'SEF' in func:
        func_obj = rele_obj.GetSlot(slot_obj[0])
        func_obj.Ipsetr = pickup 
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_Form4C(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    on = [
        'Output Logic','Closing Logic',
        'Ground recllogic','Phase recllogic',
        ]
    off = [
        'Ground 0 current detector','Ground HC','Ground HC Lockout',
        'Ground threshold','Phase 0 current detector',
        'Phase HC','Phase HC Lockout','Phase threshold',
        'Sensitive Ground',
        'Ground TCC1','Ground TCC2','Phase TCC1','Phase TCC2',
        ]
    
    dict_F4 = {
        "51P":["Phase threshold","Phase TCC1"], 
        "51P2":["Phase threshold","Phase TCC2"], 
        "51G":["Ground threshold", "Ground TCC1"],
        "51G2":["Ground threshold", "Ground TCC2"],
        "50P":["Phase HC"] ,
        "50G":["Ground HC"], 
        "SEF":["Sensitive Ground"],
        }

    slot_obj = dict_F4[func]
    for slot in off:
        if slot not in slot_obj and rele_obj.GetSlot(slot).outserv != 1:
            rele_obj.GetSlot(slot).outserv = 1
        elif slot in slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    # if  func in ("51P","51N","51G"):
    if '51' in func:
        minphase_obj = rele_obj.GetSlot(slot_obj[0])
        minphase_obj.Ipsetr = pickup   
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if str(int(curva)) in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj = rele_obj.GetSlot(slot_obj[1])
        func_obj.idir = dir_pwf
        func_obj.pcharac = curva_obj
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.Tpset = dial
        func_obj.Tadder = time
        func_obj.minresptime = 0
        check = 1
    elif '50' in func or 'SEF' in func: 
        func_obj = rele_obj.GetSlot(slot_obj[0])
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        check = 1
    return check

def ajustar_GED60(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_GED60 = {
        "51P":"Phase Toc 1", 
        "51P2":"Phase Toc 2", 
        "51N":"Neutral Toc 1",
        "51N2":"Neutral Toc 2",
        "51G": "Ground Toc 1",
        "51G2": "Ground Toc 2",
        "50P": "Phase Ioc 1",
        "50P2": "Phase Ioc 2",
        "50N": "Neutral Ioc 1",
        "50N2": "Neutral Ioc 2",
        "50G": 'Ground Ioc 1',
        "50G2": 'Ground Ioc 1',
        }
                   
    on = [
        'Overcurrent elements (F50 - F51 - F46)',
        ]
    off =[
        'Ground Distance elements (F21)','Phase Distance elements (F21)',
        'Voltage elements (F27 - F59)',
        ]
    
    
    #Cambio de nombre
    slot_obj = "Overcurrent elements (F50 - F51 - F46)"
    rename_rele = rele_obj.loc_name
    if rele_obj.GetSlot(slot_obj):
        rele_obj.GetSlot(slot_obj).loc_name = rename_rele
    
    ### Apagar bloques de funciones de relès
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    # Encender/Apagar bloques de sobrecorriente  
    relFunc_obj = rele_obj.GetSlot(slot_obj)
    off =[
        'DirGround 1', 'DirGround 2', 'DirNegSeq 1', 'DirNegSeq 2', 
        'DirNeutral 1', 'DirNeutral 2', 'DirPhase 1', 'DirPhase 2',
        'Ground Ioc 1', 'Ground Ioc 2',
        'Negative sequence Ioc 1', 'Negative sequence Ioc 2',
        'Neutral Ioc 1', 'Neutral Ioc 2', 'Phase Ioc 1', 'Phase Ioc 2',
        'Ground Toc 1', 'Ground Toc 2',
        'Negative sequence Toc 1', 'Negative sequence Toc 2',
        'Neutral Toc 1', 'Neutral Toc 2', 'Phase Toc 1', 'Phase Toc 2'
        ]

    slot_obj = dict_GED60[func]
    for slot in off:
        if slot != slot_obj and relFunc_obj.GetSlot(slot).outserv != 1:    
            relFunc_obj.GetSlot(slot).outserv = 1
        elif slot in slot_obj and relFunc_obj.GetSlot(slot).outserv == 1:
            relFunc_obj.GetSlot(slot).outserv = 0
    
    func_obj = relFunc_obj.GetSlot(slot_obj)
    
    if func in ("51P", "51P2", "51N", "51N2", "51G", "51G2"):
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P", "50P2", "50N", "50N2", "50G", "50G2"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_GEF60(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_relfunc = {
        "51P": "Phase overcurrent elements",
        "51N": "Neutral overcurrent elements",
        "51G": "Ground Overcurrent elements"
        }
    
    dict_GEF60 = {
        "51P":"Phase Toc 1", 
        "51N":'Neutral Toc 1',
        "51G":'Ground Toc 1',
        "50P": "Phase Ioc 1",
        "50N": 'Neutral Ioc 1',
        "50G": 'Ground Ioc 1'
        }
    
    off_relfunc = ['Frequency elements (F81)','Ground Overcurrent elements','Load Encroachment','Negative sequence Overcurrent elements','Neutral overcurrent elements','Phase overcurrent elements','Voltage elements (F27 - F59)','Output Logic']
    
    ## Se apagan los elementos de relé para las funciones
    slot_obj = dict_relfunc[func]
    
    for slot in off_relfunc:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    if func in ["51P", "50P"] and rele_obj.GetSlot('Phase overcurrent elements'):
        rele_obj.GetSlot('Phase overcurrent elements').loc_name = rele_obj.loc_name
    elif func in ["51N", "50N"] and rele_obj.GetSlot('Neutral overcurrent elements'):
        rele_obj.GetSlot('Neutral overcurrent elements').loc_name = rele_obj.loc_name
    elif func in ["51G", "50G"] and rele_obj.GetSlot('Ground Overcurrent elements'):
        rele_obj.GetSlot('Neutral overcurrent elements').loc_name = rele_obj.loc_name
        
    ## Se apagan las funciones para cada tipo de relé
    
    relfunc = dict_relfunc[func]
    relfunc_obj = rele_obj.GetSlot(relfunc)
    if func == '51P' or func == '50P':
        on = ['Const','DirPhase Dir1 Source','DirPhase Dir2 Source','Output Logic','Phase Ioc1 Source','Phase Ioc2 Source',
              'Phase Toc1 Source/Input','Phase Toc2 Source/Input','V restraint 1','V restraint 2']
        off =['DirPhase 1','DirPhase 2','Phase Ioc 1','Phase Ioc 2','Phase Toc 1','Phase Toc 2']
    
    elif func == '51N' or func == '50N':
        on = ['Const','DirNeutral 1 K In','DirNeutral 2 K In','DirNeutralSeq Dir1 Source','DirNeutralSeq Dir2 Source',
              'Neutral Ioc1 Source','Neutral Ioc2 Source','Neutral Toc1 Source/Input','Neutral Toc2 Source/Input','Output Logic']
        off =['DirNeutral 1 Fwd','DirNeutral 1 Rev','DirNeutral 2 Fwd','DirNeutral 2 Rev',
              'Neutral Ioc 1','Neutral Ioc 2','Neutral Toc 1','Neutral Toc 2']
    
    elif func == '51G' or func == '50G':
        on = ['Const','Ground Ioc1 Source/Input','Ground Ioc2 Source/Input','Ground Toc1 Source/Input','Ground Toc2 Source/Input','Output Logic']
        off =['Ground Ioc 1','Ground Ioc 2','Ground Toc 1','Ground Toc 2']
    
    ## 
    slot_obj = dict_GEF60[func]
    for slot in off:
        if slot != slot_obj and relfunc_obj.GetSlot(slot).outserv != 1:    
            relfunc_obj.GetSlot(slot).outserv = 1
        elif slot in slot_obj and relfunc_obj.GetSlot(slot).outserv == 1:
            relfunc_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        relfunc_obj.GetSlot(slot).outserv = 0
        
    func_obj = relfunc_obj.GetSlot(slot_obj)
    if func in ("51P", "51N", "51G"):
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50N","50G"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    print('RELÉ TYPE "GE UR F60" CON PROBLEMAS EN LA MODELACIÓN - SE RECOMIENDA CAMBIAR EL TYPE')
    return check


def ajustar_REF615(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_REF615 = {
        "51P": "51P-1(1)", 
        "51N": "51N-1(1)",
        "51G": "51N-1(1)",
        "50P": "50P/51P(1)",
        "50N": "50N-51N",
        "50G": "50N-51N",
        "SEF": "50N-51N",
                   }
    on = [
        'Dir Earth','Dir phase','Min I 46 logic','Trip Logic',
        'Closing Logic','Logic block 50N','Logic block 50P',
        'Logic block 51N','Logic block 51P1','Logic block 51P2',
        'Measure Ph','Measure Seq'
        ]
    off = [
        '27 (1)','27 (2)','27 (3)','59 (1)','59 (2)','59 (3)',
        '46 Min I A','46 Min I B','46 Min I C','46PD','50N-51N',
        '50P/51P(1)','50P/51P(2)','79','46(1)','46(2)','49F',
        '51N-1(1)','51N-1(2)','51N-2(1)','51N-2(2)','51P-1(1)',
        '51P-1(2)','51P-2(1)','51P-2(2)','67-1(1)','67-1(2)',
        '67-2','67N-1(1)','67N-1(2)','67N-2','47 O-','47 U+',
        '59 G (1)','59 G (2)','59 G (3)'
        ]
    
    slot_obj = dict_REF615[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    func_obj = rele_obj.GetSlot(slot_obj)
    if func in ("51P","51N","51G"):
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50N","50G","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check
    



def ajustar_P43x(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_P43x = {
        "51P":"IDMT P", 
        "51N":"IDMT N",
        "50P": "I>",
        "50N": "IN>",
        "51G": "IDMT N",
        "50G": 'IN>'
        }
                   
    on = [
        'Measurement Frequency','Measurement','Measurement Delta',
        'Measurement Neutral','Measurement Sequence','Overcurrent',
        'Signal Connected', 'Signal Logic',
        ]
    off =[
        'Distance Circular','Distance Polygonal',
        'Frequency','Overcurrent','Voltage',
        ]
    
    
    #Cambio de nombre 
    slot_obj = "Overcurrent"
    rename_rele = rele_obj.loc_name
    if rele_obj.GetSlot(slot_obj):
        rele_obj.GetSlot(slot_obj).loc_name = rename_rele
    
    ### Apagar bloques de funciones de relès
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    
    # Encender/Apagar bloques de sobrecorriente  
    relFunc_obj = rele_obj.GetSlot(slot_obj)
    on = [
        'Trip','Trip N','Trip P','Trip neg'
        ]
    off =[
        'Directional N','Directional P',
        'I>','I>>','I>>>','I>>>>',
        'IDMT KI N','IDMT KI P','IDMT KI neg',
        'IN>','IN>>','IN>>>','IN>>>>',
        'Ineg>','Ineg>>','Ineg>>>','Ineg>>>>',
        'IDMT N','IDMT P','IDMT neg'
        ]
    
    slot_obj = dict_P43x[func]
    for slot in off:
        if slot != slot_obj and relFunc_obj.GetSlot(slot).outserv != 1:    
            relFunc_obj.GetSlot(slot).outserv = 1
        elif slot in slot_obj and relFunc_obj.GetSlot(slot).outserv == 1:
            relFunc_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        relFunc_obj.GetSlot(slot).outserv = 0
        
    func_obj = relFunc_obj.GetSlot(slot_obj)
    
    
    if func in ("51P", "51N", "51G"):
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        func_obj.udeftmin = 0 # Se agrega este parámetro oculto con el Min.Time (s)
        check = 1
    if func in ("50P","50N","50G","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
        
    return check

def ajustar_7SA513(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_7SA513 = {
        "51P":"I>", 
        "51N":"High resistence IE>",
        "51G":"High resistence IE>",
        "50P": "I>>",
        "50N": "IE>>",
        "50G": "IE>>",
        "SEF": "IE>>"
        }
    
    on = [
        'Poladder', 'Logic', 'Closing Logic',
        ]
    off =[
        'I>>', 'IE>>', 'Reclosing', 'I>', 'High resistence IE>', 'Dir-Z',
        'Z1', 'Z2', 'Z3', 'Z1b', 'ZT1', 'ZT2', 'ZT3', 'ZT4', 'T5', 'ZT1b',
        'Fuse failure voltage threshold',
        ]
    
    slot_obj = dict_7SA513[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if '51' in func:
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    elif '50' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_7SJ62_2018(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_7SJ62_2018 = {
        "51P":"Ip 51", 
        "51N":"Iep 51N",
        "50P": "I> 50_1",
        "50P2": "I>> 50_2",
        "50N": "Ie> 50N_1",
        "50N2": "Ie>> 50N_2",
        }
    
    on = [
        'Logic',
        ]
    off =[
        'Dir EF', 'Dir OC', 'I2> 46_1', 'I2>> 46_2', 'I> 50_1', 
        'I> 67_1', 'I>> 50_2', 'I>> 67_2', 'Ie> 50N_1', 'Ie> 67N_1', 
        'Ie>> 50N_2', 'Ie>> 67N_2', 'I2p 46 TOC', 'Iep 51N', 'Iep 67N TOC',
        'Ip 51', 'Ip 67 TOC', 'Overload 49', 
        'U< 27_1', 'U<< 27_2', 'U> 59_1', 'U>> 59_2',
        ]
    
    slot_obj = dict_7SJ62_2018[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if '51' in func:
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    elif '50' in func or 'SEF' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_7SJ62_2022(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_7SJ62_2022 = {
        "51P":"51", 
        "51N":"51N",
        "50P": "50-1",
        "50P2": "50-2",
        "50P3": "50-2",
        "50N" : "50N-1",
        "50N2": "50N-2",
        "50N3": "50N-3",
        }
                   
    on = [
        "Overcurrent",
        ]
    off =[
        'Directional overcurrent', 'Frequency 50Hz', 'Frequency 60Hz',
        'Negative sequence', 'Overcurrent', 'Voltage', 'Tripping logic',
        ]
    
    
    #Cambio de nombre
    slot_obj = "Overcurrent"
    rename_rele = rele_obj.loc_name
    if rele_obj.GetSlot(slot_obj):
        rele_obj.GetSlot(slot_obj).loc_name = rename_rele
    
    ### Apagar bloques de funciones de relès
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    # Encender/Apagar bloques de sobrecorriente  
    relFunc_obj = rele_obj.GetSlot(slot_obj)
    
    on = [
        'Logic'
        ]
    off =[
        '50-1', '50-2', '50-3', '50N-1', '50N-2', '50N-3', '51', '51N'
        ]
    
    slot_obj = dict_7SJ62_2022[func]
    for slot in off:
        if slot != slot_obj and relFunc_obj.GetSlot(slot).outserv != 1:    
            relFunc_obj.GetSlot(slot).outserv = 1
        elif slot in slot_obj and relFunc_obj.GetSlot(slot).outserv == 1:
            relFunc_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        relFunc_obj.GetSlot(slot).outserv = 0
        
    func_obj = relFunc_obj.GetSlot(slot_obj)
    
    if '51' in func:
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    elif '50' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check


def ajustar_Generic50N51N(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_Generic50N51N = {
        "51N":"Ig>", 
        "51G":"Ig>",
        "50N": "Ig>>",
        "50G": "Ig>>",
        "SEF": "Ig>>",
        "50N2": "Ig>>",
        "50G2": "Ig>>>",
        }
    
    on = [
        'Output Logic', 'Measurement',
        ]
    off =[
        'Ig>>', 'Ig>>>', 'Ig>',
        ]
    
    slot_obj = dict_Generic50N51N[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if func in ("51N","51G"):
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50N","50G","50N2","50G2","SEF"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_Generic50P51P(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_Generic50P51P = {
        "51P":"I>", 
        "51P2":"I>>",
        "50P": "I>>>",
        "50P2": "I>>>>",
        }
    
    on = [
        'Output Logic', 'Measurement',
        ]
    off =[
        'I>', 'I>>', 'I>>>', 'I>>>>',
        ]
    
    slot_obj = dict_Generic50P51P[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if func in ("51P","51P2"):
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if func in ("50P","50P2"):
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_7SJ512(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_ = {
        "50P":"I>", 
        "50P2":"I>>",
        "51P":"Ip",
        "50N": "IE>",
        "50N2": "IE>>",
        "51N": "IEp",
        }
    
    on = [
        'Trip Logic',
        ]
    off =[
        'Direction Earth', 'Direction Phase', 'I>', 'I> dir',
        'I>>', 'IE>', 'IE> dir', 'IE>>', 'IEp', 'IEp dir', 'Ip', 'Ip dir'
        ]
    
    slot_obj = dict_[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if '51' in func:
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    elif '50' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_7UT512(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_ = {
        "50P":"I>", 
        "50P2":"I>>",
        "51P":"Iph>",
        }
    
    on = [
        'Logic', 'n. Harmon'
        ]
    off =[
        'Differential', 'Wd_1 Adapt', 'Wd_2 Adapt', 'I>', 'I>>',
        'Tank leakage prot', 'Iph>', 'Thermal overload'
        ]
    
    slot_obj = dict_[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if '51' in func:
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    elif '50' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_UT6xx(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_ = {
        "51P":"Ip", 
        "50P": "I>",
        "50P2": "I>>",
        "51N":"3I0p", 
        "50N": "3I0>",
        "50N2": "3I0>>",
        "51G":"IEp",
        "50G": "IE>",
        "50G2": "IE>>",
        }
                   
    on = [
        'Logic', 'REF Irestrain',
        ]
    off =[
        'Overcurrent', 'Voltage and Frequency', 'Diff.Prot.', 'REF Prot.',
        'Wd_1 Adapt', 'Wd_2 Adapt', 'Wd_3 Adapt',
        'Wd_4 Adapt', 'Wd_5 Adapt', 'Wd_6 Adapt',
        ]
    
    
    #Cambio de nombre
    slot_obj = "Overcurrent"
    rename_rele = rele_obj.loc_name
    if rele_obj.GetSlot(slot_obj):
        rele_obj.GetSlot(slot_obj).loc_name = rename_rele
    
    ### Apagar bloques de funciones de relès
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    # Encender/Apagar bloques de sobrecorriente  
    relFunc_obj = rele_obj.GetSlot(slot_obj)
    off =[
        '1Phase I>', '1Phase I>>',
        '3I0>', '3I0>>', 'I2>', 'I2>>',
        'I>', 'I>>', 'IE>', 'IE>>',
        '3I0p', 'I2p', 'IEp', 'Ip', 'Thermal overload'
        ]
    slot_obj = dict_[func]
    for slot in off:
        if slot != slot_obj and relFunc_obj.GetSlot(slot).outserv != 1:    
            relFunc_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and relFunc_obj.GetSlot(slot).outserv == 1:
            relFunc_obj.GetSlot(slot).outserv = 0
    
    func_obj = relFunc_obj.GetSlot(slot_obj)
    
    if '51' in func:
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if '50' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_7SJ63(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_ = {
        "51P":"51", 
        "50P": "50-1",
        "50P2": "50-2",
        "51N":"51N", 
        "50N": "50N-1",
        "50N2": "50N-2",
        }
                   
    on = [
        'Tripping logic'
        ]
    off =[
        'Directional overcurrent', 'Frequency 50Hz', 'Frequency 60Hz',
        'Negative sequence', 'Overcurrent', 'Voltage'
        ]
    
    
    #Cambio de nombre
    slot_obj = "Overcurrent"
    rename_rele = rele_obj.loc_name
    if rele_obj.GetSlot(slot_obj):
        rele_obj.GetSlot(slot_obj).loc_name = rename_rele
    
    ### Apagar bloques de funciones de relès
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    # Encender/Apagar bloques de sobrecorriente  
    relFunc_obj = rele_obj.GetSlot(slot_obj)
    
    on = [
        'Logic',
        ]
    off =[
        '50-1', '50-2', '50N-1', '50N-2', '51', '51N'
        ]
    slot_obj = dict_[func]
    for slot in off:
        if slot != slot_obj and relFunc_obj.GetSlot(slot).outserv != 1:    
            relFunc_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and relFunc_obj.GetSlot(slot).outserv == 1:
            relFunc_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        relFunc_obj.GetSlot(slot).outserv = 0
        
    func_obj = relFunc_obj.GetSlot(slot_obj)
    
    if '51' in func:
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if '50' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check


def ajustar_F650(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_ = {
        "50P":"50PH", 
        "51P":"51PH",
        "50N": "50N",
        "51N": "51N",
        "50G": "50G",
        "51G": "51G",
        "SEF": "50SG",
        }
    
    on = [
        'Logic', 'Volt_Restr', 'Closing Logic'
        ]
    off =[
        'DirGround', 'DirNegSeq', 'DirNeutral',
        'DirPhase', 'DirSensitiveGround',
        '81O', '81U', '46',
        '50G', '50IG', '50N', '50PH', '50PL', '50SG',
        'Reclosing', '49',
        '51G', '51N', '51PH', '51PL', '51SG',
        '27P', '59NH', '59NL', '59P', '74'
        ]
    
    slot_obj = dict_[func]
    
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
        
    func_obj = rele_obj.GetSlot(slot_obj)
    if '51' in func:
        curva_obj = None
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    elif '50' in func or 'SEF' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check

def ajustar_7SD610(rele_obj,func,pickup,curva,dial,time,dir_pwf,app):
    check = 0
    dict_ = {
        "51P":"Ip>", 
        "50P": "Iph>",
        "50P2": "Iph>>",
        "51N":"3I0p", 
        "50N": "3I0>",
        "50N2": "3I0>>",
        }
                   
    on = [
        'Trip Logic', 'Signal Connect'
        ]
    off =[
        'Differential', 'Overcurrent',
        ]
    
    
    #Cambio de nombre
    slot_obj = "Overcurrent"
    rename_rele = rele_obj.loc_name
    if rele_obj.GetSlot(slot_obj):
        rele_obj.GetSlot(slot_obj).loc_name = rename_rele
    
    ### Apagar bloques de funciones de relès
    for slot in off:
        if slot != slot_obj and rele_obj.GetSlot(slot).outserv != 1:    
            rele_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and rele_obj.GetSlot(slot).outserv == 1:
            rele_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        rele_obj.GetSlot(slot).outserv = 0
    
    # Encender/Apagar bloques de sobrecorriente  
    relFunc_obj = rele_obj.GetSlot(slot_obj)
    
    on = [
        'Emergency Only', 'Trip', 'Trip Earth', 'Trip Phase',
        ]
    off =[
        'Directional 3I0', 'Directional Phase',
        '3I0>', '3I0> Dir', '3I0>>', 'Iph>', 'Iph> Dir', 'Iph>>',
        '3I0p', '3I0p Dir', 'Ip>', 'Ip> Dir',
        ]
    
    slot_obj = dict_[func]
    for slot in off:
        if slot != slot_obj and relFunc_obj.GetSlot(slot).outserv != 1:    
            relFunc_obj.GetSlot(slot).outserv = 1
        elif slot == slot_obj and relFunc_obj.GetSlot(slot).outserv == 1:
            relFunc_obj.GetSlot(slot).outserv = 0
    
    for slot in on:
        relFunc_obj.GetSlot(slot).outserv = 0
        
    func_obj = relFunc_obj.GetSlot(slot_obj)
    
    if '51' in func:
        for c in rele_obj.typ_id.GetContents("Characteristics")[0].GetContents():
            curva_obj = None
            if curva in c.loc_name and 'reset' not in c.loc_name:
                curva_obj = c
                curva_obj.imin = 1.05
                curva_obj.tmin = 0.0000001
                curva_obj.rudeftmin = str(0)
                curva_obj.rTp = "0.0-9999;0.0001"
                break
        ## Alerta en caso que la curva no se encuentre en el type
        if not curva_obj:
            raise ValueError(f'La curva "{curva}" no se encuentra dentro de las características del relé: '
                             f'{rele_obj.loc_name} - Type: {rele_obj.typ_id.loc_name}. ' 
                              'Se debe ingresar la curva dentro del Type del relé '
                              'y/o ingresar correctamente la curva en la Matriz de Entrada')
        func_obj.idir = dir_pwf
        func_obj.Ipsetr = pickup
        func_obj.ModFrame = 1
        func_obj.pcharac = curva_obj
        func_obj.Tpset = dial
        func_obj.Tadder = time
        check = 1
    if '50' in func:
        func_obj.Ipsetr = pickup
        func_obj.Tset = time
        func_obj.idir = dir_pwf
        check = 1
    return check