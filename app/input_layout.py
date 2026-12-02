"""Entrada unificada de objetos y costos indirectos; adaptador del motor numerico existente."""
from __future__ import annotations

from .constants import SHEET_SPECS


def registros(wb, nombre):
    if nombre not in wb.sheetnames:
        return []
    filas = list(wb[nombre].values)
    return [dict(zip(filas[0], f)) for f in filas[1:] if any(v is not None for v in f)]


def poner(wb, nombre, columnas, filas):
    if nombre in wb.sheetnames:
        del wb[nombre]
    ws = wb.create_sheet(nombre)
    ws.append(columnas)
    for f in filas:
        ws.append([f.get(c) for c in columnas])
    return ws


CI_COLUMNAS = ['elemento_costo_id','categoria','codigo_recurso','descripcion','cantidad','costo_unitario_soles',
               'importe_soles','actividad_id_destino','inductor','fuente_cuadro','fuente','observacion']


def hoja_origen(wb, hoja):
    if not getattr(wb,'_origen_unificado',False): return hoja
    if hoja=='Ordenes_Trabajo': return 'Objetos_Costo'
    if hoja in ('costo_otros_recursos(CI)','Soporte_Mantenimiento(CI)','Soporte_Control_Calidad(CI)','Soporte_Ingenieria(CI)'): return 'Costos_Indirectos'
    if hoja in ('EC_AC_Inductores','Soporte_CC_ING_Inductores'): return 'Inductores_CI_AC'
    if hoja.startswith('AC_OT_'): return 'AC_OC_Pesos'
    return hoja


def costos_unificados(wb):
    filas = []
    for f in registros(wb,'costo_otros_recursos(CI)'):
        filas.append(dict(f, categoria='Otros recursos',descripcion=f['nombre_recurso'],inductor=f['inductor_recurso']))
    for f in registros(wb,'Soporte_Mantenimiento(CI)'):
        filas.append(dict(f, elemento_costo_id=f['soporte_item_id'],categoria='Mantenimiento',codigo_recurso=f['equipo_codigo'],
                          descripcion=f['equipo_descripcion'],cantidad=1,costo_unitario_soles=f['costo_equipo_soles'],
                          importe_soles=f['costo_equipo_soles'],inductor='Equipo atendido (asignacion directa)'))
    for hoja,categoria,desc in [('Soporte_Control_Calidad(CI)','Control de calidad','prueba_laboratorio'),
                                ('Soporte_Ingenieria(CI)','Ingenieria y desarrollo','tipo_plano')]:
        for f in registros(wb,hoja):
            filas.append(dict(f,elemento_costo_id=f['soporte_item_id'],categoria=categoria,descripcion=f[desc],
                              inductor='Participacion por actividad del cuadro 12',
                              importe_soles=(f.get('cantidad') or 0)*(f.get('costo_unitario_soles') or 0)))
    return filas


def normalizar(wb):
    """Solo se modifica la copia en memoria. Se aceptan tambien los maestros anteriores."""
    requeridas={
        'Costos_Indirectos':['elemento_costo_id','categoria','descripcion','cantidad','costo_unitario_soles','importe_soles','actividad_id_destino','inductor'],
        'Inductores_CI_AC':['elemento_costo_id','actividad_id','inductor','porcentaje_inductor'],
        'AC_OC_Pesos':['actividad_id','objeto_costo_id','porcentaje_inductor','ruta'],
    }
    for hoja,columnas in requeridas.items():
        if hoja not in wb.sheetnames:
            if hoja=='Inductores_CI_AC' and 'Costos_Indirectos' in wb.sheetnames:
                raise ValueError('Falta la hoja obligatoria Inductores_CI_AC.')
            continue
        cabeceras=list(next(wb[hoja].values))
        faltantes=[c for c in columnas if c not in cabeceras]
        if faltantes:
            raise ValueError(f"{hoja}: faltan columnas obligatorias: {', '.join(faltantes)}.")
    for i,f in enumerate(registros(wb,'Costos_Indirectos'),2):
        if f['categoria'] not in ('Otros recursos','Mantenimiento','Control de calidad','Ingenieria y desarrollo'):
            raise ValueError(f"Costos_Indirectos, fila {i}: categoria no reconocida: {f['categoria']}.")
    for i,f in enumerate(registros(wb,'AC_OC_Pesos'),2):
        if f['ruta'] not in ('Produccion','Soporte'):
            raise ValueError(f"AC_OC_Pesos, fila {i}: la ruta debe ser Produccion o Soporte.")
    if 'AC_OC_Pesos' in wb.sheetnames:
        pesos=registros(wb,'AC_OC_Pesos')
        for ruta,hoja in [('Produccion','AC_OT_Pesos_Produccion'),('Soporte','AC_OT_Pesos_Soporte')]:
            poner(wb,hoja,SHEET_SPECS[hoja],[dict(f,ot_id=f['objeto_costo_id']) for f in pesos if f['ruta']==ruta])
    for hoja in ('Ventas','Servicios_Directos'):
        datos=registros(wb,hoja)
        if hoja == 'Ventas':
            for f in datos:
                cantidad=f.get('cantidad_vendida')
                precio=f.get('valor_venta_unitario_soles')
                total=f.get('ventas_netas_soles')
                # La aplicacion completa la relacion; no depende de formulas ni caches de Excel.
                if precio is None and cantidad and total is not None:
                    f['valor_venta_unitario_soles']=total/cantidad
                elif total is None and precio is not None and cantidad is not None:
                    f['ventas_netas_soles']=cantidad*precio
        if datos and 'ot_id' not in datos[0] and 'objeto_costo_id' in datos[0]:
            poner(wb,hoja,list(dict.fromkeys(SHEET_SPECS[hoja]+list(datos[0]))),[dict(f,ot_id=f['objeto_costo_id']) for f in datos])
        elif datos and hoja == 'Ventas':
            poner(wb,hoja,list(datos[0]),datos)
    if 'Ordenes_Trabajo' not in wb.sheetnames and 'Objetos_Costo' in wb.sheetnames:
        objetos = registros(wb,'Objetos_Costo')
        if objetos and 'cantidad_producida' in objetos[0]:
            poner(wb,'Ordenes_Trabajo',SHEET_SPECS['Ordenes_Trabajo'],[
                dict(f,ot_id=f['objeto_costo_id'],codigo_ot=f['descripcion_producto'],descripcion_ot=f['descripcion_producto']) for f in objetos])
    if 'Costos_Indirectos' not in wb.sheetnames:
        return wb
    filas = registros(wb,'Costos_Indirectos')
    wb._origen_unificado = True
    acts = {f['actividad_id']:f for f in registros(wb,'Actividades')}
    for f in filas:
        if f['categoria']=='Mantenimiento' and f.get('actividad_id_destino') not in acts:
            raise ValueError(f"Costos_Indirectos: mantenimiento {f['elemento_costo_id']} tiene una actividad destino inexistente.")
    otros = [dict(f,nombre_recurso=f['descripcion'],inductor_recurso=f['inductor'],clasificacion='CI',tipo='Indirecto')
             for f in filas if f['categoria']=='Otros recursos']
    poner(wb,'costo_otros_recursos(CI)',SHEET_SPECS['costo_otros_recursos(CI)'],otros)
    for hoja,categoria,desc in [('Soporte_Mantenimiento(CI)','Mantenimiento','equipo_descripcion'),
                               ('Soporte_Control_Calidad(CI)','Control de calidad','prueba_laboratorio'),
                               ('Soporte_Ingenieria(CI)','Ingenieria y desarrollo','tipo_plano')]:
        datos=[]
        for f in filas:
            if f['categoria']!=categoria: continue
            a=acts.get(f.get('actividad_id_destino'),{})
            datos.append(dict(f,soporte_item_id=f['elemento_costo_id'],proceso_soporte=categoria,
                              equipo_codigo=f.get('codigo_recurso'),codigo_actividad_destino=a.get('codigo_actividad'),
                              costo_equipo_soles=f['importe_soles'],**{desc:f['descripcion']}))
        poner(wb,hoja,SHEET_SPECS[hoja],datos)
    pesos=registros(wb,'Inductores_CI_AC')
    fuente_otros={f['elemento_costo_id']:f for f in otros}
    mantenimiento={f['elemento_costo_id']:f for f in filas if f['categoria']=='Mantenimiento'}
    ec=[]; soporte=[]
    for f in pesos:
        if f['actividad_id'] not in acts:
            raise ValueError(f"Inductores_CI_AC: actividad inexistente {f['actividad_id']}.")
        a=acts[f['actividad_id']]
        if f['elemento_costo_id'] not in fuente_otros and f['elemento_costo_id'] not in mantenimiento and f['elemento_costo_id'] not in ('CONTROL_CALIDAD','INGENIERIA'):
            raise ValueError(f"Inductores_CI_AC: elemento de costo inexistente {f['elemento_costo_id']}.")
        if f['elemento_costo_id'] in mantenimiento:
            destino=mantenimiento[f['elemento_costo_id']]['actividad_id_destino']
            if f['actividad_id']!=destino or f['porcentaje_inductor']!=1:
                raise ValueError(f"Inductores_CI_AC: mantenimiento {f['elemento_costo_id']} debe asignarse al 100% a {destino}, como indica Costos_Indirectos.")
        if f['elemento_costo_id'] in fuente_otros:
            ec.append(dict(f,codigo_recurso=fuente_otros[f['elemento_costo_id']]['codigo_recurso'],
                           codigo_actividad=a['codigo_actividad'],nombre_actividad=a['nombre_actividad'],inductor_recurso=f['inductor']))
        elif f['elemento_costo_id'] in ('CONTROL_CALIDAD','INGENIERIA'):
            soporte.append(dict(f,proceso_soporte='Control de calidad' if f['elemento_costo_id']=='CONTROL_CALIDAD' else 'Ingenieria',
                                porcentaje_distribucion=f['porcentaje_inductor'],codigo_actividad=a['codigo_actividad'],
                                nombre_actividad=a['nombre_actividad'],base_distribucion=f['inductor']))
    poner(wb,'EC_AC_Inductores',SHEET_SPECS['EC_AC_Inductores'],ec)
    poner(wb,'Soporte_CC_ING_Inductores',SHEET_SPECS['Soporte_CC_ING_Inductores'],soporte)
    for hoja in ('Costos_Indirectos','Inductores_CI_AC','AC_OC_Pesos'):
        if hoja in wb.sheetnames: del wb[hoja]
    return wb
