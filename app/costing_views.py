"""Vistas academicas del modelo EC -> AC -> OC, sin modificar el motor de calculo."""
from __future__ import annotations


def filas(conn, tabla):
    orden=('(SELECT rowid FROM objetos_costo o WHERE o.objeto_costo_id=ordenes_trabajo.objeto_costo_id)'
           if tabla=='ordenes_trabajo' else 'rowid')
    return [dict(r) for r in conn.execute(f'SELECT * FROM "{tabla}" ORDER BY {orden}')]


def matrices(conn):
    h=filas(conn,'hoja_costos_ot')
    nombres={r['ot_id']:r['codigo_ot'] for r in h}
    acts=filas(conn,'actividad_total')
    an={r['actividad_id']:r['nombre_actividad'] for r in acts}
    inductores={r['elemento_costo_id']:r['inductor_recurso'] for r in filas(conn,'ec_ac_inductores')}
    grupos={}
    bases={}
    campos_base={'mod_actividad':'total_mod_soles','otros_recursos_ac_detalle':'importe_recurso_soles',
                 'soporte_control_calidad_ac':'costo_total_control_calidad','soporte_ingenieria_ac':'costo_total_ingenieria'}
    for tabla,importe,elemento,driver in [
        ('mod_actividad','costo_mod_ac','Personal directo / MOD','Tiempos estandar'),
        ('otros_recursos_ac_detalle','costo_recurso_ac',None,None),
        ('soporte_mantenimiento_ac','costo_mantenimiento_ac','Mantenimiento','Equipo atendido'),
        ('soporte_control_calidad_ac','costo_control_calidad_ac','Control de calidad','Participacion cuadro 12'),
        ('soporte_ingenieria_ac','costo_ingenieria_ac','Ingenieria y desarrollo','Participacion cuadro 12')]:
        for r in filas(conn,tabla):
            nombre=elemento or r['nombre_recurso']
            g=grupos.setdefault(nombre,{'Elemento':nombre,'Inductor':driver or inductores.get(r.get('elemento_costo_id'),'Distribucion EC-AC'),**{a:0.0 for a in an.values()}})
            g[an[r['actividad_id']]]+=r[importe] or 0
            if tabla in campos_base:
                # El costo de origen se repite en cada actividad: contar una vez por recurso.
                bases.setdefault(nombre,{})[r.get('elemento_costo_id') or tabla]=r.get(campos_base[tabla]) or 0
    p1=[]; pesos=[]
    for g in grupos.values():
        total=sum(g[a] for a in an.values())
        base=sum(bases[g['Elemento']].values()) if g['Elemento'] in bases else total
        p1.append({'Elemento':g['Elemento'],'Costo S/':base,'Inductor':g['Inductor'],**{a:g[a] for a in an.values()},'Total S/':total})
        pesos.append({'Elemento':g['Elemento'],'Costo S/':base,'Inductor':g['Inductor'],
                      **{a:(g[a]/base if base else 0) for a in an.values()},'Total':total/base if base else 0})
    p2=[]; p2pesos=[]
    for tabla,costo,asignado,ruta in [('produccion_ot_detalle','costo_conversion_ac','costo_conversion_ot','Conversion'),
                                    ('soporte_ot_detalle','costo_soporte_ac','costo_soporte_ot','Soporte')]:
        for act in acts:
            rs=[r for r in filas(conn,tabla) if r['actividad_id']==act['actividad_id']]
            vals={n:sum((r[asignado] or 0) for r in rs if r['ot_id']==o) for o,n in nombres.items()}
            base=rs[0][costo] if rs else 0
            pref={'Actividad':act['nombre_actividad'],'Componente':ruta,'Costo S/':base,'Inductor':'Participacion AC-OC'}
            p2.append({**pref,**vals,'Total S/':sum(vals.values())})
            participaciones={n:sum((r['peso_ac_ot'] or 0) for r in rs if r['ot_id']==o) for o,n in nombres.items()}
            p2pesos.append({**pref,**participaciones,'Total':sum(participaciones.values())})
    totales_p2=[{'Concepto':etiqueta,**{nombres[r['ot_id']]:fn(r) for r in h}} for etiqueta,fn in [
        ('Total asignado (MOD + CIF)',lambda r:r['mod_ot']+r['otros_recursos_ot']+r['costo_soporte_ot']),
        ('Costos indirectos (CIF, sin MOD)',lambda r:r['otros_recursos_ot']+r['costo_soporte_ot'])]]
    hoja=[]
    for etiqueta,fn in [('Cantidad producida',lambda r:r['cantidad_producida']),('CMD',lambda r:r['cmd_ot']),
                        ('MOD',lambda r:r['mod_ot']),('CSD',lambda r:r['csd_ot']),
                        ('CIF',lambda r:r['otros_recursos_ot']+r['costo_soporte_ot']),
                        ('Costo total',lambda r:r['costo_total_ot']),('Costo unitario',lambda r:r['costo_unitario_ot'])]:
        hoja.append({'Elemento':etiqueta,**{nombres[r['ot_id']]:fn(r) for r in h}})
    estado=[]
    es={r['ot_id']:r for r in filas(conn,'estado_resultados_ot')}
    for etiqueta,fn in [('Ventas netas',lambda r:es[r['ot_id']]['ventas_netas_soles']),
                        ('Costo de produccion vendido',lambda r:r['costo_total_ot']),
                        ('Margen bruto',lambda r:es[r['ot_id']]['ventas_netas_soles']-r['costo_total_ot']),
                        ('Margen bruto %',lambda r:(es[r['ot_id']]['ventas_netas_soles']-r['costo_total_ot'])/es[r['ot_id']]['ventas_netas_soles'] if es[r['ot_id']]['ventas_netas_soles'] else 0)]:
        estado.append({'Concepto':etiqueta,**{nombres[r['ot_id']]:fn(r) for r in h}})
    unitarios=[]
    for etiqueta,fn in [('CMD',lambda r:r['cmd_ot']),('MOD',lambda r:r['mod_ot']),('CSD',lambda r:r['csd_ot']),
                        ('CIF',lambda r:r['otros_recursos_ot']+r['costo_soporte_ot']),('Costo unitario total',lambda r:r['costo_total_ot'])]:
        unitarios.append({'Elemento':etiqueta,**{nombres[r['ot_id']]:fn(r)/r['cantidad_producida'] if r['cantidad_producida'] else 0 for r in h}})
    return {'p1_pesos':pesos,'p1':p1,'p2_pesos':p2pesos,'p2':p2,'p2_totales':totales_p2,'hoja_unitaria':unitarios,'hoja_matriz':hoja,'estado_matriz':estado}


def datos_publicos(conn,tabla):
    if tabla=='objetos_costo':
        rs=filas(conn,'ordenes_trabajo')
        objetos={r['objeto_costo_id']:r for r in filas(conn,'objetos_costo')}
        return [{**objetos[r['objeto_costo_id']], '_tabla':'ordenes_trabajo', '_fila':i+1,
                 '_registro':r, '_campos':{'cantidad_producida':'cantidad_producida'}} for i,r in enumerate(rs)]
    if tabla=='costos_indirectos_unificados':
        rs=[]
        for t,desc,importe,grupo in [('costo_otros_recursos(CI)','nombre_recurso','importe_soles','Otros recursos'),
                                    ('Soporte_Mantenimiento(CI)','equipo_descripcion','costo_equipo_soles','Mantenimiento'),
                                    ('Soporte_Control_Calidad(CI)','prueba_laboratorio',None,'Control de calidad'),
                                    ('Soporte_Ingenieria(CI)','tipo_plano',None,'Ingenieria y desarrollo')]:
            for i,r in enumerate(filas(conn,t)):
                campos=({'Importe S/':importe} if importe else
                        {'Cantidad':'cantidad','Costo unitario S/':'costo_unitario_soles'})
                rs.append({'Categoria':grupo,'Elemento':r[desc],'Importe S/':r[importe] if importe else r['cantidad']*r['costo_unitario_soles'],
                           'Cantidad':r.get('cantidad'),'Costo unitario S/':r.get('costo_unitario_soles'),'Fuente':r.get('fuente'),'Observacion':r.get('observacion'),
                           '_tabla':t,'_fila':i+1,'_campos':campos,'_registro':r})
        return rs
    if tabla=='inductores_unificados':
        recursos={r['elemento_costo_id']:r['nombre_recurso'] for r in filas(conn,'costo_otros_recursos(CI)')}
        actividades={r['codigo_actividad']:r['nombre_actividad'] for r in filas(conn,'actividades')}
        rs=[{'Elemento':recursos.get(r['elemento_costo_id'],r['codigo_recurso']),'Actividad':r['nombre_actividad'],'Inductor':r['inductor_recurso'],
             'Participacion':r['porcentaje_inductor'],'Fuente':r['fuente'],
             '_tabla':'ec_ac_inductores','_fila':i+1,'_campos':{'Participacion':'porcentaje_inductor'},'_registro':r}
            for i,r in enumerate(filas(conn,'ec_ac_inductores'))]
        rs += [{'Elemento':r['proceso_soporte'],'Actividad':r['nombre_actividad'],'Inductor':r['base_distribucion'],
                'Participacion':r['porcentaje_distribucion'],'Fuente':r['fuente'],
                '_tabla':'soporte_cc_ing_inductores','_fila':i+1,'_campos':{'Participacion':'porcentaje_distribucion'},'_registro':r}
               for i,r in enumerate(filas(conn,'soporte_cc_ing_inductores'))]
        rs += [{'Elemento':r['equipo_descripcion'],'Actividad':actividades.get(r['codigo_actividad_destino'],r['codigo_actividad_destino']),'Inductor':'Equipo atendido: asignacion directa',
                'Participacion':1.,'Fuente':r['fuente']} for r in filas(conn,'Soporte_Mantenimiento(CI)')]
        return rs
    if tabla in ('ventas','servicios_directos','ac_ot_pesos_produccion','ac_ot_pesos_soporte'):
        nombres={r['objeto_costo_id']:r['descripcion_producto'] for r in filas(conn,'objetos_costo')}
        return [{'Objeto de costo':nombres.get(r['objeto_costo_id'],r['objeto_costo_id']),
                 **r,'_fila':i+1} for i,r in enumerate(filas(conn,tabla))]
    return None


def estado_publico(rows):
    salida=[]
    for r in rows:
        f=dict(r)
        f['margen_bruto']=f.get('margen_operativo',f.get('margen_bruto',0))
        f['margen_bruto_pct']=f.get('rentabilidad_operativa',0)
        for c in ('margen_operativo','rentabilidad_operativa'): f.pop(c,None)
        salida.append(f)
    return salida
