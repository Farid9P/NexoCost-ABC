"""Contexto de ayuda y selección de registros para consultas sobre la aplicación."""
import json
import unicodedata


HELP={
    'Datos importados':'Consultar tablas y procedencia con el ojo Ver detalles. Editar valores numéricos marcados con lápiz para simular.',
    'Proceso 1':'Asignar recursos o centros a sus destinos usando la regla y base de reparto del modelo confirmado.',
    'Proceso 2':'Transferir los costos de actividades a objetos de costo. Consultar participaciones, importes y totales.',
    'Hoja de costos':'Consultar el costo total y unitario por objeto. El unitario físico requiere una cantidad física; la unidad global es un agregado.',
    'Estado de resultados':'Consultar ventas, costo de ventas y margen bruto. Otros resultados requieren los gastos correspondientes. Pendiente no equivale a cero.',
    'Simulación':'Editar entradas, pulsar Ejecutar nuevos cálculos y consultar Ver comparación y cambios. Restablecer recupera los valores importados.',
    'Simular periodos futuros':'Desde Inicio elige una serie de la misma empresa y modelo. Manual repite la base editable, Histórica compara métodos por entradas e Híbrida agrega ajustes. El sistema calcula y guarda los escenarios por separado. Consulta a NexoBot desde la simulación para revisar los supuestos y los datos faltantes.',
    'Propuestas':'Generar un texto base, editarlo y guardar la propuesta. Los ahorros requieren escenarios calculados y supuestos explícitos.',
    'Reportes':'Exportar Excel, Word, gráfico, kardex e informe de pruebas. Las plantillas Nexi también exportan las entradas de simulación.',
    'Kardex':'Promedio ponderado a partir de Compras. Si no existen movimientos reales, el sistema no puede reconstruirlos con saldos agregados.',
    'Periodos':'Los maestros admiten análisis mensual y de varios meses disponibles. Cada plantilla Nexi conserva su cobertura confirmada.',
    'Configuración IA':'Presupuesto informativo en dólares, aviso al 80 %, sin bloqueo de consultas. Gasto estimado local, distinto de Billing.',
}


def normalized(text):
    return ''.join(c for c in unicodedata.normalize('NFKD',str(text).casefold()) if not unicodedata.combining(c))


def select_rows(rows,question,limit=50):
    """Priorizar coincidencias para que objetos fuera de las primeras filas sean consultables."""
    if len(rows)<=limit:return rows
    words={w for w in normalized(question).split() if len(w)>3 or w.isdigit()}
    ranked=sorted(enumerate(rows),key=lambda pair:sum(w in normalized(json.dumps(pair[1],ensure_ascii=False,default=str)) for w in words),reverse=True)
    indices={i for i,_ in ranked[:limit]}
    return [r for i,r in enumerate(rows) if i in indices]


def projection_sample(rows, question, limit=35):
    """Mantén juntos los escenarios de cada objeto y periodo al reducir la muestra."""
    if len(rows) <= limit:
        return rows
    groups = {}
    for row in rows:
        groups.setdefault((row['periodo'], row['objeto_id']), []).append(row)
    width = max(map(len, groups.values()))
    return [row for group in select_rows(list(groups.values()), question, max(1, limit // width)) for row in group]


def enrich(context,app,question):
    context['ayuda_aplicacion']=HELP
    proposal=getattr(app,'proposal_text',None)
    if proposal is not None:context['propuesta_editada']=proposal.get('1.0','end').strip()[:16000]
    selection=getattr(app,'nexi_selection',None)
    if selection:
        from . import classic
        context['modelo_confirmado']=selection['modelo']
        context['resumen_resultados']=(app.nexi_result or {}).get('resumen',[])
        context['cambios_simulacion']=classic.simulation_changes(app.db_path,selection['id'])
        context['hay_cambios_sin_recalcular']=getattr(app,'nexi_dirty',False)
        context['entradas_y_fuentes']={}
        sheets=('Recursos','Inductores','Objetos','Gastos','Compras','Supuestos ABC','Procedencia')
        for sheet,rows in classic.input_tables(app.db_path,selection['id'],sheets).items():
            context['entradas_y_fuentes'][sheet]={'total_filas':len(rows),'registros':select_rows(rows,question,20),'parcial':len(rows)>20}
    elif getattr(app,'analisis',None):
        from ..analisis_periodos import ajustes
        context['cambios_simulacion']=ajustes(app.db_path,app.analisis['meses'])
        context['hay_cambios_sin_recalcular']=bool(getattr(app,'cambios_pendientes',0))
        context['kardex']=(getattr(app,'analisis_payload',None) or {}).get('kardex',[])
    for key,value in list(context.items()):
        if isinstance(value,list) and len(value)>50:
            context[key+'_total_filas']=len(value);context[key+'_muestra_parcial']=True
            context[key]=select_rows(value,question)
    return context
