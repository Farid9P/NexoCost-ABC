"""Plantillas del motor configurable, generadas por la aplicación."""
import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment
from .aggregate import GLOBAL_EXPLANATION, GLOBAL_UNIT, approved_global_units
from .model import validate_model, calculate, number
from .source_profile import period_identifier, selected_periods


def generate(path, account, project, version, model, profile=None, mappings=(), *, estimates=()):
    from .template_plan import (COLORS, distribution_ratios, entry_report, split_alternatives, supporting_data,
                                validate_distributions, validate_estimates)
    validate_model(model)
    if any(row.get('estado')!='confirmada' or row.get('tipo')!='estimado' for row in estimates):
        raise ValueError('Apruebe las estimaciones antes de incorporarlas a la plantilla.')
    validate_estimates(estimates)
    validate_distributions(model,(*mappings,*estimates))
    report=entry_report(model,profile,mappings,estimates)
    wb=openpyxl.Workbook();wb.remove(wb.active)
    company=(profile or {}).get('empresa') or account['empresa']
    sheets={
        'Identidad':[['empresa_id','proyecto_id','version','empresa'],[account['id'],project,version,company]],
        'Instrucciones':[['Tema','Indicacion'],['Blanco','Dato original reutilizado.'],['Verde claro','Dato calculado o derivado de fuentes verificadas.'],['Amarillo','Estimación aprobada. Consulte Supuestos ABC.'],['Gris claro','Campo opcional, alternativo o no aplicable.'],['Rojo claro','Dato indispensable pendiente. No lo sustituya por cero.'],['Porcentajes','Introduzca 0.25 para 25 %. Las participaciones por origen deben sumar 1.'],['Periodos','Use una misma cobertura para costos, cantidades y ventas. No mezcle años y meses.'],['Resultados','La aplicación realiza los cálculos del modelo.'],['Recursos','Use importe reportado o cantidad y costo unitario; si informa ambas bases deben conciliar.'],['Inventarios y ventas','Para calcular costo de ventas por promedio complete cantidad vendida y los dos saldos iniciales (cero explícito cuando no hay inventario). Alternativamente informe el costo contable de ventas.'],['Estado de resultados','Costo de ventas y gastos son datos contables adicionales; si faltan se mostrará incompleto.']],
        'Modelo':[['definicion_json'],*[[json.dumps(model,ensure_ascii=False)[i:i+30000]] for i in range(0,len(json.dumps(model,ensure_ascii=False)),30000)]],
        'Periodo':[['periodo','moneda','periodo_id','fecha_inicio','fecha_fin'],[None,None,None,None,None]],
        'Recursos':[['id','nombre','importe_reportado','cantidad','costo_unitario'],*[[n['id'],n['name'],None,None,None] for n in model['nodes'] if n['type']=='EC']],
        'Inductores':[['origen','destino','metodo','unidad','valor'],*[[e['source'],e['target'],e['method'],e.get('unit',''),1 if e['method']=='direct' else None] for e in model['edges']]],
        'Objetos':[['id','nombre','cantidad','ventas_netas','costo_ventas_reportado','cantidad_vendida','inventario_inicial_cantidad','inventario_inicial_valor'],*[[n['id'],n['name'],None,None,None,None,None,None] for n in model['nodes'] if n['type']=='OC']],
        'Gastos':[['concepto','importe'],['Administrativos',None],['Comerciales',None],['Financieros',None]]}
    for kind,name in (('CA','Centros'),('AC','Actividades')):
        elements=[[n['id'],n['name']] for n in model['nodes'] if n['type']==kind]
        if elements:
            sheets[name]=[['id','nombre'],*elements]
    sheets['Supuestos ABC']=[['Grupo','Dato faltante','Valor aprobado','Criterio','Justificación','Archivo',
                             'Fuente o base de referencia','Incertidumbre','Tabla','Elemento','Campo']]
    sheets['Supuestos ABC'].extend([
        [row.get('grupo',''),row.get('dato',''),float(number(row['valor'],'Estimación aprobada')),
         row['criterio'],row['justificacion'],row.get('archivo',''),row['origen'],row['incertidumbre'],
         row['tabla'],row['elemento'],row['campo']] for row in estimates
    ])
    if profile:
        sheets['Perfil_confirmado']=[['Campo','Dato confirmado'],['Empresa',profile.get('empresa','')],['Sistema actual',profile.get('sistema_actual','')],['Periodos',', '.join(selected_periods(profile))],['Pendientes','; '.join(profile.get('pendientes',[]))],['Evidencias','; '.join(profile.get('evidencias',[]))]]
        sheets['Periodo'][1][0]=period_identifier(profile) or None
        if references:=supporting_data(profile):
            sheets['Datos fuente ABC']=[['Referencia','Concepto','Valor registrado','Evidencia'],
                                        *[[label,item,float(value),trace] for label,item,value,trace in references]]

        if profile.get('moneda') and profile['moneda'].casefold()!='desconocido':sheets['Periodo'][1][1]=profile['moneda']
        if all(sheets['Periodo'][1][:2]):
            from .classic import period_metadata
            period=period_metadata(*sheets['Periodo'][1][:2], selected_periods(profile))
            sheets['Periodo'][1][2:]=[period[field] for field in ('periodo_id','fecha_inicio','fecha_fin')]
    sheets['Instrucciones'].append(['Kardex','Si dispone de movimientos en soles, añada la hoja Compras del maestro '
                                    'tradicional para consultar el kardex desde la pantalla clásica.'])
    evidence=[edge for edge in model['edges'] if edge.get('estado')]
    if evidence:
        states={'documentada':'Documentada en la fuente','deducida':'Deducida de los datos',
                'propuesta':'Estimación aprobada','manual':'Indicada por el usuario'}
        sheets['Relaciones ABC']=[['Origen','Destino','Estado','Evidencia o justificación']]
        sheets['Relaciones ABC'].extend([edge['source'],edge['target'],states.get(edge['estado'],edge['estado']),
                                        edge.get('evidencia','')] for edge in evidence)
    if profile and profile.get('notas_fuente'):
        sheets['Observaciones fuente']=[['Tema','Texto de la fuente','Referencia']]
        sheets['Observaciones fuente'].extend([item['encabezado'],item['valor'],f'{item["hoja"]}!{item["celda"]}']
                                              for item in profile['notas_fuente'])
    ratios=list(distribution_ratios(model,(*mappings,*estimates)))
    if ratios:
        sheets['Proporciones ABC']=[['Origen','Destino','Unidad','Base','Participación'],*ratios]
    for name,rows in sheets.items():
        ws=wb.create_sheet(name)
        for row in rows:ws.append(row)
        ws.freeze_panes='A2'
        for c in ws[1]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='0F766E')
        for row in ws:
            for c in row:
                if c.data_type=='f':c.data_type='s'
                c.alignment=Alignment(wrap_text=True,vertical='center')
        for col in ws.columns:ws.column_dimensions[col[0].column_letter].width=30 if name!='Instrucciones' else 65
        ws.row_dimensions[1].height=34
        if name=='Proporciones ABC':
            for cell in ws['E'][1:]:
                cell.number_format='0.00%'
        if name in ('Relaciones ABC','Observaciones fuente'):
            ws.column_dimensions['D' if name=='Relaciones ABC' else 'B'].width=78
    from .mappings import apply
    effective,references=split_alternatives((*mappings,*estimates))
    apply(wb,effective,references=references)
    fills={name:PatternFill('solid',fgColor=color) for name,color in COLORS.items()}
    for col,state in enumerate(COLORS,2):
        wb['Instrucciones'].cell(col,1).fill=fills[state]
    for sheet in ('Periodo','Recursos','Inductores','Objetos','Gastos'):
        ws=wb[sheet]
        for r in range(2,ws.max_row+1):
            ident=('Periodo' if sheet=='Periodo' else f'{ws.cell(r,1).value} → {ws.cell(r,2).value}'
                   if sheet=='Inductores' else ws.cell(r,1).value)
            for c in range(1,ws.max_column+1):
                field=ws.cell(1,c).value
                status=report['status'].get((sheet,ident,field))
                if status:
                    ws.cell(r,c).fill=fills[status]
                if sheet=='Inductores' and field=='valor' and ws.cell(r,3).value=='percentage':
                    ws.cell(r,c).number_format='0.00%'
    aggregate={row['elemento'] for row in estimates if row['criterio']==GLOBAL_UNIT}
    if aggregate:
        wb['Instrucciones'].append([GLOBAL_UNIT,GLOBAL_EXPLANATION])
        for row in wb['Objetos'].iter_rows(min_row=2):
            if row[0].value in aggregate:
                row[2].comment=Comment(GLOBAL_EXPLANATION,'NEXO-COST')
    for col in ('D','E','G'):
        wb['Supuestos ABC'].column_dimensions[col].width=53
    wb['Modelo'].sheet_state='hidden'
    wb.save(path);wb.close()
    return Path(path)


def load_and_calculate(path, account, project, version, model):
    wb=openpyxl.load_workbook(path,data_only=False)
    try:
        for sheet in ('Identidad','Modelo','Periodo','Recursos','Inductores','Objetos','Gastos'):
            if sheet not in wb:raise ValueError(f'Falta la hoja {sheet}.')
        expected_headers={
            'Identidad':['empresa_id','proyecto_id','version','empresa'],
            'Periodo':['periodo','moneda'],
            'Recursos':['id','nombre','importe_reportado','cantidad','costo_unitario'],
            'Inductores':['origen','destino','metodo','unidad','valor'],
            'Objetos':['id','nombre','cantidad','ventas_netas','costo_ventas_reportado','cantidad_vendida','inventario_inicial_cantidad','inventario_inicial_valor'],
            'Gastos':['concepto','importe'],
        }
        for sheet,headers in expected_headers.items():
            if [c.value for c in wb[sheet][1]][:len(headers)]!=headers:
                raise ValueError(f'{sheet}!1: se modificaron los encabezados. Use la plantilla de esta versión.')
        identity=[wb['Identidad'].cell(2,col).value for col in range(1,5)]
        if tuple(identity[:3])!=(account['id'],project,version):
            raise ValueError('Identidad!A2:C2: el archivo pertenece a otra empresa, proyecto o versión.')
        if json.loads(''.join(str(r[0]) for r in list(wb['Modelo'].values)[1:] if r[0]))!=model:raise ValueError('El modelo del archivo fue alterado; genere una nueva versión.')
        for ws in wb:
            for row in ws:
                if any(c.data_type=='f' for c in row):raise ValueError(f'{ws.title}: use datos fuente, no fórmulas de Excel.')
        period=wb['Periodo']['A2'].value
        if not period:raise ValueError('Periodo!A2: indique el periodo de los datos.')
        for sheet in ('Recursos','Inductores','Objetos','Gastos'):
            for index,row in enumerate(wb[sheet].iter_rows(min_row=2,values_only=True),2):
                if not row[0] and any(v is not None for v in row):raise ValueError(f'{sheet}!A{index}: falta el identificador de un registro con datos.')
        for row in wb['Periodo'].iter_rows(min_row=3,values_only=True):
            if any(v is not None for v in row):raise ValueError('Periodo: use un solo periodo por plantilla; importe cada periodo por separado.')
        resources=[r for r in list(wb['Recursos'].values)[1:] if r[0]]
        inductors=[r for r in list(wb['Inductores'].values)[1:] if r[0]]
        if len({r[0] for r in resources})!=len(resources):raise ValueError('Recursos: identificadores duplicados.')
        costs={}
        for index,r in enumerate(resources,2):
            amount=r[2]
            if len(r)>=5 and any(v is not None for v in r[3:5]):
                derived=number(r[3],f'Recursos!D{index} cantidad')*number(r[4],f'Recursos!E{index} costo unitario')
                if amount is not None and abs(number(amount,f'Recursos!C{index}')-derived)>number('0.01','Tolerancia'):
                    raise ValueError(f'Recursos!C{index}: el importe no concilia con cantidad × costo unitario. Elija la base fuente correcta.')
                amount=derived
            costs[r[0]]=amount
            number(amount,f'Recursos!C{index} ({r[1]})')
        drivers={(r[0],r[1]):r[4] for r in inductors}
        if len(costs)!=len(resources):raise ValueError('Recursos: identificadores duplicados.')
        if len(drivers)!=len(inductors):raise ValueError('Inductores: conexiones duplicadas.')
        if set(costs)!={n['id'] for n in model['nodes'] if n['type']=='EC'}:raise ValueError('Recursos: faltan elementos del modelo o hay elementos desconocidos.')
        expected={(e['source'],e['target']):e for e in model['edges']}
        if set(drivers)!=set(expected):raise ValueError('Inductores: las conexiones no coinciden con el modelo confirmado.')
        for r in inductors:
            e=expected[r[0],r[1]]
            if r[2]!=e['method'] or (r[3] or '')!=(e.get('unit') or ''):raise ValueError('Inductores: método o unidad distintos del modelo confirmado.')
            if e['method']=='direct' and number(r[4],'Asignación directa')!=1:raise ValueError('La asignación directa debe ser 1.')
        objects=[r for r in list(wb['Objetos'].values)[1:] if r[0]]
        for index,row in enumerate(objects,2):number(row[2],f'Objetos!C{index} ({row[1]})',False)
        if len({r[0] for r in objects})!=len(objects):raise ValueError('Objetos: identificadores duplicados.')
        if {r[0] for r in objects}!={n['id'] for n in model['nodes'] if n['type']=='OC'}:raise ValueError('Objetos: faltan objetos del modelo o hay objetos desconocidos.')
        names={n['id']:n['name'] for n in model['nodes']}
        for row in resources+objects:
            if row[1]!=names.get(row[0]):raise ValueError(f'{row[0]}: el nombre no coincide con el modelo confirmado. Cree una nueva versión para cambiar los elementos.')
        aggregate=approved_global_units(wb)
        for row in objects:
            if row[0] in aggregate and number(row[2],'Unidad de análisis global')!=1:
                raise ValueError(f'{row[1]}: la unidad de análisis global aprobada debe ser 1.')
        result=calculate(model,costs,drivers,{r[0]:r[2] for r in objects})
        if aggregate:
            result['unidades_analisis_global']=[row[0] for row in objects if row[0] in aggregate]
        if not wb['Periodo']['B2'].value:raise ValueError('Periodo!B2: indique la moneda de todos los importes.')
        result['periodo']=str(period);result['moneda']=str(wb['Periodo']['B2'].value)
        result['estado_resultados']=[]
        object_costs={r['id']:r for r in result['objetos']}
        for row in objects:
            sales=number(row[3],f'Objetos {row[0]} ventas') if row[3] is not None else None
            cogs=number(row[4],f'Objetos {row[0]} costo de ventas') if row[4] is not None else None
            source='Dato contable reportado' if cogs is not None else 'Pendiente'
            if len(row)>=8 and any(v is not None for v in row[5:8]):
                sold=number(row[5],f'Objetos {row[0]} cantidad vendida')
                initial_q=number(row[6],f'Objetos {row[0]} inventario inicial cantidad')
                initial_v=number(row[7],f'Objetos {row[0]} inventario inicial valor')
                if initial_q==0 and initial_v!=0:raise ValueError('Inventario inicial: un saldo de cantidad cero requiere valor cero.')
                quantity=number(row[2],f'Cantidad {row[0]}',False)
                if sold>quantity+initial_q:raise ValueError(f'Objetos {row[0]}: ventas superiores a las existencias disponibles.')
                calculated=(initial_v+number(object_costs[row[0]]['Costo total'],'Costo del objeto'))/(initial_q+quantity)*sold
                if cogs is not None and abs(cogs-calculated)>number('0.01','Tolerancia'):raise ValueError(f'Objetos {row[0]}: el costo reportado no concilia con el promedio calculado; revise las fuentes.')
                cogs=calculated;source='Promedio: (inventario inicial + costo del periodo) / unidades disponibles × unidades vendidas'
            result['estado_resultados'].append({'Objeto':row[1],'Ventas':str(sales) if sales is not None else 'Pendiente','Costo de ventas':str(cogs) if cogs is not None else 'Pendiente','Margen bruto':str(sales-cogs) if sales is not None and cogs is not None else 'Incompleto','Base':source})
        expenses=[r for r in list(wb['Gastos'].values)[1:] if r[0]]
        if len({r[0] for r in expenses})!=len(expenses):raise ValueError('Gastos: conceptos duplicados.')
        if any(r[0] not in ('Administrativos','Comerciales','Financieros') for r in expenses):raise ValueError('Gastos: clasifique los importes en las categorías de la plantilla.')
        result['gastos']=[{'Concepto':r[0],'Importe':str(number(r[1],r[0])) if r[1] is not None else 'Pendiente'} for r in expenses]
        result['resumen']=[{'Concepto':'Resultado operativo','Importe':'Incompleto'},{'Concepto':'Resultado antes de impuestos','Importe':'Incompleto'}]
        amounts={r['Concepto']:r['Importe'] for r in result['gastos']}
        if all(r['Margen bruto']!='Incompleto' for r in result['estado_resultados']) and all(amounts.get(k,'Pendiente')!='Pendiente' for k in ('Administrativos','Comerciales')):
            from decimal import Decimal
            operating=sum(Decimal(r['Margen bruto']) for r in result['estado_resultados'])-Decimal(amounts['Administrativos'])-Decimal(amounts['Comerciales'])
            result['resumen'][0]['Importe']=str(operating)
            if amounts.get('Financieros','Pendiente')!='Pendiente':result['resumen'][1]['Importe']=str(operating-Decimal(amounts['Financieros']))
        return result
    finally:wb.close()
