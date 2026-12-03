"""Construye las rutas ABC con datos explícitos y deja visibles las bases faltantes."""
from collections import defaultdict

from .conversation import normalized
from .model import validate_model
from .source_profile import get, money_code, numeric, period_key


def scope(profile,kind):
    periods=profile['periodos']
    currency=money_code(profile.get('moneda'))
    rows=profile['datos_fuente'].get(kind,[])
    if len(periods)!=1:
        return []
    rows=[row for row in rows if (not get(row,'periodo') or period_key(get(row,'periodo'))==periods[0])
          and (not get(row,'moneda') or money_code(get(row,'moneda'))==currency)
          and not get(row,'escenario')]
    # Dos hojas con el mismo papel pueden ser vistas alternativas de un mismo hecho.
    return rows if len({next(iter(row.values()))['hoja'] for row in rows})<=1 else []


def named(rows,key):
    result={}
    for row in rows:
        if (value:=get(row,key)) is not None:
            result.setdefault(str(value).strip(),row)
    return result


def unique(rows,key):
    by_key=defaultdict(list)
    for row in rows:
        if (value:=get(row,key)) is not None:
            by_key[str(value).strip()].append(row)
    return {name:values[0] for name,values in by_key.items() if len(values)==1}


def base_field(value):
    term=normalized(value)
    if 'horas' in term:
        return 'horas'
    if any(word in term for word in ('trabajadores','personal','planilla')):
        return 'trabajadores'
    if any(word in term for word in ('metros cuadrados','superficie','m2')):
        return 'area'
    return None


def production_cost(row, split, departments):
    amount=numeric(get(row,'importe'))
    if amount is None:
        return None,[],None
    if 'global' not in normalized(row['importe']['encabezado']):
        return amount,[row['importe']],None
    if split:
        value=numeric(get(split,'produccion'))
        if value is not None and value<=amount:
            return value,[split['produccion']],None
        return None,[],None
    field=base_field(get(row,'base'))
    if field and len(departments)>=2:
        values=[numeric(get(dept,field)) for dept in departments]
        targets=[index for index,dept in enumerate(departments)
                 if normalized(get(dept,'departamento')) in ('produccion','manufactura','operaciones')]
        if all(value is not None for value in values) and len(targets)==1 and sum(values)>0:
            return amount*values[targets[0]]/sum(values),[row['importe'],row['base'],*(dept[field] for dept in departments)],'Importe global × base de producción / base departamental total'
    return None,[],None


def evidence_text(fields):
    grouped=defaultdict(list)
    for field in fields:
        grouped[(field['hoja'],field['encabezado'])].append(field['celda'])
    return '; '.join(f'{sheet}!{", ".join(dict.fromkeys(cells))} ({header})'
                     for (sheet,header),cells in grouped.items())


def build_from_source(profile,route,route_types,source_hash):
    """Devuelve una propuesta local. Ningún importe se aplica sin confirmación."""
    data=profile['datos_fuente']
    object_rows=named(scope(profile,'objetos'),'objeto')
    objects=list(object_rows) if data.get('objetos') and len(profile['periodos'])==1 else profile['objetos']
    activity_rows=named(data.get('actividades',[]),'actividad')
    center_rows=named(data.get('centros',[]),'centro')
    hours=scope(profile,'horas_oc')
    activity_names={key:str(get(row,'nombre') or key) for key,row in activity_rows.items()}
    projected_centers=not activity_names and bool(hours)
    if projected_centers:
        activity_names={str(get(row,'centro')):str(get(row,'centro')) for row in hours if get(row,'centro')}
    resources=named(scope(profile,'recursos'),'recurso')
    # Los catálogos de varios periodos sirven para el diagrama, no para importar cifras.
    if not resources:
        resources=named(data.get('recursos',[]),'recurso')
    nodes,edges,mappings,pending=[],[],[],[]
    layers=defaultdict(dict)

    def node(kind,key,label):
        ident=f'{kind}{len(layers[kind])+1}'
        layers[kind][key]=ident
        nodes.append({'id':ident,'name':label,'type':kind})
        return ident

    def mapping(sheet,ident,field,value,refs,rule=None):
        if value is None or not refs:
            return
        first=refs[0]
        mappings.append({'tabla':sheet,'elemento':ident,'campo':field,'archivo':profile['archivo_fuente'],
                         'hoja':first['hoja'],'celda':first['celda'],'valor':str(value),'sha256':source_hash,
                         'estado':'propuesta','origen':evidence_text(refs),'criterio':rule or 'Valor fuente'})

    def edges_from(origin,targets):
        targets=list(dict.fromkeys(targets))
        method='direct' if len(targets)==1 else 'percentage'
        for target in targets:
            edges.append({'source':origin,'target':target,'method':method,'unit':''})
        return method

    for key in objects:
        node('OC',key,key)
    for kind,records in (('AC',activity_names),('CA',{key:key for key in center_rows})):
        if kind in route_types:
            for key,label in records.items():
                node(kind,key,label)

    if not objects:
        pending.append('Identificadores de los objetos de costo')
    for kind,label in (('AC','Actividades o centros operativos con horas por objeto'),
                       ('CA','Centros de costo')):
        if kind in route_types and not layers[kind]:
            pending.append(label)

    objects_set=set(objects)
    qualified_resources=unique(scope(profile,'recursos'),'recurso')
    split=unique(scope(profile,'reparto'),'recurso')
    dept=list(unique(scope(profile,'departamentos'),'departamento').values())
    shared=[]
    for key,row in resources.items():
        ident=node('EC',key,str(get(row,'nombre') or key))
        shared.append(ident)
        eligible=qualified_resources.get(key)
        if eligible:
            amount,refs,rule=production_cost(eligible,split.get(key),dept)
            mapping('Recursos',ident,'importe_reportado',amount,refs,rule)

    for kind,label,units,item_key,rate_name in (
        ('materiales','Materiales directos','cantidad','material','precio unitario'),
        ('tiempos','Mano de obra directa','horas','registro','tarifa reportada'),
    ):
        grouped=defaultdict(list)
        for row in scope(profile,kind):
            if get(row,'objeto') in objects_set:
                grouped[get(row,'objeto')].append(row)
        for key,rows in grouped.items():
            ident=node('EC',(kind,key),f'{label} · {key}')
            edges_from(ident,[layers['OC'][key]])
            factors=[(numeric(get(row,units)),numeric(get(row,'precio'))) for row in rows]
            identities=[get(row,item_key) if kind=='tiempos' else (get(row,item_key),*factor)
                        for row,factor in zip(rows,factors)]
            if len(set(identities))==len(rows) and all(a is not None and b is not None for a,b in factors):
                refs=[row[field] for row in rows for field in (units,'precio')]
                mapping('Recursos',ident,'importe_reportado',sum(a*b for a,b in factors),refs,
                        f'Suma de {units} × {rate_name} del mismo objeto')

    if not layers['EC']:
        pending.append('Recursos o costos directos identificados')
    if pending:
        return None,[],pending

    next_layer=layers[route_types[1]]
    activity_centers=defaultdict(list)
    if projected_centers:
        for key,ident in layers['AC'].items():
            activity_centers[key].append(ident)
    else:
        for key,row in activity_rows.items():
            if get(row,'centro'):
                activity_centers[str(get(row,'centro'))].append(layers['AC'].get(key))
    for origin in shared:
        edges_from(origin,next_layer.values())
    if 'CA' in route_types:
        for key,ident in layers['CA'].items():
            edges_from(ident,[target for target in activity_centers.get(key,[]) if target] or layers['AC'].values())

    by_activity=defaultdict(lambda:defaultdict(list))
    for row in hours:
        activity=get(row,'actividad') or get(row,'centro')
        obj=get(row,'objeto')
        if activity in layers['AC'] and obj in objects_set and 'horas' in row:
            by_activity[activity][obj].append(row['horas'])
    covered={key for targets in by_activity.values() for key in targets}
    if 'AC' in route_types:
        for key,ident in layers['AC'].items():
            recorded=by_activity[key]
            if recorded and covered==objects_set:
                for obj,refs in recorded.items():
                    target=layers['OC'][obj]
                    edges.append({'source':ident,'target':target,'method':'quantity','unit':'horas'})
                    values=[numeric(ref['valor']) for ref in refs]
                    if all(value is not None for value in values):
                        mapping('Inductores',f'{ident} → {target}','valor',sum(values),refs,
                                'Suma de horas reportadas para el mismo par' if len(refs)>1 else None)
            else:
                edges_from(ident,layers['OC'].values())

    reachable={edge['source'] for edge in edges}
    if not all(ident in reachable for ident in layers['EC'].values()):
        return None,[],['Vínculos entre recursos y destinos']
    # Si solo hay importes directos, no agregamos ficticiamente costos a una actividad.
    if not shared and 'AC' in route_types:
        return None,[],['Recursos vinculados a actividades para esta ruta']

    sales=unique(scope(profile,'ventas'),'objeto')
    for key,ident in layers['OC'].items():
        row=object_rows.get(key,{})
        units=numeric(get(row,'cantidad'))
        units_ref=row.get('cantidad')
        sale=sales.get(key,{})
        service_units=numeric(get(sale,'cantidad'))
        service_ref=sale.get('cantidad')
        if units is None and service_ref and 'cantidad de servicios'==normalized(service_ref['encabezado']):
            units,units_ref=service_units,service_ref
        if units and units_ref:
            mapping('Objetos',ident,'cantidad',units,[units_ref])
        sales_value=numeric(get(sale,'ventas'))
        sales_ref=sale.get('ventas')
        if sales_value is None and service_units==1:
            sales_value,sales_ref=numeric(get(sale,'valor_venta')),sale.get('valor_venta')
        if sales_ref:
            mapping('Objetos',ident,'ventas_netas',sales_value,[sales_ref])

    model={'name':route,'nodes':nodes,'edges':edges}
    validate_model(model)
    mapped={(item['tabla'],item['elemento'],item['campo']) for item in mappings}
    counts={
        'importes de recursos':sum(('Recursos',ident,'importe_reportado') not in mapped for ident in layers['EC'].values()),
        'bases de reparto':sum(edge['method']!='direct' and (
            'Inductores',f'{edge["source"]} → {edge["target"]}','valor'
        ) not in mapped for edge in edges),
        'cantidades de objetos':sum(('Objetos',ident,'cantidad') not in mapped for ident in layers['OC'].values()),
    }
    pending.extend(f'{count} {label}' for label,count in counts.items() if count)
    if len(profile['periodos'])!=1:
        pending.append('Elegir un solo periodo antes de trasladar cifras')
    return model,mappings,pending
