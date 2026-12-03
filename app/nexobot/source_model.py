"""Construye las rutas ABC con datos explícitos y deja visibles las bases faltantes."""
from collections import defaultdict
from decimal import Decimal
import re

from .conversation import normalized
from .model import validate_model
from .source_profile import get, money_code, numeric, period_key, selected_periods


IDENTITIES = {
    'objetos': ('objeto',), 'actividades': ('actividad',), 'centros': ('centro',),
    'recursos': ('recurso',), 'departamentos': ('departamento',), 'reparto': ('recurso',),
    'horas_oc': ('actividad','centro','objeto'), 'ventas': ('objeto',),
    'materiales': ('objeto','material'), 'tiempos': ('objeto','registro'), 'bases': ('etapa','base'),
    'gastos': ('gasto',), 'compras': ('recurso',), 'personal': ('cargo',),
    'personal_reparto': ('cargo','destino'), 'cargas': ('cargo','concepto'),
    'activos': ('activo',), 'recurso_ac': ('recurso','actividad'),
    'bases_recurso': ('recurso',), 'viajes': ('objeto',),
    'compras_objeto': ('objeto','concepto'), 'saldos_comerciales': ('objeto','base'),
    'costos_adquisicion': ('objeto','concepto'), 'detalle_alternativo': ('recurso',),
    'gastos_referencia': ('gasto',), 'perdidas_referencia': ('concepto',),
    'inventario_fisico': ('objeto',),
}


def annual_coverage(profile, year):
    return set(profile.get('cobertura_periodos', {}).get(year) or
               [f'{year}-{month:02}' for month in range(1, 13)])


def eligible_rows(profile, kind):
    currency = money_code(profile.get('moneda'))
    rows = profile.get('datos_fuente', {}).get(kind, [])
    return [row for row in rows if not get(row,'escenario') and
            (not get(row,'moneda') or money_code(get(row,'moneda')) == currency)]


def scope(profile, kind):
    periods = set(selected_periods(profile))
    buckets = defaultdict(lambda: defaultdict(list))
    for row in eligible_rows(profile, kind):
        identity = tuple(normalized(get(row, field) or '') for field in IDENTITIES[kind])
        date = get(row,'fecha') if kind=='inventario_fisico' else None
        period = period_key(get(row,'periodo') or date)
        if not period or period in periods or period[:4] in periods or (
                len(period) == 4 and annual_coverage(profile, period) <= periods):
            buckets[identity][period].append(row)
    selected = []
    for buckets_by_period in buckets.values():
        months = {period[:4] for period in buckets_by_period if len(period) == 7}
        has_dated = any(buckets_by_period)
        for period, rows in buckets_by_period.items():
            if (len(period) == 4 and period in months) or (not period and has_dated):
                continue
            if kind == 'ventas' and any(not get(row,'semana') for row in rows):
                rows = [row for row in rows if not get(row,'semana')]
            sheets = {next(iter(row.values()))['hoja'] for row in rows}
            if len(sheets) > 1:
                # No sumar vistas alternativas cuya equivalencia no podemos demostrar.
                continue
            selected.extend(rows)
    return selected


def grouped(rows, field):
    groups = defaultdict(list)
    for row in rows:
        if (value := get(row, field)) is not None:
            groups[str(value).strip()].append(row)
    return groups


def sum_field(rows, field):
    if not rows:
        return None, []
    refs = [row[field] for row in rows if field in row]
    values = [numeric(ref['valor']) for ref in refs]
    if len(refs) != len(rows) or any(value is None for value in values):
        return None, []
    return sum(values), refs


def months_in_scope(profile, row):
    periods = selected_periods(profile)
    selected = {period for period in periods if len(period) == 7}
    for year in (period for period in periods if len(period) == 4):
        selected.update(annual_coverage(profile, year))
    span = re.findall(r'(?:19|20)\d{2}-\d{2}', str(get(row,'vigencia') or ''))
    if span:
        return sorted(period for period in selected if span[0] <= period <= span[-1])
    period = period_key(get(row,'periodo'))
    return sorted(month for month in selected if not period or month.startswith(period))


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


OPERATING_DESTINATIONS = {'Administrativos','Comerciales','Financieros'}


def cost_destination(value):
    tag=normalized(value or '')
    if tag in ('mod','moi','mano de obra directa','mano de obra indirecta','produccion','manufactura'):
        return 'Producción'
    if tag.startswith(('administr','gasto administr')):
        return 'Administrativos'
    if tag.startswith(('comercial','gasto de venta','gasto comercial','gastos de venta','gastos comercial')):
        return 'Comerciales'
    if tag.startswith(('financ','gasto financ','gastos financ')):
        return 'Financieros'
    return ''


def activity_terms(value):
    return {word[:5] for word in normalized(value or '').split() if len(word)>=4 and
            word not in ('recurso','periodo','personal','directo','actividad','produccion','preparacion')}


def related_activity(name, activities):
    terms=activity_terms(name)
    tag=normalized(name)
    if 'horner' in tag or 'horno' in tag:
        terms.update(('cocci','pollo'))
    if 'freid' in tag:
        terms.update(('cocci','papas','papa'))
    if 'meser' in tag or 'mesas' in tag:
        terms.add('atenc')
    if 'refriger' in tag or 'repisa' in tag:
        terms.add('almac')
    if 'cortad' in tag:
        terms.update(('prepar','pollo'))
    scores={key:len(terms & activity_terms(get(row,'nombre'))) for key,row in activities.items()}
    best=max(scores.values(),default=0)
    matches=[key for key,score in scores.items() if score==best and score>0]
    return matches[0] if len(matches)==1 else None


def resource_activities(name, activities, measured):
    if activity:=related_activity(name,activities):
        return [activity]
    tag=normalized(name)
    if any(word in tag for word in ('alquiler','local','instalacion')):
        occupied=('almacen','recepcion','coccion','preparacion','atencion','taller','produccion')
        targets=[key for key,row in activities.items() if any(
            word in normalized(get(row,'nombre') or '') for word in occupied)]
        if targets:
            return targets
    if any(word in tag for word in ('utiles','suministros','consumibles')):
        support=('planificacion','solicitud','recepcion','almacen','insumo','preparacion')
        targets=[key for key,row in activities.items() if any(
            word in normalized(get(row,'nombre') or '') for word in support)]
        if targets:
            return targets
    return list(measured & activities.keys())


TRANSPORT_STAGES = (
    (('program','despach','planific','coordina'), ('administr','cochera','garaje','lavado','limpieza')),
    (('carga','embarc','recepcion'), ('estiba','balanza','pesaje','montacarga','carguio')),
    (('traslad','transport','recorr','conduc'), ('combust','neumatic','llanta','peaje','conductor',
      'viatic','satelit','rastreo','vehicul','mantenimiento','soat','seguro','rtv')),
    (('entreg','descarg','recepcion destino'), ('desestiba','descarga','entrega')),
)


def transport_destinations(name, activities):
    text=normalized(name)
    matches=[]
    for i,(stage,resources) in enumerate(TRANSPORT_STAGES):
        if not any(term in text for term in resources):
            continue
        for key,row in activities.items():
            label=normalized(get(row,'nombre') or '')
            if i==1 and any(term in label for term in ('program','descarg','vehiculo')):
                continue
            if any(term in label for term in stage):
                matches.append(key)
    return list(dict.fromkeys(matches))


def personnel_costs(profile, activities):
    if scope(profile,'tiempos') and not scope(profile,'personal_reparto'):
        # Las tarifas por objeto ya incluyen esta nómina.
        return []
    splits=grouped(scope(profile,'personal_reparto'),'cargo')
    results=[]
    for row in scope(profile,'personal'):
        if alternative_row(row):
            continue
        name=str(get(row,'cargo'))
        entries=splits.get(name) or [row]
        people=get(row,'personas') if 'personas' in row else get(row,'cantidad')
        count=numeric(people)
        if people is None:
            count=Decimal(1)
        for item in entries:
            field='sueldo_asignado' if item is not row else 'sueldo'
            value=numeric(get(item,field))
            months=months_in_scope(profile,item) if get(item,'vigencia') or get(item,'periodo') else months_in_scope(profile,row)
            if value is None or count is None or not months:
                continue
            role=cost_destination(get(item,'destino') or get(row,'tipo'))
            activity=get(item,'actividad') or get(row,'actividad') or related_activity(name,activities)
            refs=[item[field],*(item[key] for key in ('vigencia','periodo','destino') if key in item)]
            if item is row and people is not None:
                refs.append(row['personas'] if 'personas' in row else row['cantidad'])
            results.append((role,item,activity,value*len(months)*(count if item is row else 1),refs))
    return results


def asset_depreciation(profile,row):
    months=months_in_scope(profile,row)
    cost=numeric(get(row,'valor_activo'))
    units=numeric(get(row,'cantidad'))
    rate=numeric(get(row,'tasa'))
    life=numeric(get(row,'vida'))
    date=period_key(get(row,'fecha_alta'))
    if date:
        months=[month for month in months if month>=date]
    if rate is None and life:
        rate=Decimal(1)/life
    if not months or cost is None or units is None or rate is None or not 0<rate<=1:
        return None
    return (cost*units*rate*len(months)/12,
            [row[field] for field in ('valor_activo','cantidad','tasa','vida','fecha_alta') if field in row])


def hours_by_activity(rows):
    result=defaultdict(lambda:defaultdict(list))
    for row in rows:
        activity=get(row,'actividad') or get(row,'centro')
        if activity and get(row,'objeto') and 'horas' in row:
            result[str(activity)][str(get(row,'objeto'))].append(row['horas'])
    return result


def alternative_row(row):
    text=normalized(get(row,'nota') or '')
    return any(mark in text for mark in ('alternativa','no sumar','no duplicar','incluido en', 'base del recurso'))


def build_from_source(profile,route,route_types,source_hash):
    """Devuelve una propuesta local. Ningún importe se aplica sin confirmación."""
    from .aggregate import is_aggregate_label
    from .source_metrics import commercial_inputs, driver_kind, transport_metrics
    object_rows=named(scope(profile,'objetos'),'objeto')
    metrics=transport_metrics(profile)
    bases_recurso=unique(scope(profile,'bases_recurso'),'recurso')
    commercial=commercial_inputs(profile) if len(route_types)==2 else {}
    objects=list(object_rows) or profile['objetos']
    sales_by_object=grouped(scope(profile,'ventas'),'objeto')
    idle=[obj for obj in objects if obj in metrics and metrics[obj]['viajes'][0]==0 and not any(
        numeric(get(row,'ventas')) for row in sales_by_object.get(obj,[]))]
    if len(idle)<len(objects):
        objects=[obj for obj in objects if obj not in idle]
    activity_rows=named(scope(profile,'actividades'),'actividad')
    center_rows=named(scope(profile,'centros'),'centro')
    hours=scope(profile,'horas_oc')
    activity_names={key:str(get(row,'nombre') or key) for key,row in activity_rows.items()}
    projected_centers=not activity_names and bool(hours)
    if projected_centers:
        activity_names={str(get(row,'centro')):str(get(row,'centro')) for row in hours if get(row,'centro')}
    resources=named(scope(profile,'recursos'),'recurso')
    # Los catálogos de varios periodos sirven para el diagrama, no para importar cifras.
    nodes,edges,mappings,pending=[],[],[],[]
    if idle and not any(obj in objects for obj in idle):
        pending.append('Objetos sin viajes en el periodo, conservados como referencia: '+', '.join(idle))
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

    def edges_from(origin,targets,status='',basis=''):
        targets=list(dict.fromkeys(targets))
        method='direct' if len(targets)==1 else 'percentage'
        for target in targets:
            edge={'source':origin,'target':target,'method':method,'unit':''}
            if status:
                edge.update(estado=status,evidencia=basis)
            edges.append(edge)
        return method

    for key in objects:
        node('OC',key,key)
    for key,measured in metrics.items():
        if key in layers['OC']:
            value,refs,rule=measured['viajes']
            mapping('Objetos',layers['OC'][key],'cantidad',value,refs,rule)
    for key,result in commercial.items():
        if key not in layers['OC']:
            continue
        label='Costo histórico de ventas de mercaderías'
        ident=node('EC',('comercial',key),label if len(commercial)==1 else f'{label} · {key}')
        target=layers['OC'][key]
        edges_from(ident,[target],'deducida',evidence_text([object_rows[key]['objeto']]))
        if result:
            value,refs=result
            rule='Inventario inicial contable + compras − inventario final contable'
            mapping('Recursos',ident,'importe_reportado',value,refs,rule)
            mapping('Objetos',target,'costo_ventas_reportado',value,refs,rule)
        else:
            pending.append(f'Compras y saldos contables conciliados para todo el periodo · {key}')
        if numeric(get(object_rows[key],'cantidad')) is None:
            if result and any(is_aggregate_label(get(object_rows[key],field))
                              for field in ('nivel','tipo_objeto','tipo')):
                pending.append(f'{key}: unidad de análisis global por aprobar')
            else:
                pending.append(f'{key}: falta una cantidad o base de análisis respaldada')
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
    qualified_resources=grouped(scope(profile,'recursos'),'recurso')
    split=grouped(scope(profile,'reparto'),'recurso')
    dept=scope(profile,'departamentos')
    shared={}
    for key,row in resources.items():
        if cost_destination(get(row,'destino') or get(row,'tipo')) in OPERATING_DESTINATIONS:
            continue
        ident=node('EC',key,str(get(row,'nombre') or key))
        shared[ident]=(key,row)
        costs=[]
        for entry in qualified_resources[key]:
            period=period_key(get(entry,'periodo'))
            matches=[item for item in split.get(key,[]) if period_key(get(item,'periodo')) == period]
            places=[item for item in dept if period_key(get(item,'periodo')) in ('',period)]
            costs.append(production_cost(entry,matches[0] if len(matches)==1 else None,places))
        if costs and all(cost is not None for cost,_,_ in costs):
            refs=[ref for _,inputs,_ in costs for ref in inputs]
            rule='Suma de importes de producción del periodo' if len(costs)>1 else costs[0][2]
            mapping('Recursos',ident,'importe_reportado',sum(cost for cost,_,_ in costs),refs,rule)

    personnel=personnel_costs(profile,activity_rows)
    for role, row, activity, value, refs in personnel:
        if role in OPERATING_DESTINATIONS:
            continue
        if not activity and role != 'Producción':
            pending.append(f'Clasificación contable o actividad del personal: {get(row,"cargo")}')
            continue
        name=f'{get(row,"cargo")} · {get(row,"destino") or "Remuneración"}'
        ident=node('EC',('personal',name),name)
        shared[ident]=(name,{**row,'actividad':{'valor':activity}} if activity else row)
        mapping('Recursos',ident,'importe_reportado',value,refs,'Remuneración aplicable al periodo')

    for asset, rows in grouped(scope(profile,'activos'),'activo').items():
        row=rows[0]
        if alternative_row(row) or cost_destination(get(row,'destino')) in OPERATING_DESTINATIONS:
            continue
        activity=get(row,'actividad') or related_activity(asset,activity_rows)
        value,refs=sum_field(rows,'depreciacion')
        if not activity and value is None:
            continue
        if value is None and asset_depreciation(profile,row) is None:
            continue
        ident=node('EC',('activo',asset),f'Depreciación · {asset}')
        shared[ident]=(asset,{**row,'actividad':{'valor':activity}} if activity else row)
        if value is None and get(row,'fecha_alta'):
            value,refs=asset_depreciation(profile,row)
        mapping('Recursos',ident,'importe_reportado',value,refs,
                'Depreciación reportada' if 'depreciacion' in row else 'Depreciación lineal desde el alta')

    labor_groups=grouped(scope(profile,'cargas'),'cargo')
    distributed_roles=set(grouped(scope(profile,'personal_reparto'),'cargo'))
    for role, row, activity, _, _ in personnel:
        cargo=str(get(row,'cargo'))
        if role in OPERATING_DESTINATIONS or not activity or cargo not in labor_groups:
            continue
        if cargo in distributed_roles:
            continue
        value,refs=sum_field(labor_groups.pop(cargo),'importe')
        if value is not None:
            name=f'Cargas laborales · {cargo}'
            ident=node('EC',('cargas',cargo),name)
            shared[ident]=(name,{'actividad':{'valor':activity}})
            mapping('Recursos',ident,'importe_reportado',value,refs,'Suma de aportes y provisiones publicados')

    for kind,label,units,item_key,rate_name in (
        ('materiales','Materiales directos','cantidad','material','precio unitario'),
        ('tiempos','Mano de obra directa','horas','registro','tarifa reportada'),
    ):
        direct_entries=defaultdict(list)
        for row in scope(profile,kind):
            if get(row,'objeto') in objects_set:
                direct_entries[get(row,'objeto')].append(row)
        for key,rows in direct_entries.items():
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
    if not objects or not layers['EC'] or any(not layers[kind] for kind in route_types[1:-1]):
        partial={'name':route,'nodes':nodes,'edges':edges,'borrador':True} if nodes else None
        return partial,mappings,pending

    next_layer=layers[route_types[1]]
    activity_centers=defaultdict(list)
    if projected_centers:
        for key,ident in layers['AC'].items():
            activity_centers[key].append(ident)
    else:
        for key,row in activity_rows.items():
            if get(row,'centro'):
                activity_centers[str(get(row,'centro'))].append(layers['AC'].get(key))
    documented_hours=hours_by_activity(hours)
    year_hours=hours_by_activity(row for row in eligible_rows(profile,'horas_oc')
                                 if len(period_key(get(row,'periodo')))==4 and any(
                                     period.startswith(period_key(get(row,'periodo')))
                                     for period in selected_periods(profile)))
    known_activities=set(documented_hours)|set(year_hours)
    supplied_links=grouped(scope(profile,'recurso_ac'),'recurso')
    for origin,(name,row) in shared.items():
        links=supplied_links.get(name,[])
        target_kind=route_types[1]
        targets=[str(get(item,'actividad')) for item in links if str(get(item,'actividad')) in next_layer]
        activity=get(row,'actividad')
        status='documentada' if targets else 'propuesta'
        resource_name=str(get(row,'nombre') or name)
        base=bases_recurso.get(name,{}).get('base') or row.get('base')
        if target_kind=='OC' and base and (unit:=driver_kind(base['valor'])) and all(
                unit in metrics.get(code,{}) for code in objects):
            for code,ident in next_layer.items():
                value,refs,rule=metrics[code][unit]
                edges.append({'source':origin,'target':ident,'method':'quantity','unit':unit,
                              'estado':'propuesta','evidencia':evidence_text([base,*refs])})
                mapping('Inductores',f'{origin} → {ident}','valor',value,[base,*refs],rule)
            continue
        if not targets and target_kind=='AC' and str(activity) in next_layer:
            targets=[str(activity)]
            status='documentada' if 'hoja' in row['actividad'] else 'propuesta'
        if not targets and target_kind=='AC' and not projected_centers and not activity:
            targets=transport_destinations(resource_name,activity_rows) if metrics else []
            targets=targets or resource_activities(resource_name,activity_rows,known_activities)
        if not targets:
            targets=list(next_layer) if target_kind!='AC' or projected_centers or len(next_layer)==1 else list(known_activities & next_layer.keys())
        if not targets:
            pending.append(f'Destinos por confirmar: {name}')
            continue
        targets=[target for target in next_layer if target in targets]
        relevant=[entry for entry in links if str(get(entry,'actividad')) in targets]
        field='proporcion' if any('proporcion' in entry for entry in relevant) else (
            'horas' if any('horas' in entry for entry in relevant) else '')
        refs=[item['actividad'] for item in relevant if 'actividad' in item]
        if not refs and 'actividad' in row and 'hoja' in row['actividad']:
            refs.append(row['actividad'])
        if status=='propuesta':
            if reference:=row.get('nombre') or row.get('recurso'):
                refs.append(reference)
            refs.extend(activity_rows[target]['actividad'] for target in targets if target in activity_rows)
        if base:
            refs.append(base)
        trace=evidence_text(refs)
        if status=='propuesta' and metrics:
            if base:
                trace+=f'. Inductor declarado: {base["valor"]}. Destino propuesto por la naturaleza del recurso.'
            else:
                basis='Asignación directa a la actividad propuesta' if len(targets)==1 else 'Reparto entre las actividades propuestas'
                trace+=f'. Sin inductor declarado. {basis} según la naturaleza del recurso, pendiente de aprobación.'
        if not field:
            edges_from(origin,[next_layer[target] for target in targets],status,trace)
            continue
        method='percentage' if field=='proporcion' else 'quantity'
        for target in targets:
            ident=next_layer[target]
            edges.append({'source':origin,'target':ident,'method':method,'unit':'horas' if field=='horas' else '',
                          'estado':status,'evidencia':trace})
            rows=[item for item in relevant if str(get(item,'actividad'))==target]
            value,refs=sum_field(rows,field)
            if field=='proporcion' and len(rows)>1:
                known={numeric(get(item,field)) for item in rows}
                value=next(iter(known)) if len(known)==1 else None
            mapping('Inductores',f'{origin} → {ident}','valor',value,refs,
                    'Suma de horas reportadas para el mismo par' if field=='horas' and len(refs)>1 else None)
    if 'CA' in route_types:
        for key,ident in layers['CA'].items():
            edges_from(ident,[target for target in activity_centers.get(key,[]) if target] or layers['AC'].values())

    if 'AC' in route_types:
        for key,ident in layers['AC'].items():
            declared=activity_rows.get(key,{}).get('base')
            unit=driver_kind(declared['valor']) if declared else ''
            if unit and metrics and all(unit in metrics.get(obj,{}) for obj in objects):
                for obj in objects:
                    value,refs,rule=metrics[obj][unit]
                    target=layers['OC'][obj]
                    edges.append({'source':ident,'target':target,'method':'quantity','unit':unit,
                                  'estado':'documentada','evidencia':evidence_text([declared,*refs])})
                    mapping('Inductores',f'{ident} → {target}','valor',value,[declared,*refs],rule)
                continue
            recorded=documented_hours.get(key,{})
            candidates={**year_hours.get(key,{}),**recorded}
            if candidates:
                for obj in objects:
                    if obj not in candidates or all(numeric(ref['valor'])==0 for ref in candidates[obj]):
                        continue
                    refs=recorded.get(obj,[])
                    values=[numeric(ref['valor']) for ref in refs]
                    if values and all(value==0 for value in values):
                        continue
                    target=layers['OC'][obj]
                    method='quantity' if recorded else 'percentage'
                    edges.append({'source':ident,'target':target,'method':method,'unit':'horas' if recorded else '',
                                  'estado':'documentada' if recorded else 'propuesta',
                                  'evidencia':evidence_text(candidates[obj])})
                    if values and all(value is not None for value in values):
                        mapping('Inductores',f'{ident} → {target}','valor',sum(values),refs,
                                'Suma de horas reportadas para el mismo par' if len(refs)>1 else None)
            else:
                edges_from(ident,layers['OC'].values(),'propuesta','Destinos del proceso compartido por validar')

    incoming={edge['target'] for edge in edges}
    orphaned={ident for ident in layers['AC'].values() if ident not in incoming}
    for node_ in nodes:
        if node_['id'] in orphaned:
            pending.append(f'Recurso que alimenta la actividad: {node_["name"]}')
    reachable={edge['source'] for edge in edges}
    for node_ in nodes:
        if node_['type']=='AC' and node_['id'] not in reachable:
            pending.append(f'Objeto atendido por la actividad: {node_["name"]}')
    if not edges:
        pending.append('Vínculos entre recursos y destinos')

    sales=sales_by_object
    production=grouped(scope(profile,'objetos'),'objeto')
    for key,ident in layers['OC'].items():
        units,refs=sum_field(production.get(key,[]),'cantidad')
        entries=sales.get(key,[])
        if units is None and entries and all(normalized(row.get('cantidad',{}).get('encabezado','')) ==
                                             'cantidad de servicios' for row in entries):
            units,refs=sum_field(entries,'cantidad')
        if key not in metrics:
            mapping('Objetos',ident,'cantidad',units,refs,'Suma de cantidades del periodo' if len(refs)>1 else None)
        for field,target in (('ventas','ventas_netas'),('unidades_vendidas','cantidad_vendida'),
                             ('costo_ventas','costo_ventas_reportado')):
            value,refs=sum_field(entries,field)
            if field=='ventas' and value is None and entries and all(numeric(get(row,'cantidad'))==1 for row in entries):
                value,refs=sum_field(entries,'valor_venta')
            mapping('Objetos',ident,target,value,refs,'Suma de registros del periodo' if len(refs)>1 else None)

    costs=defaultdict(list)
    for row in scope(profile,'gastos'):
        role=cost_destination(get(row,'gasto'))
        if role in OPERATING_DESTINATIONS:
            value,refs=sum_field([row],'importe')
            costs[role].append((value,refs))
    for row in scope(profile,'recursos'):
        role=cost_destination(get(row,'destino') or get(row,'tipo'))
        if role in OPERATING_DESTINATIONS:
            costs[role].append(sum_field([row],'importe'))
    for role,row,activity,value,refs in personnel:
        if role in OPERATING_DESTINATIONS:
            costs[role].append((value,refs))
    for role,entries in costs.items():
        if entries and all(value is not None for value,_ in entries):
            mapping('Gastos',role,'importe',sum(value for value,_ in entries),
                    [ref for _,refs in entries for ref in refs],'Suma de gastos identificados en el periodo')

    model={'name':route,'nodes':nodes,'edges':edges}
    try:
        validate_model(model)
    except ValueError as exc:
        model['borrador']=True
        pending.append(str(exc))
    mapped={(item['tabla'],item['elemento'],item['campo']) for item in mappings}
    counts={
        'importes de recursos':sum(('Recursos',ident,'importe_reportado') not in mapped for ident in layers['EC'].values()),
        'bases de reparto':sum(edge['method']!='direct' and (
            'Inductores',f'{edge["source"]} → {edge["target"]}','valor'
        ) not in mapped for edge in edges),
        'cantidades de objetos':sum(('Objetos',ident,'cantidad') not in mapped for ident in layers['OC'].values()),
    }
    pending.extend(f'{count} {label}' for label,count in counts.items() if count)
    missing_bases=[str(get(row,'nombre') or name) for name,row in resources.items()
                   if name not in bases_recurso and not get(row,'base')]
    if metrics and missing_bases:
        pending.append('Recursos sin inductor declarado: '+', '.join(missing_bases))
    if not selected_periods(profile):
        pending.append('Elegir el periodo antes de trasladar cifras')
    return model,mappings,pending
