"""Prepara entradas de una plantilla sin ejecutar el motor de costeo."""
from collections import defaultdict
from decimal import Decimal, ROUND_DOWN
import re
from statistics import median

from .conversation import normalized
from .model import number
from .source_model import base_field, evidence_text, scope, unique
from .source_profile import get, numeric, period_label


ONE=Decimal(1)
TOL=Decimal('0.000000001')
PRECISION=Decimal('0.000000000001')
BASE_LABEL={'horas':'horas de trabajo','area':'superficie','trabajadores':'número de trabajadores'}


def key(row):
    return row['tabla'],row['elemento'],row['campo']


def fraction(values,total=ONE):
    if not values or any(v is None or v<0 for v in values) or sum(values)<=0:
        return None
    denomination=sum(values)
    rounded=[(total*value/denomination).quantize(PRECISION,rounding=ROUND_DOWN) for value in values]
    # El residuo de redondeo va al último destino que realmente tiene base.
    index=max(i for i,value in enumerate(values) if value>0)
    rounded[index]+=total-sum(rounded)
    return rounded


def filename(company,period):
    label=period_label(period or '').replace(' de ',' ')
    parts=[]
    for value,fallback in (((company or '').upper(),'Empresa'),(label,'Periodo')):
        safe=re.sub(r'[<>:"/\\|?*\x00-\x1f]+',' ',value or '')
        safe=re.sub(r'[\s.]+','_',safe).strip('_-. ')[:75]
        parts.append(safe or fallback)
    return 'Plantilla_Final_'+'_'.join(parts)+'.xlsx'


def amount(row,field):
    return numeric(get(row,field))


def words(text):
    tokens=set(normalized(text).split())-{'de','del','el','la','en','y','los','las','para','por','oficina'}
    if 'electrica' in tokens or 'electricidad' in tokens:
        tokens.discard('electrica')
        tokens.discard('energia')
        tokens.add('electricidad')
    return tokens


def mentions(rule,resource):
    labels=[words(part) for part in re.split(r'[,;]|\s+y\s+',str(get(rule,'participantes') or ''),flags=re.I)]
    ident=normalized(get(resource,'recurso') or '')
    name=words(get(resource,'nombre') or '')
    return any(part and ((ident and ident in part) or (name and (part<=name or name<=part))) for part in labels)


def read_weights(rows,names,field):
    if not field or not all(name in rows for name in names):
        return None
    records=[rows[name] for name in names]
    values=[amount(row,field) for row in records]
    if any(value is None for value in values) or sum(values)<=0:
        return None
    return values,[row[field] for row in records]


class AllocationEvidence:
    def __init__(self,profile,model):
        self.profile=profile
        self.nodes={node['id']:node for node in model['nodes']}
        self.centers=unique(scope(profile,'centros'),'centro')
        self.resources=unique(scope(profile,'recursos'),'recurso')
        by_name=defaultdict(list)
        for record in self.resources.values():
            by_name[normalized(get(record,'nombre') or get(record,'recurso'))].append(record)
        self.resources_by_name={name:entries[0] for name,entries in by_name.items() if len(entries)==1}
        self.rules=scope(profile,'bases')
        self.hours=defaultdict(lambda:defaultdict(list))
        activity_names={str(get(row,'actividad')):str(get(row,'nombre') or get(row,'actividad'))
                        for row in scope(profile,'actividades')}
        for row in scope(profile,'horas_oc'):
            activity=get(row,'actividad') or get(row,'centro')
            obj=get(row,'objeto')
            if activity and obj and 'horas' in row:
                name=activity_names.get(str(activity),str(activity))
                self.hours[name][str(obj)].append(row['horas'])
        self.support=[name for name,row in self.centers.items()
                      if normalized(get(row,'tipo_centro')) in ('servicio','apoyo','soporte','auxiliar')]
        self.production=[name for name,row in self.centers.items()
                         if normalized(get(row,'tipo_centro')) in ('produccion','productivo','produccion principal','operativo')]
        self.service_projection=self.project_support()

    def project_support(self):
        """Colapsa un reparto escalonado solo si el Excel especifica base, orden y destinos."""
        if not self.support or not self.production or len(self.support)+len(self.production)!=len(self.centers):
            return {}
        rules=[row for row in self.rules if 'servicio' in normalized(get(row,'etapa'))
               and 'productiv' in normalized(get(row,'etapa')) and 'escalonado' in normalized(get(row,'base'))]
        if len(rules)!=1:
            return {}
        rule=rules[0]
        text=normalized(get(rule,'base'))
        if len(self.support)>1 and not ('primero' in text and any(word in text for word in ('despues','luego'))):
            return {}
        positions={}
        if len(self.support)==1:
            positions[self.support[0]]=0
        else:
            for name in self.support:
                labels=[match.start() for token in words(name) if len(token)>3 and
                        (match:=re.search(r'\b'+re.escape(token)+r'\b',text))]
                if not labels:
                    return {}
                positions[name]=min(labels)
        if len(set(positions.values()))!=len(self.support):
            return {}
        sorted_support=sorted(self.support,key=positions.get)
        projection={}
        for index in range(len(sorted_support)-1,-1,-1):
            name=sorted_support[index]
            targets=sorted_support[index+1:]+self.production
            weights=read_weights(self.centers,targets,base_field(get(rule,'base')))
            if not weights:
                return {}
            values,refs=weights
            shares=fraction(values)
            results=dict.fromkeys(self.production,Decimal(0))
            for target,share in zip(targets,shares):
                if target in projection:
                    other,extra,_=projection[target]
                    refs.extend(extra)
                    for production,portion in other.items():
                        results[production]+=share*portion
                else:
                    results[target]+=share
            projection[name]=(results,[rule['base'],*refs],
                              'Reparto escalonado documentado de centros de servicio')
        return projection

    def production_weights(self,field):
        """Proyecta las bases hacia los centros productivos sin sumar el apoyo dos veces."""
        if not self.production or set(self.support)!=self.service_projection.keys():
            return None
        if len(self.support)+len(self.production)!=len(self.centers):
            return None
        names=list(self.centers)
        initial=read_weights(self.centers,names,field)
        if not initial:
            return None
        weights,refs=initial
        indexed=dict(zip(names,weights))
        result={name:indexed[name] for name in self.production}
        for support,(derived,extra,_) in self.service_projection.items():
            for target,value in derived.items():
                result[target]+=indexed[support]*value
            refs.extend(extra)
        return result,refs

    def work_hours(self,name,targets):
        values=self.hours.get(name,{})
        if not all(values.get(obj) for obj in targets):
            return None
        records=[values[obj] for obj in targets]
        numerics=[[numeric(ref['valor']) for ref in refs] for refs in records]
        if any(value is None for amounts in numerics for value in amounts):
            return None
        return [sum(amounts) for amounts in numerics],[ref for refs in records for ref in refs]

    def documented(self,origin,targets):
        node=self.nodes[origin]
        name=node['name']
        names=[self.nodes[target]['name'] for target in targets]
        kind=self.nodes[targets[0]]['type']
        if node['type']=='CA' and name in self.service_projection:
            results,refs,rule=self.service_projection[name]
            if set(names)==set(results):
                return [results[key] for key in names],refs,rule
        if node['type']=='AC' and kind=='OC':
            hours=self.work_hours(name,names)
            if hours:
                return (*hours,'Horas por actividad y objeto del Excel')
        resource=self.resources_by_name.get(normalized(name)) if node['type']=='EC' else None
        if resource:
            rules=[row for row in self.rules if 'centro' in normalized(get(row,'etapa')) and
                   ('departamento' in normalized(get(row,'etapa')) or 'recurso' in normalized(get(row,'etapa')))
                   and mentions(row,resource) and base_field(get(row,'base'))]
            if len(rules)==1:
                rule=rules[0]
                field=base_field(get(rule,'base'))
                refs_rule=[rule['base'],rule.get('participantes',rule['base'])]
                if kind in ('CA','AC') and set(names)==set(self.centers):
                    weights=read_weights(self.centers,names,field)
                    if weights:
                        return weights[0],[*refs_rule,*weights[1]],f'Base documentada: {BASE_LABEL[field]}'
                projection=self.production_weights(field)
                if not projection:
                    return None
                results,refs=projection
                title=f'Base documentada por {BASE_LABEL[field]}'
                if self.support:
                    title+=' con reparto escalonado de apoyo'
                if kind=='AC' and set(names)==set(results):
                    return [results[name] for name in names],[*refs_rule,*refs],title
                if kind=='OC':
                    combined=[Decimal(0)]*len(names)
                    for center,weight in results.items():
                        if weight==0:
                            continue
                        hours=self.work_hours(center,names)
                        shares=fraction(hours[0]) if hours else None
                        if shares is None:
                            return None
                        refs.extend(hours[1])
                        combined=[total+weight*part for total,part in zip(combined,shares)]
                    return combined,[*refs_rule,*refs],title+' y horas por objeto'
        return None

    def candidates(self,origin,targets):
        node=self.nodes[origin]
        names=[self.nodes[target]['name'] for target in targets]
        kind=self.nodes[targets[0]]['type']
        resource=self.resources_by_name.get(normalized(node['name']),{})
        if kind in ('AC','CA') and all(name in self.centers for name in names):
            declared=base_field(get(resource,'base'))
            fields=[declared,'horas'] if declared else ['horas']
            semantic=words(node['name'])
            if semantic & {'alquiler','limpieza','seguro','edificio','infraestructura'}:
                fields.append('area')
            if semantic & {'personal','suministros','utiles','empleados','nomina'} or {'mano','obra'}<=semantic:
                fields.append('trabajadores')
            for field in dict.fromkeys(fields):
                weights=read_weights(self.centers,names,field)
                if weights:
                    refs=[*weights[1]]
                    if declared==field:
                        refs.append(resource['base'])
                    yield (weights[0],refs,f'Reparto estimado por {BASE_LABEL[field]}',
                           'La base se conoce para los destinos. El Excel no confirma este reparto para el origen seleccionado.',
                           'Media' if field==declared else 'Alta')
        elif kind=='OC' and node['type']=='EC':
            # En ausencia de un inductor directo, las horas de cada objeto son una aproximación observable.
            refs_by_object=defaultdict(list)
            for records in self.hours.values():
                for obj,refs in records.items():
                    refs_by_object[obj].extend(refs)
            if all(refs_by_object[name] for name in names):
                records=[refs_by_object[name] for name in names]
                if all(numeric(ref['valor']) is not None for refs in records for ref in refs):
                    yield ([sum(numeric(ref['valor']) for ref in refs) for refs in records],
                           [ref for refs in records for ref in refs],'Reparto estimado por horas totales por objeto',
                           'Las horas representan intensidad de trabajo, aunque no acreditan consumo del recurso.', 'Alta')


def propose(profile,model,mappings,report=lambda _stage:None):
    """Combina entradas originales, derivaciones y propuestas separadas por origen."""
    data=profile or {}
    kept={key(row):dict(row) for row in mappings}
    groups=[]
    source=data.get('archivo_fuente','')
    source_hash=next((r.get('sha256','') for r in mappings),'')
    nodes={node['id']:node for node in model['nodes']}
    report('Revisando información disponible')
    if data.get('datos_fuente'):
        for sheet_kind in ('objetos','ventas'):
            objects=unique(scope(data,sheet_kind),'objeto')
            for node in model['nodes']:
                row=objects.get(node['name'])
                if node['type']!='OC' or not row:
                    continue
                fields={'costo_ventas':'costo_ventas_reportado','unidades_vendidas':'cantidad_vendida',
                        'stock_unidades':'inventario_inicial_cantidad','stock_valor':'inventario_inicial_valor'}
                inventory_complete=all(amount(row,f) is not None for f in ('unidades_vendidas','stock_unidades','stock_valor'))
                for field,target in fields.items():
                    if amount(row,field) is not None and (field=='costo_ventas' or inventory_complete):
                        value=make_row('Objetos',node['id'],target,amount(row,field),[row[field]],source,source_hash,'Valor fuente')
                        kept.setdefault(key(value),value)
        resource_rows=unique(scope(data,'recursos'),'recurso')
        by_label=defaultdict(list)
        for ident,row in resource_rows.items():
            by_label[normalized(get(row,'nombre') or ident)].append(row)
        for node in model['nodes']:
            ident=node['id']
            matches=by_label[normalized(node['name'])]
            if node['type']!='EC' or len(matches)!=1 or ('Recursos',ident,'importe_reportado') in kept:
                continue
            row=matches[0]
            if 'importe' not in row and all(amount(row,field) is not None for field in ('cantidad','precio')):
                for field,target in (('cantidad','cantidad'),('precio','costo_unitario')):
                    value=make_row('Recursos',ident,target,amount(row,field),[row[field]],source,source_hash,'Valor fuente')
                    kept.setdefault(key(value),value)
        costs=defaultdict(list)
        for row in scope(data,'gastos'):
            label=normalized(get(row,'gasto'))
            if label in ('administrativos','gastos administrativos','gastos de administracion'):
                costs['Administrativos'].append(row)
            elif label in ('comerciales','gastos comerciales','gastos de ventas'):
                costs['Comerciales'].append(row)
            elif label in ('financieros','gastos financieros'):
                costs['Financieros'].append(row)
        for label,entries in costs.items():
            if len(entries)==1 and amount(entries[0],'importe') is not None:
                row=entries[0]
                value=make_row('Gastos',label,'importe',amount(row,'importe'),[row['importe']],source,source_hash,'Valor fuente')
                kept.setdefault(key(value),value)
    report('Calculando bases de reparto')
    evidence=AllocationEvidence(data,model) if data.get('datos_fuente') else None
    outgoing=defaultdict(list)
    for edge in model['edges']:
        outgoing[edge['source']].append(edge)
    unproven=[]
    for origin,edges in outgoing.items():
        method=edges[0]['method']
        if method=='direct':
            continue
        known={}
        blanks=[]
        for edge in edges:
            target=edge['target']
            existing=kept.get(('Inductores',f'{origin} → {target}','valor'))
            if existing is None:
                blanks.append(target)
            else:
                known[target]=number(existing['valor'],'Base de reparto')
        if not blanks:
            continue
        if method=='percentage' and sum(known.values())>ONE+TOL:
            continue
        targets=[edge['target'] for edge in edges]
        remaining=max(Decimal(0),ONE-sum(known.values()))
        documented=evidence.documented(origin,targets) if evidence else None
        if method=='percentage' and len(blanks)==1 and known:
            refs=[kept[('Inductores',f'{origin} → {target}','valor')] for target in known]
            row=make_row('Inductores',f'{origin} → {blanks[0]}','valor',remaining,[],source,source_hash,'Complemento de las participaciones conocidas hasta 100 %')
            row['origen']='; '.join(ref.get('origen') or f'{ref["hoja"]}!{ref["celda"]}' for ref in refs)
            kept[key(row)]=row
            continue
        if documented:
            raw,refs,rule=documented
            proportions=fraction(raw) if method=='percentage' else None
            consistent=(proportions is not None and all(abs(proportions[targets.index(target)]-value)<=TOL
                                                           for target,value in known.items())
                        if method=='percentage' else rule=='Horas por actividad y objeto del Excel'
                        and normalized(edges[0].get('unit')) in ('horas','hora','h'))
            if consistent:
                required=[raw[targets.index(target)] for target in blanks]
                values=fraction(required,remaining) if method=='percentage' else required
                if values is not None and (method=='percentage' or sum(values)+sum(known.values())>0):
                    for target,value in zip(blanks,values):
                        row=make_row('Inductores',f'{origin} → {target}','valor',value,refs,source,source_hash,rule)
                        kept[key(row)]=row
                    continue
        unproven.append((origin,method,targets,blanks,remaining,edges[0].get('unit'),known))
    report('Identificando datos faltantes')
    report('Preparando estimaciones')
    for origin,method,targets,blanks,remaining,unit,known in unproven:
        options=[]
        if evidence and method=='percentage':
            options=list(evidence.candidates(origin,targets))
        elif evidence and method=='quantity' and normalized(unit) in ('hora','horas','h'):
            options=[item for item in evidence.candidates(origin,targets) if 'horas' in item[2]]
        if not options and method=='quantity' and len(known)>=2:
            middle=median(known.values())
            actual=[kept[('Inductores',f'{origin} → {target}','valor')] for target in known]
            refs=[{'hoja':r['hoja'],'celda':r['celda'],'encabezado':'Base informada'} for r in actual
                  if r.get('hoja') and r.get('celda')]
            if middle>0 and len(refs)>=2:
                options.append(([middle]*len(targets),refs,'Mediana de inductores del mismo origen y unidad',
                                'Las mediciones corresponden al mismo origen y unidad. Los destinos pueden tener consumos distintos.',
                                'Alta'))
        alternatives=[]
        for raw,refs,rule,justification,risk in options:
            weights=[raw[targets.index(target)] for target in blanks]
            values=fraction(weights,remaining) if method=='percentage' else weights
            if values is None or not refs or method=='quantity' and sum(values)<=0:
                continue
            estimates=[]
            for target,value in zip(blanks,values):
                row=make_row('Inductores',f'{origin} → {target}','valor',value,refs,source,source_hash,rule)
                row.update(tipo='estimado',grupo=origin,dato=f'{nodes[origin]["name"]} → {nodes[target]["name"]}',
                           justificacion=justification,incertidumbre=risk,estado='propuesta',
                           metodo=method)
                estimates.append(row)
            alternatives.append({'criterio':rule,'rows':estimates})
        if alternatives:
            groups.append({'id':origin,'label':nodes[origin]['name'],'options':alternatives,'selected':0})
    return {'mappings':list(kept.values()),'groups':groups}


def make_row(table,ident,field,value,refs,filename_,digest,rule):
    first=refs[0] if refs else {}
    return {'tabla':table,'elemento':ident,'campo':field,'valor':str(value),'archivo':filename_,
            'hoja':first.get('hoja',''),'celda':first.get('celda',''),'sha256':digest,
            'estado':'confirmada','origen':evidence_text(refs),'criterio':rule,
            'tipo':'original' if rule=='Valor fuente' else 'calculado'}


def selected_estimates(plan):
    return [row for group in plan['groups'] for row in group['options'][group['selected']]['rows']]


def validate_distributions(model,rows):
    mapping={key(row):row for row in rows}
    shares=defaultdict(list)
    for edge in model['edges']:
        origin,target=edge['source'],edge['target']
        method=edge['method']
        row=mapping.get(('Inductores',f'{origin} → {target}','valor'))
        shares[(origin,method)].append(number(row['valor'],'Base de reparto') if row else None)
    labels={node['id']:node['name'] for node in model['nodes']}
    for (origin,method),values in shares.items():
        valid=[value for value in values if value is not None]
        total=sum(valid)
        complete=len(valid)==len(values)
        if method=='percentage' and (total>ONE+TOL or complete and abs(total-ONE)>TOL):
            raise ValueError(f'{labels[origin]}: los porcentajes deben sumar 100 % por origen.')
        if method=='quantity' and complete and not total:
            raise ValueError(f'{labels[origin]}: la base total debe ser mayor que cero.')


COLORS={'original':'FFFFFF','calculado':'DDF3E4','estimado':'FFF0B3',
        'opcional':'EDF0F3','pendiente':'FADADB'}


def split_alternatives(rows):
    """Guarda las alternativas parciales como referencia, sin activar sus reglas en el motor."""
    source={key(row):row for row in rows}
    omitted=set()
    for (table,ident,field) in source:
        if table=='Recursos' and field=='importe_reportado':
            pair={(table,ident,part) for part in ('cantidad','costo_unitario')}
            present=pair&source.keys()
            if len(present)==1:
                omitted.update(present)
        elif table=='Objetos' and field in ('cantidad_vendida','inventario_inicial_cantidad','inventario_inicial_valor'):
            inventory={(table,ident,part) for part in ('cantidad_vendida','inventario_inicial_cantidad','inventario_inicial_valor')}
            present=inventory&source.keys()
            if len(present)<3:
                omitted.update(present)
    kept=[row for row in rows if key(row) not in omitted]
    references=[{**row,'estado':'referencia de una alternativa incompleta'} for row in rows if key(row) in omitted]
    return kept,references


def entry_report(model,profile,mappings,estimates=()):
    """La clasificación refleja qué alternativas admite el motor en cada fila."""
    data=profile or {}
    effective,_=split_alternatives((*mappings,*estimates))
    source={key(row):row for row in effective}
    status,missing={},defaultdict(list)
    counters={'original':0,'calculado':0,'estimado':0}
    def has(table,ident,field):
        value=source.get((table,ident,field),{}).get('valor')
        return value not in (None,'')
    def mark(table,ident,field,required=False,default=None,invalid=False):
        identity=(table,ident,field)
        entry=source.get(identity)
        if invalid:
            state='pendiente'
        elif entry:
            state=entry.get('tipo') or ('calculado' if entry.get('criterio','Valor fuente')!='Valor fuente' else 'original')
        else:
            state=default or ('pendiente' if required else 'opcional')
        status[identity]=state
        if state=='pendiente':
            missing[f'{table} · {field.replace("_"," ")}'].append(ident)
        elif state in counters:
            counters[state]+=1

    mark('Periodo','Periodo','periodo',True, 'original' if len(data.get('periodos',[]))==1 else None)
    mark('Periodo','Periodo','moneda',True, 'original' if data.get('moneda') not in (None,'','desconocido') else None)
    for node in model['nodes']:
        ident=node['id']
        if node['type']=='EC':
            amount=has('Recursos',ident,'importe_reportado')
            qty=has('Recursos',ident,'cantidad')
            unit=has('Recursos',ident,'costo_unitario')
            mark('Recursos',ident,'importe_reportado',not (amount or qty or unit))
            mark('Recursos',ident,'cantidad',not amount and unit)
            mark('Recursos',ident,'costo_unitario',not amount and qty)
        elif node['type']=='OC':
            units=source.get(('Objetos',ident,'cantidad'),{}).get('valor')
            mark('Objetos',ident,'cantidad',True,invalid=units is not None and number(units,'Cantidad del objeto')<=0)
            mark('Objetos',ident,'ventas_netas')
            inventory=('cantidad_vendida','inventario_inicial_cantidad','inventario_inicial_valor')
            selected=any(has('Objetos',ident,field) for field in inventory)
            mark('Objetos',ident,'costo_ventas_reportado')
            for field in inventory:
                mark('Objetos',ident,field,selected)
    for edge in model['edges']:
        ident=f'{edge["source"]} → {edge["target"]}'
        direct=edge['method']=='direct'
        mark('Inductores',ident,'valor',not direct,'calculado' if direct else None)
    for expense in ('Administrativos','Comerciales','Financieros'):
        mark('Gastos',expense,'importe')
    return {'status':status,'missing':dict(missing),'counts':counters}
