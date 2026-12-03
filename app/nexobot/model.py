"""Motor ABC de grafo acíclico; las asignaciones se calculan localmente."""
from __future__ import annotations
from decimal import Decimal, InvalidOperation
from collections import defaultdict, deque


def number(value, label, allow_zero=True):
    try:
        n=Decimal(str(value))
    except (InvalidOperation,TypeError):
        raise ValueError(f'{label}: falta un número válido.') from None
    if not n.is_finite() or n<0 or (not allow_zero and not n):
        raise ValueError(f'{label}: se requiere un número {"positivo" if not allow_zero else "no negativo"}.')
    return n


def validate_model(model):
    nodes=model.get('nodes',[]); edges=model.get('edges',[])
    if not nodes or not edges:
        raise ValueError('Defina elementos y conexiones del modelo.')
    ids=[n.get('id') for n in nodes]
    if any(not isinstance(i,str) or not i.strip() for i in ids) or len(set(ids))!=len(ids):
        raise ValueError('Los identificadores de elementos deben ser únicos.')
    if any(not isinstance(n.get('name'),str) or not n['name'].strip() for n in nodes):
        raise ValueError('Cada elemento necesita un nombre comprensible.')
    if len(nodes)>100 or len(edges)>500:
        raise ValueError('El modelo supera el límite de 100 elementos o 500 conexiones.')
    types={n['id']:n.get('type') for n in nodes}
    if any(t not in ('EC','CA','AC','OC') for t in types.values()):
        raise ValueError('Tipos admitidos: EC, CA, AC y OC.')
    if 'EC' not in types.values() or 'OC' not in types.values():
        raise ValueError('El modelo requiere recursos y objetos de costo.')
    indegree=dict.fromkeys(ids,0); outgoing=defaultdict(list); seen=set()
    for e in edges:
        a,b=e.get('source'),e.get('target')
        if a not in types or b not in types or (a,b) in seen:
            raise ValueError('Conexión duplicada o con destino/origen desconocido.')
        if types[a]=='OC' or types[b]=='EC':
            raise ValueError('Los objetos son destinos finales y los recursos son orígenes.')
        if e.get('method') not in ('direct','percentage','quantity'):
            raise ValueError('Regla de asignación desconocida.')
        if e['method']=='quantity' and not e.get('unit'):
            raise ValueError('Indique la unidad del inductor.')
        seen.add((a,b)); outgoing[a].append(e);indegree[b]+=1
    for ident,kind in types.items():
        if kind!='OC' and not outgoing[ident]:
            raise ValueError(f'{ident}: falta la ruta hacia un objeto de costo.')
        if kind!='EC' and not indegree[ident]:
            raise ValueError(f'{ident}: no recibe costos de ningún origen.')
        routes=outgoing[ident]
        if len({e['method'] for e in routes})>1:
            raise ValueError(f'{ident}: use una misma regla para distribuir su costo.')
        if routes and routes[0]['method']=='direct' and len(routes)!=1:
            raise ValueError(f'{ident}: la asignación directa requiere un único destino.')
        if len({e.get('unit') for e in routes if e['method']=='quantity'})>1:
            raise ValueError(f'{ident}: las unidades de reparto deben coincidir.')
    queue=deque(i for i in ids if not indegree[i]); order=[]
    while queue:
        a=queue.popleft();order.append(a)
        for e in outgoing[a]:
            indegree[e['target']]-=1
            if not indegree[e['target']]:queue.append(e['target'])
    if len(order)!=len(ids):
        raise ValueError('El modelo contiene un reparto circular.')
    return order


def calculate(model, costs, drivers, units):
    order=validate_model(model)
    balances=defaultdict(Decimal); detail=[]; nodes={n['id']:n for n in model['nodes']}
    for ident in order:
        if nodes[ident]['type']=='EC':balances[ident]=number(costs.get(ident),ident)
        routes=[e for e in model['edges'] if e['source']==ident]
        if not routes:continue
        method=routes[0]['method']
        weights=[Decimal(1) if method=='direct' else number(drivers.get((ident,e['target'])),f'{ident} → {e["target"]}') for e in routes]
        total=sum(weights)
        if not total:raise ValueError(f'{ident}: la base de reparto es cero.')
        if method=='percentage' and abs(total-Decimal(1))>Decimal('0.000000001'):
            raise ValueError(f'{ident}: las participaciones deben sumar 100 %.')
        for e,w in zip(routes,weights):
            amount=balances[ident]*w/total
            balances[e['target']]+=amount
            detail.append({'Origen':ident,'Destino':e['target'],'Elemento origen':nodes[ident]['name'],'Elemento destino':nodes[e['target']]['name'],
                           'Regla':method,'Costo del origen':str(balances[ident]),'Base':str(w),'Base total':str(total),'Participacion':str(w/total),'Costo':str(amount),
                           'Formula':f'{balances[ident]} × {w} / {total} = {amount}'})
    results=[]
    for ident,n in nodes.items():
        if n['type']=='OC':
            q=number(units.get(ident),f'Cantidad de {ident}',False)
            results.append({'Objeto':n.get('name',ident),'id':ident,'Cantidad':str(q),'Costo total':str(balances[ident]),'Costo unitario':str(balances[ident]/q)})
    return {'asignaciones':detail,'objetos':results}


def default_model():
    return {'name':'Modelo 1 · EC → AC → OC','nodes':[{'id':'EC1','name':'Recurso por definir','type':'EC'},{'id':'AC1','name':'Actividad por definir','type':'AC'},{'id':'OC1','name':'Objeto por definir','type':'OC'}], 'edges':[{'source':'EC1','target':'AC1','method':'direct','unit':''},{'source':'AC1','target':'OC1','method':'direct','unit':''}]}
