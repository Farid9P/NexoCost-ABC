"""Edición de vínculos antes de aprobar un modelo ABC."""
from collections import defaultdict

from .model import validate_model


ROUTE_PAIRS = {('EC','CA'), ('EC','AC'), ('EC','OC'), ('CA','AC'), ('AC','OC')}


def add_relation(model, edges, source, target, *, status='manual', evidence=''):
    kinds={node['id']:node['type'] for node in model['nodes']}
    if (kinds.get(source),kinds.get(target)) not in ROUTE_PAIRS:
        raise ValueError('Elija un origen y un destino compatibles con el flujo ABC.')
    if any(edge['source']==source and edge['target']==target for edge in edges):
        raise ValueError('Esta relación ya existe.')
    edges.append({'source':source, 'target':target, 'method':'direct', 'unit':'',
                  'estado':status, 'evidencia':evidence or 'Destino indicado por el usuario'})


def update_model(model, edges):
    outgoing=defaultdict(list)
    edges=[dict(edge) for edge in edges]
    for edge in edges:
        outgoing[edge['source']].append(edge)
    for group in outgoing.values():
        if len(group)==1 or all(edge['method']!='direct' for edge in group):
            continue
        measured=next((edge for edge in group if edge['method']!='direct'), None)
        method, unit=(measured['method'],measured.get('unit','')) if measured else ('percentage','')
        for edge in group:
            edge.update(method=method,unit=unit)
    updated={**model,'edges':edges}
    updated.pop('borrador',None)
    try:
        validate_model(updated)
    except ValueError as exc:
        updated['borrador']=True
        return updated,str(exc)
    return updated,''


def reviewable(edge):
    return edge.get('estado') in ('propuesta','manual')
