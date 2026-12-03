"""Contratos revisables; una propuesta de IA nunca equivale a confirmación."""
import json


def parse_profile(text):
    profile=json.loads(text) if isinstance(text,str) else text
    if not isinstance(profile,dict):raise ValueError('La interpretación de fuentes no tiene el formato esperado.')
    profile=dict(profile)
    for field in ('empresa','sistema_actual','moneda'):
        if not isinstance(profile.get(field),str):raise ValueError(f'La interpretación necesita el campo {field}.')
    for field in ('periodos','objetos','pendientes','evidencias'):
        if not isinstance(profile.get(field),list) or any(not isinstance(v,str) for v in profile[field]):raise ValueError(f'La interpretación necesita una lista de {field}.')
    if not isinstance(profile.get('rubro',''),str):
        raise ValueError('El rubro debe ser texto.')
    if not isinstance(profile.get('completos',[]),list) or any(not isinstance(v,str) for v in profile.get('completos',[])):
        raise ValueError('Los datos completos deben ser una lista de textos.')
    profile['estado']='propuesta'
    return profile


def merge_profile_advice(local, offered):
    """Una interpretación no modifica los hechos leídos ni crea referencias fuente."""
    result=dict(local)
    try:
        reply=parse_profile(offered)
    except ValueError:
        return result, False
    suggestions={key:reply[key] for key in ('empresa','rubro','sistema_actual','moneda','periodos','objetos')
                 if reply.get(key) and not local.get(key)}
    result['sugerencias_ia']=suggestions
    return result, True


def profile_text(profile):
    from .source_profile import period_label
    return '\n'.join([
        f'Empresa en el Excel: {profile["empresa"] or "Sin dato confirmado"}',
        f'Sistema de referencia: {profile["sistema_actual"] or "Sin dato confirmado"}',
        f'Moneda: {profile["moneda"] or "Sin dato confirmado"}',
        'Periodos: '+(', '.join(period_label(p) for p in profile['periodos']) or 'Sin dato confirmado'),
        f'Objetos de costo ({len(profile["objetos"])}): '+(', '.join(profile['objetos'][:22]) or 'Sin dato confirmado'),
        'Pendientes: '+('; '.join(profile['pendientes']) or 'Ninguno declarado'),
        'Fuentes: '+'; '.join(profile['evidencias']),
    ])
