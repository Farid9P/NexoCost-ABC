"""Contratos revisables; una propuesta de IA nunca equivale a confirmación."""
import json


def parse_profile(text):
    profile=json.loads(text)
    if not isinstance(profile,dict):raise ValueError('La interpretación de fuentes no tiene el formato esperado.')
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


def profile_text(profile):
    return '\n'.join([
        f'Empresa detectada: {profile["empresa"]}',
        f'Sistema actual: {profile["sistema_actual"]}',
        f'Moneda: {profile["moneda"]}',
        'Periodos: '+', '.join(profile['periodos']),
        'Objetos de costo: '+', '.join(profile['objetos']),
        'Pendientes: '+('; '.join(profile['pendientes']) or 'Ninguno declarado'),
        'Fuentes: '+'; '.join(profile['evidencias']),
    ])
