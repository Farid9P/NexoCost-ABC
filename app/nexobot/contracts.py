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


def source_suggestions(entries, source):
    from .source_profile import BRANCHES, REQUIRED, excluded_sheet
    if not isinstance(entries,list) or len(entries)>20:
        raise ValueError('La interpretación de tablas no tiene el formato esperado.')
    sheets={sheet['hoja']:sheet for sheet in source['hojas'] if not excluded_sheet(sheet['hoja'])}
    output={}
    for entry in entries:
        if not isinstance(entry,dict):
            continue
        title,kind=entry.get('hoja'),entry.get('tipo')
        header,columns=entry.get('fila_encabezados'),entry.get('columnas')
        if not isinstance(title,str) or title not in sheets or not isinstance(kind,str) or kind not in BRANCHES:
            continue
        if type(header) is not int or not 1<=header<=50 or not isinstance(columns,list):
            continue
        sheet=sheets[title]
        if sheet.get('tipo_lectura') and (
                sheet['tipo_lectura']!=kind or sheet.get('fila_encabezados')!=header):
            continue
        known=sheet.get('columnas_leidas',{})
        allowed={field for field in BRANCHES[kind]}
        inferred={}
        for item in columns:
            if not isinstance(item,dict):
                continue
            field,col=item.get('campo'),item.get('columna')
            if (isinstance(field,str) and field in allowed and field not in known and
                    type(col) is int and 1<=col<=100 and col-1 not in known.values()):
                inferred[field]=col-1
        if inferred and set(REQUIRED[kind])<=(known.keys()|inferred.keys()) and len(inferred)==len(set(inferred.values())):
            output[title]={'tipo':kind,'fila_encabezados':header,'columnas':inferred}
    return output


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
