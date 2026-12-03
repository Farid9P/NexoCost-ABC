"""Contexto de una sola costificación y selección local de alternativas vigentes."""
import re
from unicodedata import combining, normalize
from uuid import uuid4


def normalized(text):
    clean = ''.join(c for c in normalize('NFKD', str(text).casefold()) if not combining(c))
    return ' '.join(re.findall(r'[a-z0-9]+', clean))


def fresh_state(previous=None, same_costing=False):
    previous = previous or {}
    return {
        'fase': 'fuentes', 'fuentes': [], 'mensajes': [],
        'voz': previous.get('voz', False),
        'proceso': (previous.get('proceso') if same_costing else None) or uuid4().hex,
    }


def affirmative(text):
    text = normalized(text)
    if text in {'si', 'confirmo', 'acepto', 'de acuerdo', 'si confirmo', 'si acepto', 'si estoy de acuerdo'}:
        return True
    if text in {'no', 'rechazo', 'no confirmo', 'no acepto', 'todavia no'}:
        return False
    return None


def selected_option(text, options):
    query = normalized(text)
    numeric = re.fullmatch(r'(?:(?:elijo|selecciono|prefiero|quiero) )?(?:la |el )?(?:opcion |numero )?(\d+)(?: opcion)?', query)
    ordinal = re.fullmatch(r'(?:(?:elijo|selecciono|prefiero|quiero) )?(?:la |el )?(primera|primero|segunda|segundo|tercera|tercero|cuarta|cuarto|quinta|quinto)(?: opcion)?', query)
    if numeric or ordinal:
        index = int(numeric[1]) - 1 if numeric else {
            'primer': 0, 'segund': 1, 'tercer': 2, 'cuart': 3, 'quint': 4,
        }[ordinal[1][:-1]]
        return next((i for i,option in enumerate(options) if option.get('numero',i+1)==index+1),-1)
    stripped = re.sub(r'^(?:(?:yo )?(?:prefiero|elijo|selecciono|quiero|me quedo con) )?(?:la |el )?', '', query)
    hits = []
    for index, option in enumerate(options):
        label = option['label']
        aliases = [label, *option.get('aliases', [])]
        labels=[normalized(alias) for alias in aliases]
        if any(stripped == label or (len(stripped) >= 8 and len(label) >= 8 and
                (f' {stripped} ' in f' {label} ' or f' {label} ' in f' {stripped} ')) for label in labels):
            hits.append(index)
    return hits[0] if len(hits) == 1 else None


def clean_options(labels):
    options={}
    for raw in labels:
        if isinstance(raw,str):
            label=re.sub(r'^(?:(?:\d+[.)]|[•*-])\s*)+','',raw.strip())
            if label:
                options.setdefault(normalized(label),label)
    return [{'numero':index,'label':label} for index,label in enumerate(list(options.values())[:8],1)]


def compact_context(account, state, purpose, question=''):
    context = {
        'empresa': account['empresa'], 'tipo': account['tipo'],
        'nombre_registrado': account['nombre'], 'fase': state['fase'],
    }
    if purpose == 'web':
        return context
    if purpose=='perfil' and state.get('perfil_propuesto'):
        from .source_profile import BRANCHES
        profile=state['perfil_propuesto']
        context['catalogo_tablas']={kind:list(fields) for kind,fields in BRANCHES.items()}
        context['hechos_excel']={key:profile[key] for key in
            ('empresa','rubro','sistema_actual','moneda','periodos','objetos','pendientes','conflictos','evidencias') if key in profile}
        for key,value in context['hechos_excel'].items():
            if isinstance(value,list):
                context['hechos_excel'][key]=value[:24]
    for key in ('perfil_confirmado', 'modelo', 'error_validacion'):
        source = {'modelo': 'model', 'error_validacion': 'ultimo_error'}.get(key, key)
        if state.get(source):
            if key=='perfil_confirmado':
                context[key]={k:(v[:24] if isinstance(v,list) else v)
                              for k,v in state[source].items() if k in
                              ('empresa','rubro','moneda','periodos','objetos','pendientes','evidencias')}
            else:
                context[key]=state[source]
    if state.get('model') and state['fase'] in ('plantilla_preparando','plantilla_revision','plantilla','listo'):
        context['modelo_confirmado']=True
    if state.get('ruta_seleccionada'):
        context['ruta_seleccionada']=state['ruta_seleccionada']
    if state.get('periodos_seleccionados'):
        context['periodos_seleccionados']=state['periodos_seleccionados']
    if state.get('plantilla_editada'):
        context['plantilla_editada']=state['plantilla_editada']['archivo']
    if state['fuentes']:
        context['excel_fuente']=state['fuentes'][-1]['archivo']
    if purpose in ('perfil', 'modelo') or not state.get('perfil_confirmado'):
        context['fuentes'] = [compact_source(source,question) for source in state['fuentes'][-1:]]
    if purpose == 'consulta':
        result = state.get('resultado')
        if result:
            context['resultado'] = {k: result[k] for k in ('periodo', 'moneda', 'objetos', 'estado_resultados', 'resumen', 'gastos') if k in result}
            if result.get('unidades_analisis_global'):
                from .aggregate import present_objects
                context['resultado']['objetos']=present_objects(result)
            if 'asignaciones' in result:
                context['resultado']['asignaciones'] = result['asignaciones'][:80]
                context['resultado']['cantidad_asignaciones'] = len(result['asignaciones'])
        if state.get('escenario_calculado'):
            context['escenario_calculado'] = {
                k: v for k, v in state['escenario_calculado'].items() if k not in ('base', 'resultado')
            }
        context['historial'] = [
            {'role': msg['role'], 'text': msg['text'][:550]}
            for msg in state.get('mensajes', [])[state.get('context_start', 0):][-5:]
        ]
    return context


def compact_source(source,question=''):
    sheets=source['hojas']
    query=normalized(question)
    def priority(sheet):
        label=normalized(sheet['hoja'])
        mentioned=len(label)>=4 and f' {label} ' in f' {query} '
        return (not mentioned,bool(sheet.get('tipo_lectura')))
    sheets=sorted(sheets,key=priority)
    def sample_cell(cell,sheet):
        value=cell['valor'][:90]
        column=''.join(c for c in cell['celda'] if c.isalpha())
        index=0
        for char in column:
            index=index*26+ord(char)-ord('A')+1
        label=normalized(sheet.get('encabezados_por_columna',{}).get(str(index),''))
        if set(label.split()) & {'ruc','dni','documento','contrasena','correo','telefono','direccion','password','token','secreto'} or (
                re.search(r'\S+@\S+\.\S+|\b\d{8,19}\b',value)):
            value='Dato omitido'
        return {'celda':cell['celda'],'valor':value}

    summary=[]
    for sheet in sheets[:16]:
        records=sheet.get('muestra_semantica') or sheet['muestra']
        row_limit=4 if not priority(sheet)[0] or not sheet.get('tipo_lectura') else 2
        middle=records[len(records)//2] if records else []
        sample=[*records[:row_limit-1],middle] if records else []
        if row_limit==4 and len(records)>=5:
            sample[-1]=records[-1]
        summary.append({
            'hoja':sheet['hoja'],'filas':sheet['filas'],'tipo_lectura':sheet.get('tipo_lectura',''),
            'fila_encabezados':sheet.get('fila_encabezados'),
            'encabezados_por_columna':{k:v[:60] for k,v in sheet.get('encabezados_por_columna',{}).items()},
            'columnas_leidas':{campo:col+1 for campo,col in sheet.get('columnas_leidas',{}).items()},
            'encabezados':[h[:60] for h in sheet.get('encabezados',[])[:24]],
            'muestra':[[sample_cell(cell,sheet) for cell in row[:12]] for row in sample],
            'muestra_parcial':sheet['filas']>len(sample) or any(len(row)>12 for row in sample),
            'campos_sin_valor':sheet.get('campos_sin_valor',[])[:12],
        })
    return {'archivo':source['archivo'],'hojas':summary,'cantidad_hojas':len(sheets)}
