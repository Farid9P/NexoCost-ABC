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
    for key in ('perfil_confirmado', 'modelo', 'error_validacion'):
        source = {'modelo': 'model', 'error_validacion': 'ultimo_error'}.get(key, key)
        if state.get(source):
            context[key] = ({k:v for k,v in state[source].items() if k not in ('datos_fuente','sugerencias_ia')}
                            if key=='perfil_confirmado' else state[source])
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
    if query:
        def mentioned(sheet):
            label=normalized(sheet['hoja'])
            return len(label)>=4 and f' {label} ' in f' {query} '
        sheets=sorted(sheets,key=lambda sheet:not mentioned(sheet))
    # Distribuye la muestra entre hojas para que una tabla ancha no desplace el resto.
    rows_per_sheet=max(1,min(8,110//max(1,len(sheets))))
    summary=[]
    for sheet in sheets[:35]:
        sample=sheet['muestra'][:rows_per_sheet]
        summary.append({
            'hoja':sheet['hoja'],'filas':sheet['filas'],'tipo_lectura':sheet.get('tipo_lectura',''),
            'encabezados':[h[:72] for h in sheet.get('encabezados',[])[:24]],
            'muestra':[[{'celda':cell['celda'],'valor':cell['valor'][:110]} for cell in row[:12]] for row in sample],
            'perfil_columnas':[
                {'columna':item['columna'][:72],'valores_distintos':[v[:90] for v in item['valores_distintos'][:8]]}
                for item in sheet['perfil_columnas'][:5]
            ],
            'notas_pendientes':[[{'celda':cell['celda'],'valor':cell['valor'][:160]} for cell in row[:5]]
                                for row in sheet['notas_pendientes'][:3]],
            'muestra_parcial':sheet['filas']>len(sample) or any(len(row)>12 for row in sample),
            'campos_sin_valor':sheet.get('campos_sin_valor',[])[:12],
        })
    return {'archivo':source['archivo'],'hojas':summary,'cantidad_hojas':len(sheets)}
