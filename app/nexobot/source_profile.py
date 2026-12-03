"""Extrae datos de costeo con procedencia, a partir de encabezados reconocidos."""
from collections import defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation
import re

from openpyxl.utils import get_column_letter

from .conversation import normalized


ALIASES = {
    'empresa': 'empresa|razon social|nombre empresa|nombre de la empresa|nombre comercial|compania|company',
    'rubro': 'actividad|actividad principal|actividad economica|rubro|giro|sector',
    'sistema_actual': 'sistema de referencia|sistema actual|sistema de costeo|metodo de costeo',
    'moneda': 'moneda|moneda base|divisa|currency',
    'periodo': 'periodo|periodo de costeo|periodo contable|mes de costeo',
    'anio': 'ano|anio|year',
    'mes': 'mes|month',
    'objeto': 'objeto de costo|objeto costo|objeto|orden de servicio|numero de orden|orden de trabajo|os|sku|codigo de producto|codigo producto|producto',
    'tipo_objeto': 'tipo de objeto',
    'nombre': 'nombre|descripcion|concepto|producto terminado|titulo|ruta',
    'actividad': 'actividad|actividad de costeo|id actividad|codigo actividad|codigo ac|id ac|actividad destino',
    'centro': 'centro|centro de costo|centro de produccion|centro de costos|centro productivo',
    'tipo_centro': 'tipo|clasificacion|tipo de centro',
    'departamento': 'departamento|area departamental',
    'recurso': 'recurso|elemento de costo|id recurso|codigo recurso|nombre recurso|insumo|elemento costo',
    'importe': 'importe reportado|importe|costo total|importe de costo|costo reportado|importe global reportado|monto|monto reportado|total costo|importe total|importe empresa reportado',
    'base': 'base|base de reparto|inductor|inductor reportado|inductor ac oc|criterio de reparto',
    'horas': 'horas|horas hombre|horas de trabajo|horas por orden|horas consumidas|horas reportadas|horas observadas|tiempo consumido',
    'area': 'superficie m2|metros cuadrados|area m2',
    'trabajadores': 'trabajadores|trabajadores en planilla|numero de trabajadores',
    'produccion': 'produccion pen|produccion usd|produccion eur|importe produccion|costo de produccion asignado',
    'cantidad': 'cantidad|unidades|cantidad producida|unidades producidas|cantidad de servicios|volumen producido|unidades fabricadas',
    'precio': 'precio unitario reportado|costo unitario|costo unitario reportado|precio unitario|tarifa por hora reportada|tarifa por hora',
    'ventas': 'ventas netas|ventas netas reportadas|venta neta reportada|total venta sin igv|importe de venta|venta reportada|ingresos netos|importe neto de ventas',
    'valor_venta': 'valor de venta sin igv',
    'registro': 'registro tarea|id movimiento|id registro|numero de linea',
    'material': 'material o servicio adquirido|material|insumo',
    'cargo': 'responsable por cargo|cargo|puesto',
    'escenario': 'escenario|caso',
    'etapa': 'etapa|fase del reparto',
    'participantes': 'recursos o centros|recursos incluidos|elementos incluidos|centros incluidos',
    'hoja_base': 'hoja de valores|hoja de la base|fuente de la base',
    'costo_ventas': 'costo de ventas reportado|costo de ventas por objeto',
    'unidades_vendidas': 'cantidad vendida|unidades vendidas|unidades comercializadas|unidades facturadas|volumen de ventas',
    'stock_unidades': 'inventario inicial cantidad|unidades inventario inicial|cantidad inicial',
    'stock_valor': 'inventario inicial valor|valor inventario inicial',
    'cobertura': 'cobertura|alcance del periodo',
    'vigencia': 'vigencia|periodo de vigencia',
    'tipo': 'tipo|clasificacion|clasificacion fuente|naturaleza|elemento',
    'destino': 'destino|funcion|uso contable|destino del costo',
    'concepto': 'concepto|partida',
    'personas': 'cantidad personas|numero de personas|cantidad de trabajadores',
    'sueldo': 'remuneracion mensual|sueldo mensual|salario mensual|sueldo basico por persona',
    'sueldo_asignado': 'remuneracion mensual asignada en fuente|remuneracion mensual asignada|sueldo mensual asignado',
    'compra': 'importe adquisicion reportado|importe de adquisicion|importe de compra|importe compra|total compras',
    'cantidad_compra': 'cantidad reportada|cantidad comprada|cantidad adquirida',
    'activo': 'activo|bien de uso|activo fijo',
    'valor_activo': 'costo unitario adquisicion|valor unitario de adquisicion|costo unitario del activo|valor de adquisicion',
    'vida': 'vida util anos|vida util en anos',
    'tasa': 'tasa depreciacion reportada|tasa anual de depreciacion|tasa de depreciacion|tasa anual reportada',
    'depreciacion': 'depreciacion del periodo|importe depreciacion|depreciacion reportada',
    'fecha_alta': 'fecha de alta|fecha de puesta en servicio|inicio de uso',
    'semana': 'semana|semana del registro',
    'proporcion': 'porcentaje|proporcion|participacion|porcentaje de reparto|proporcion transporte reportada',
    'viajes': 'cantidad de viajes|numero de viajes|viajes realizados|servicios de transporte',
    'distancia': 'distancia km por viaje|distancia por viaje|kilometros por viaje|km por viaje',
    'duracion': 'horas por viaje|duracion por viaje horas|duracion horas por viaje',
    'inicio': 'saldo inicial reportado|saldo inicial valorizado|inventario inicial monetario',
    'cierre': 'saldo final reportado|saldo final valorizado|inventario final monetario',
    'nivel': 'nivel disponible|nivel de detalle|nivel de agregacion',
    'nota': 'uso|tratamiento|observacion|observaciones',
    'fecha': 'fecha|fecha de compra',
    'gasto': 'gasto|tipo de gasto|concepto|partida',
}
EXTRA_ALIASES = {
    'empresa':'entidad|organizacion|nombre legal|business name|legal name',
    'rubro':'linea de negocio|sector economico|actividad de negocio|business activity|industry',
    'moneda':'codigo moneda|moneda de registro|currency code',
    'periodo':'mes imputado|mes de imputacion|periodo de imputacion|periodo devengado|mes contable|fecha contable|accounting period',
    'anio':'ejercicio|ejercicio fiscal|fiscal year',
    'objeto':'clave producto|clave servicio|codigo servicio|codigo objeto|referencia producto|id producto|item code|cost object',
    'tipo_objeto':'clase de objeto|tipo de producto',
    'nombre':'denominacion|denominacion comercial|etiqueta|nombre descriptivo|description',
    'actividad':'id proceso|codigo de proceso|clave actividad|fase operativa|codigo operacion|process id',
    'centro':'id centro|centro operativo|centro de responsabilidad|centro emisor|cost center',
    'recurso':'clave recurso|codigo de recurso|partida de coste|id de recurso|cost element|resource id',
    'importe':'monto devengado|coste total|importe contabilizado|valor imputado|monto de coste|amount',
    'horas':'horas imputadas|horas aplicadas|horas registradas|tiempo de operacion h|hours',
    'cantidad':'produccion del periodo|cantidad fabricada|unidades elaboradas|volumen de servicios|units produced',
    'precio':'valor unitario|tarifa unitaria|unit cost',
    'ventas':'facturacion neta|ingreso neto|ventas sin impuestos|net sales',
    'unidades_vendidas':'volumen facturado|unidades despachadas en venta|units sold',
    'inicio':'existencias iniciales valorizadas|valor existencias iniciales|opening inventory value',
    'cierre':'existencias finales valorizadas|valor existencias finales|closing inventory value',
    'compra':'compras netas|valor de las compras|net purchases',
    'gasto':'categoria gasto|clase de gasto|operating expense',
    'proporcion':'participacion porcentual|peso relativo|allocation percentage',
    'nivel':'granularidad|nivel contable|detalle disponible|grain',
    'unidad':'unidad|unidad de medida|u m|um|unit|unit of measure',
}
for key,extra in EXTRA_ALIASES.items():
    ALIASES[key]='|'.join(filter(None,(ALIASES.get(key),extra)))
ALIASES = {key: set(text.split('|')) for key, text in ALIASES.items()}
META = ('empresa','rubro','sistema_actual','moneda','periodo','anio','mes','cobertura')
BRANCHES = {
    'objetos': ('objeto','tipo_objeto','nombre','periodo','cantidad','moneda','costo_ventas',
                'unidades_vendidas','stock_unidades','stock_valor','distancia','duracion','tipo','nivel','unidad'),
    'actividades': ('actividad','nombre','centro','periodo','base','tipo'),
    'centros': ('centro','tipo_centro','periodo','horas','area','trabajadores'),
    'recursos': ('recurso','nombre','importe','cantidad','precio','base','periodo','moneda','escenario','actividad','destino','tipo','nota','unidad','registro'),
    'departamentos': ('departamento','horas','area','trabajadores','periodo'),
    'reparto': ('recurso','produccion','periodo','escenario'),
    'horas_oc': ('objeto','centro','actividad','horas','periodo','cobertura'),
    'ventas': ('objeto','cantidad','ventas','valor_venta','periodo','moneda','escenario','costo_ventas','semana',
               'unidades_vendidas','stock_unidades','stock_valor'),
    'materiales': ('objeto','material','cantidad','precio','periodo','moneda','escenario','unidad'),
    'tiempos': ('objeto','registro','cargo','horas','precio','periodo','escenario'),
    'bases': ('etapa','base','periodo','participantes','hoja_base'),
    'gastos': ('gasto','importe','periodo','moneda','escenario'),
    'compras': ('recurso','tipo','cantidad_compra','precio','compra','periodo','moneda','unidad'),
    'personal': ('cargo','sueldo','personas','cantidad','tipo','destino','actividad','vigencia','periodo','moneda','nota'),
    'personal_reparto': ('cargo','destino','sueldo_asignado','actividad','vigencia','periodo','moneda'),
    'cargas': ('cargo','concepto','importe','actividad','destino','periodo','moneda'),
    'activos': ('activo','cantidad','valor_activo','vida','tasa','depreciacion','fecha_alta','actividad',
                'destino','periodo','moneda','fecha','nota'),
    'recurso_ac': ('recurso','actividad','proporcion','horas','periodo','moneda'),
    'bases_recurso': ('recurso','nombre','base','periodo'),
    'viajes': ('objeto','viajes','periodo','moneda'),
    'compras_objeto': ('objeto','concepto','compra','importe','periodo','moneda','nota'),
    'saldos_comerciales': ('objeto','inicio','cierre','base','periodo','moneda','nota'),
    'costos_adquisicion': ('objeto','concepto','importe','periodo','moneda','nota'),
    'detalle_alternativo': ('recurso','nombre','importe','proporcion','periodo','moneda','nota'),
    'gastos_referencia': ('gasto','importe','periodo','moneda','nota'),
    'perdidas_referencia': ('concepto','importe','periodo','moneda','nota'),
    'inventario_fisico': ('objeto','importe','fecha','moneda','nota'),

}
REQUIRED = {
    'objetos': ('objeto',), 'actividades': ('actividad',), 'centros': ('centro',),
    'recursos': ('recurso',), 'departamentos': ('departamento',), 'reparto': ('recurso','produccion'),
    'horas_oc': ('objeto','horas'), 'ventas': ('objeto',),
    'materiales': ('objeto','material','cantidad','precio'), 'tiempos': ('objeto','horas','precio'),
    'bases': ('etapa','base'),
    'gastos': ('gasto','importe'), 'compras': ('recurso','compra'),
    'personal': ('cargo','sueldo'), 'personal_reparto': ('cargo','destino','sueldo_asignado'),
    'cargas': ('cargo','concepto','importe'), 'activos': ('activo',),
    'recurso_ac': ('recurso','actividad'),
    'bases_recurso': ('recurso','base'), 'viajes': ('objeto','viajes'),
    'compras_objeto': ('objeto','importe'), 'saldos_comerciales': ('objeto','inicio','cierre'),
    'costos_adquisicion': ('objeto','concepto','importe'), 'detalle_alternativo': ('recurso','importe'),
    'gastos_referencia': ('gasto','importe'), 'perdidas_referencia': ('concepto','importe'),
    'inventario_fisico': ('objeto','importe','fecha'),
}
MONTHS = 'enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split()


HEADER_SIGNATURES = (
    ('recurso_ac', ('recurso','actividad','proporcion')),
    ('recurso_ac', ('recurso','actividad','horas')),
    ('viajes', ('objeto','viajes')),
    ('saldos_comerciales', ('objeto','inicio','cierre')),

    ('horas_oc', ('objeto','actividad','horas')),
    ('horas_oc', ('objeto','centro','horas')),
    ('ventas', ('objeto','ventas')),
    ('ventas', ('objeto','unidades_vendidas')),
    ('ventas', ('objeto','valor_venta','cantidad')),
    ('compras', ('recurso','compra')),
    ('personal_reparto', ('cargo','destino','sueldo_asignado')),
    ('personal', ('cargo','sueldo')),
    ('cargas', ('cargo','concepto','importe')),
    ('activos', ('activo','valor_activo')),
    ('activos', ('activo','depreciacion')),
    ('recursos', ('recurso','importe')),
    ('recursos', ('recurso','cantidad','precio')),
    ('bases_recurso', ('recurso','base')),
    ('centros', ('centro','tipo_centro')),
    ('departamentos', ('departamento','area')),
    ('gastos', ('gasto','importe','periodo')),
    ('actividades', ('actividad','nombre')),
    ('materiales', ('objeto','material','cantidad','precio')),
    ('objetos', ('objeto','tipo_objeto')),
    ('objetos', ('objeto','cantidad')),
    ('objetos', ('objeto','nivel')),
    ('objetos', ('objeto','nombre')),
    ('meta', ('empresa','moneda')),
)


def excluded_sheet(title):
    words = normalized(title)
    return any(mark in words for mark in ('alternativ','referencia','agregado','lectura','pendientes',
                                          'perdidas','supuestos','procedencia'))


def selected_periods(profile):
    return profile.get('periodos_seleccionados', profile.get('periodos', []))


def costing_periods(profile):
    periods = sorted(set(profile.get('periodos', [])))
    years_with_detail = {period[:4] for period in periods if len(period) == 7}
    return [period for period in periods if period not in years_with_detail]


def full_year_periods(profile):
    periods = costing_periods(profile)
    available = set(periods)
    years = {}
    for year in dict.fromkeys(period[:4] for period in periods):
        months = [f'{year}-{month:02}' for month in range(1, 13)]
        if set(months) <= available:
            years[year] = months
        elif year in available:
            years[year] = [year]
    return years


def period_identifier(profile):
    periods = selected_periods(profile)
    if not periods:
        return ''
    if len(periods) == 1:
        return periods[0]
    return f'{periods[0]} a {periods[-1]}'


def period_key(value, year=None, month=None):
    if isinstance(value,date):
        return value.strftime('%Y-%m')
    text=str(value or '').strip()
    iso=re.fullmatch(r'([12]\d{3})[-/.](\d{1,2})(?:[-/.](\d{1,2})(?:[T ][0-9:.+-]+)?)?',text)
    day_first=re.fullmatch(r'(\d{1,2})[-/.](\d{1,2})[-/.]([12]\d{3})',text)
    month_first=re.fullmatch(r'(\d{1,2})[-/.]([12]\d{3})',text)
    short_iso=re.fullmatch(r'([12]\d{3})(\d{2})',text)
    if iso or day_first or month_first or short_iso:
        if iso:
            y,m,d=iso.groups(default='1')
        elif day_first:
            d,m,y=day_first.groups()
        elif month_first:
            m,y=month_first.groups()
            d=1
        else:
            y,m=short_iso.groups()
            d=1
        try:
            return date(int(y),int(m),int(d)).strftime('%Y-%m')
        except ValueError:
            return ''
    words=normalized(text)
    named={label:i for i,label in enumerate(MONTHS,1)}
    named.update({label[:3]:i for i,label in enumerate(MONTHS,1)})
    named.update(setiembre=9, set=9)
    name=next((named[token] for token in words.split() if token in named),None)
    found_year=re.search(r'\b(?:19|20)\d{2}\b',words)
    year=found_year[0] if found_year else str(year or '')
    try:
        month_number=name or int(month or 0)
    except (ValueError,TypeError):
        month_number=named.get(normalized(month or ''),0)
    if re.fullmatch(r'(?:19|20)\d{2}',year):
        return f'{year}-{month_number:02}' if 1<=month_number<=12 else year
    return ''


def period_label(value):
    return f'{MONTHS[int(value[5:])-1].capitalize()} de {value[:4]}' if re.fullmatch(r'\d{4}-(?:0[1-9]|1[0-2])',value) else value


def money_code(value):
    label=normalized(value)
    return {'s':'PEN','soles':'PEN','sol':'PEN','nuevo sol':'PEN','sol peruano':'PEN','soles peruanos':'PEN',
            'dolar':'USD','dolares':'USD','dolar estadounidense':'USD','euros':'EUR','euro':'EUR'}.get(
                label, label.upper() if len(label)==3 and label.isalpha() else '')


def sheet_kind(title):
    words=normalized(title)
    if words.startswith(('inventarios mensuales','inventario contable','saldos mensuales')):
        return 'saldos_comerciales'
    if words.startswith(('inventario fisico','conteo fisico')):
        return 'inventario_fisico'
    if words.startswith(('perdidas inventario','perdidas de inventario')):
        return 'perdidas_referencia'
    if words.startswith(('costos adquisicion','costos de adquisicion','costos de compra','gastos de adquisicion')):
        return 'costos_adquisicion'
    if 'alternativ' in words and ('detalle' in words or 'admin' in words):
        return 'detalle_alternativo'
    if words.startswith('gastos') and ('referencia' in words or 'escenario' in words):
        return 'gastos_referencia'
    if words.startswith(('viajes','frecuencias de viaje')):
        return 'viajes'
    if any(mark in words for mark in ('alternativ','referencia','agregado','lectura','pendientes','inventarios','perdidas')):
        return ''
    if words in ('empresa','datos empresa','datos de la empresa','perfil empresarial','identificacion','informacion general','ficha abc','periodo','periodos'):
        return 'meta'
    if words in ('materiales','compras','adquisiciones','compras de materiales','adquisiciones de materiales'):
        return 'compras'
    if words in ('personal','nomina','planilla','remuneraciones'):
        return 'personal'
    if words.startswith(('distribucion personal','reparto personal','distribucion de personal')):
        return 'personal_reparto'
    if words.startswith(('cargas laborales','cargas sociales','aportes patronales')):
        return 'cargas'
    if words.startswith(('activos','bienes de uso','depreciacion')):
        return 'activos'
    if words.startswith(('ec ac','inductores ec ac','recurso actividad','asignacion recursos')):
        return 'recurso_ac'
    if words.startswith(('horas ','tiempos por centro','inductores ac oc','bases ac oc')):
        return 'horas_oc'
    if words in ('objetos','objetos costo','objetos de costo','ordenes de servicio','ordenes de trabajo','ordenes','productos','servicios'):
        return 'objetos'
    if words.startswith('centros'):
        return 'centros'
    if words.startswith('actividades'):
        return 'actividades'
    if words.startswith('bases departamento'):
        return 'departamentos'
    if words.startswith('reparto directo'):
        return 'reparto'
    if words in ('inductores recursos','inductores de recursos','bases de recursos'):
        return 'bases_recurso'
    if words in ('bases reparto','bases de reparto','inductores'):
        return 'bases'
    if words.startswith(('ventas','ingresos por orden')):
        return 'ventas'
    if words in ('gastos','gastos operativos','gastos del periodo','gastos del mes'):
        return 'gastos'
    if words.startswith(('materiales por','insumos por','materiales directos')):
        return 'materiales'
    if words.startswith(('tiempos por','mano obra directa por','mano de obra directa por')):
        return 'tiempos'
    if words.startswith(('recursos','otros recursos','costos indirectos','elementos de costo')):
        return 'recursos'
    return ''


def cell_text(value):
    return str(value).strip() if value is not None and not str(value).startswith('=') else ''


def is_data(value):
    text=normalized(cell_text(value))
    return bool(text) and text.split()[0] not in ('total','totales','subtotal','subtotales','resumen')


READING_VERSION = 5
CURRENCY_SUFFIXES = {'pen','usd','eur','clp','cop','mxn','ars','soles','s'}
NUMERIC_FIELDS = {'importe','cantidad','precio','ventas','valor_venta','horas','trabajadores','area',
                  'produccion','unidades_vendidas','stock_unidades','stock_valor','compra','cantidad_compra',
                  'personas','sueldo','sueldo_asignado','valor_activo','vida','tasa','depreciacion','proporcion',
                  'viajes','distancia','duracion','inicio','cierre','costo_ventas'}
IDENTIFIER_FIELDS = {'objeto','recurso','actividad','centro','departamento','registro','cargo','activo'}
MONEY_FIELDS = {'importe','precio','ventas','valor_venta','produccion','stock_valor','compra',
                'sueldo','sueldo_asignado','valor_activo','depreciacion','inicio','cierre','costo_ventas'}


def header_forms(value):
    label=normalized(re.sub(r'(?<=[a-záéíóú])(?=[A-Z])',' ',cell_text(value)))
    words=label.split()
    if len(words)>1 and words[-1] in CURRENCY_SUFFIXES:
        return (label,' '.join(words[:-1]))
    return (label,)


def row_values_key(row):
    def value(field,item):
        content=item['valor']
        if field in NUMERIC_FIELDS and (converted:=numeric(content)) is not None:
            return str(converted.normalize())
        return str(content).strip()
    return tuple(sorted((field,value(field,item)) for field,item in row.items()
                        if field not in ('nota','anio','mes')))



class ProfileReader:
    def __init__(self, filename, suggestions=None):
        self.filename=filename
        self.suggestions=suggestions or {}
        self.metadata=defaultdict(list)
        self.tables=defaultdict(list)
        self.notes=[]
        self.current=None
        self.columns={}

    def start(self,title):
        self.title=title
        self.current=sheet_kind(title)
        self.columns={}
        self.header_row=None
        self.applied_suggestion=None
        self.headers=()
        self.vertical=False
        self.suggestion=self.suggestions.get(title) if not excluded_sheet(title) else None

    def field(self,value,row,col,header):
        if isinstance(value,date):
            value=value.strftime('%Y-%m-%d')
        elif not isinstance(value,(str,int,float)):
            value=str(value)
        return {'valor':value,'hoja':self.title,'celda':f'{get_column_letter(col+1)}{row}','encabezado':str(header)}

    def detect_columns(self, labels):
        fields = set(META).union(*BRANCHES.values())
        matches = {}
        for key in fields:
            col=next((i for i, forms in enumerate(labels) if forms[0] in ALIASES[key]),None)
            if col is None:
                col=next((i for i,forms in enumerate(labels) if any(form in ALIASES[key] for form in forms[1:])),None)
            if col is not None:
                matches[key]=col
        declared=self.current or sheet_kind(self.title)
        if declared=='compras' and 'objeto' in matches and 'recurso' not in matches:
            declared='compras_objeto'
            if 'compra' in matches and 'importe' not in matches:
                matches['importe']=matches['compra']
        if declared=='bases_recurso' and {'recurso','actividad'}<=matches.keys():
            declared='recurso_ac'
        if declared=='meta':
            kind='meta'
        elif declared and all(field in matches for field in REQUIRED[declared]):
            kind=declared
        elif not excluded_sheet(self.title):
            kind=next((candidate for candidate,signature in HEADER_SIGNATURES
                       if all(field in matches for field in signature)
                       and len({matches[field] for field in signature})==len(signature)
                       and not (candidate=='gastos' and ({'recurso','objeto'}&matches.keys() or
                                labels[matches['gasto']][0] in ('concepto','partida')))),declared)
        else:
            kind=declared
        self.current=kind
        if kind in ('compras','compras_objeto','ventas','tiempos','materiales','viajes') and 'fecha' in matches:
            matches.setdefault('periodo',matches['fecha'])
        relevant=META if kind=='meta' else (*BRANCHES.get(kind,()),'anio','mes')
        return {field:matches[field] for field in relevant if field in matches}

    def use_header(self,index,values,columns):
        self.columns=columns
        self.headers=values
        self.header_row=index

    def add_row(self,index,values):
        if not self.current and any(term in normalized(self.title) for term in ('lectura','pendientes')):
            if len(values)>1 and isinstance(values[1],str) and is_data(values[0]) and normalized(values[0]) not in ('tema','dato'):
                self.notes.append(self.field(values[1],index,1,values[0]))
            return
        if self.columns:
            if values==self.headers:
                return
            self.add_record(index,values)
            return
        forms=tuple(header_forms(value) for value in values)
        labels=tuple(item[0] for item in forms)
        if not any(labels):
            return
        if not self.current and len(labels)>=2 and labels[0] in ('campo','atributo','parametro') and labels[1] in (
                'valor','dato','descripcion','detalle'):
            self.current='meta'
        known=self.detect_columns(forms)
        if self.suggestion and index==self.suggestion['fila_encabezados']:
            kind=self.suggestion['tipo']
            offered=self.suggestion['columnas']
            if (not self.current or self.current==kind) and all(col<len(labels) and labels[col] for col in offered.values()):
                incompatible={'importe':('compra','adquisicion','venta','adquisiciones'),
                              'cantidad':('vendida','vendidas','ventas'),
                              'depreciacion':('adquisicion','compra','tasa','vida')}
                additions={field:col for field,col in offered.items() if field not in known and col not in known.values()
                           and not set(labels[col].split()).intersection(incompatible.get(field,()))}
                combined={**known,**additions}
                if additions and all(field in combined for field in REQUIRED[kind]):
                    self.current=kind
                    self.use_header(index,values,combined)
                    self.applied_suggestion={'tipo':kind,'fila_encabezados':index,'columnas':additions}
                    return
        found=known
        if not self.current:
            return
        if self.current=='meta' and len(labels)>=2:
            if labels[0] in ('campo','dato','concepto','parametro','atributo') and labels[1] in ('valor','dato','descripcion','detalle'):
                self.vertical=True
                return
            if not self.columns and (self.vertical or sum(bool(label) for label in labels)==2) and not any(i==1 for i in found.values()):
                key=next((name for name,i in found.items() if i==0),None)
                if key and cell_text(values[1]):
                    self.metadata[key].append(self.field(values[1],index,1,values[0]))
                    self.vertical=True
                    return
        if not self.columns:
            if self.current=='meta':
                enough=bool(set(found)&{'empresa','periodo','moneda','sistema_actual'}) and len(found)>=2
                if not enough and normalized(self.title) in ('periodo','periodos'):
                    enough={'anio','mes'}<=found.keys() or ('periodo' in found and sum(bool(label) for label in labels)==1)
            else:
                enough=all(key in found for key in REQUIRED[self.current])
            if enough:
                self.use_header(index,values,found)
            return
    def add_record(self,index,values):
        row={key:self.field(values[col],index,col,self.headers[col]) for key,col in self.columns.items()
             if col<len(values) and cell_text(values[col])}
        for key in IDENTIFIER_FIELDS.intersection(row):
            item=row[key]
            code=str(item['valor']).strip()
            if code!=item['valor']:
                item.update(valor_original=item['valor'],valor=code)
        if 'unidad' in row:
            item=row['unidad']
            unit=normalized(item['valor'])
            abbreviations={'kilogramo':'kg','kilogramos':'kg','hora':'h','horas':'h','kilometros':'km',
                           'kilometro':'km','unidades':'unidad','und':'unidad'}
            if unit in abbreviations:
                item.update(valor_original=item['valor'],valor=abbreviations[unit])
        if 'moneda' not in row:
            currencies={}
            for key in MONEY_FIELDS.intersection(self.columns):
                col=self.columns[key]
                forms=header_forms(self.headers[col])
                if len(forms)>1:
                    currencies[money_code(forms[0].split()[-1])]=col
            if len(currencies)==1:
                currency,col=next(iter(currencies.items()))
                row['moneda']=self.field(currency,self.header_row,col,self.headers[col])
        for key in ('proporcion','tasa'):
            if key in row and isinstance(raw:=row[key]['valor'],str) and raw.strip().endswith('%'):
                if (value:=numeric(raw.strip()[:-1])) is not None:
                    row[key].update(valor=str(value/100),valor_original=raw)
        if 'periodo' in row and (period:=period_key(row['periodo']['valor'],month=get(row,'mes'))):
            row['periodo'].update(valor_original=row['periodo']['valor'],valor=period)
        if 'periodo' not in row and 'anio' in row:
            value=period_key(None,row['anio']['valor'],row.get('mes',{}).get('valor'))
            if value:
                year=row['anio']
                month=row.get('mes')
                row['periodo']={**year,'valor':value}
                if month:
                    row['periodo']['celda']=f'{year["celda"]}, {month["celda"]}'
                    row['periodo']['encabezado']=f'{year["encabezado"]}, {month["encabezado"]}'
        if self.current=='meta':
            for key,field in row.items():
                self.metadata[key].append(field)
            return
        identity=REQUIRED[self.current][0]
        if identity in row and is_data(row[identity]['valor']) and normalized(row[identity]['valor']) not in ALIASES[identity]:
            if 'periodo' in row and self.current == 'ventas' and 'semanal' in normalized(self.title):
                row.setdefault('semana', {**row['periodo'], 'valor': 'detalle semanal'})
            self.tables[self.current].append(row)

    def profile(self):
        periods={}
        for field in self.metadata['periodo']:
            key=period_key(field['valor'])
            if key:
                periods.setdefault(key,field)
        if not periods and len(self.metadata['anio'])==1:
            field=self.metadata['anio'][0]
            month=self.metadata['mes'][0]['valor'] if len(self.metadata['mes'])==1 else None
            key=period_key(None,field['valor'],month)
            if key:
                periods[key]=field
        if not periods:
            for table in ('objetos','recursos','ventas','compras','compras_objeto','saldos_comerciales','viajes','personal','activos','cargas','horas_oc'):
                for row in self.tables[table]:
                    if 'periodo' in row and (key:=period_key(row['periodo']['valor'])):
                        periods.setdefault(key,row['periodo'])

        fields, conflicts, missing, completed, evidences={}, [], [], [], []
        names={'empresa':'Empresa','rubro':'Actividad o rubro','sistema_actual':'Sistema de referencia','moneda':'Moneda'}
        info=defaultdict(list,self.metadata)
        if not info['moneda']:
            for group in ('recursos','ventas','materiales','compras','compras_objeto','saldos_comerciales'):
                info['moneda'].extend(row['moneda'] for row in self.tables[group] if 'moneda' in row)
        for key,name in names.items():
            candidates={}
            for item in info[key]:
                value=money_code(item['valor']) if key=='moneda' else cell_text(item['valor'])
                if value:
                    candidates.setdefault(normalized(value),(value,item))
            if len(candidates)==1:
                value,item=next(iter(candidates.values()))
                fields[key]=value
                completed.append(f'{name}: {value}')
                evidences.append(self.cite(item))
            elif candidates:
                options='; '.join(f'{value} ({self.cite(item)})' for value,item in candidates.values())
                conflicts.append(f'{name}: {options}')
            else:
                missing.append(name)
        if periods:
            completed.append('Periodos: '+', '.join(period_label(key) for key in periods))
            evidences.extend(self.cite(field) for field in list(periods.values())[:8])
        else:
            missing.append('Periodo')
        object_rows=self.tables['objetos']
        if not object_rows:
            object_rows=[row for kind in ('ventas','horas_oc','materiales','tiempos') for row in self.tables[kind] if 'objeto' in row]
        objects={}
        for row in object_rows:
            key=cell_text(row['objeto']['valor'])
            objects.setdefault(key,row)
        if objects:
            types={row['tipo_objeto']['valor'] for row in objects.values() if 'tipo_objeto' in row}
            description=f' · {next(iter(types))}' if len(types)==1 else ''
            completed.append(f'{len(objects)} objetos de costo{description}')
            object_refs=[row['objeto'] for row in objects.values()]
            evidences.extend(self.cite(item) for item in (object_refs[:1]+object_refs[-1:] if len(object_refs)>1 else object_refs))
        else:
            missing.append('Objetos de costo')
        if self.tables['recursos']:
            ids={normalized(get(row,'recurso')) for row in self.tables['recursos']}
            completed.append(f'{len(ids)} recursos distintos · {len(self.tables["recursos"])} registros')
            evidences.append(self.cite(self.tables['recursos'][0]['recurso']))
        if declared := len({get(row,'actividad') for row in self.tables['actividades'] if get(row,'base')}):
            completed.append(f'{declared} actividades con inductor declarado')
        for kind,label in (('viajes','registros de viajes'),('bases_recurso','inductores de recursos'),('actividades','actividades'),
                           ('centros','centros de costo'),('departamentos','bases departamentales'),
                           ('horas_oc','registros de horas por objeto'),('bases','reglas de reparto'),
                           ('materiales','registros de materiales por orden'),('tiempos','registros de tiempos por orden')):
            if self.tables[kind]:
                completed.append(f'{len(self.tables[kind])} {label}')
                evidences.append(self.cite(next(iter(self.tables[kind][0].values()))))
        return {'empresa':fields.get('empresa',''),'rubro':fields.get('rubro',''),
                'sistema_actual':fields.get('sistema_actual',''),'moneda':fields.get('moneda',''),
                'periodos':sorted(periods),'cobertura_periodos':self.period_coverage(), 'objetos':list(objects),'pendientes':missing,
                'conflictos':conflicts,'completos':completed,'evidencias':list(dict.fromkeys(evidences)),
                'datos_fuente':{key:rows for key,rows in self.tables.items() if rows},
                'archivo_fuente':self.filename,'version_lectura':READING_VERSION,'notas_fuente':self.notes}

    def period_coverage(self):
        coverage = {}
        for item in self.metadata['cobertura']:
            text = normalized(item['valor'])
            months = [i for i, month in enumerate(MONTHS, 1) if month in text.split()]
            period = next((field for field in self.metadata['periodo']
                           if re.search(r'\d+$',field['celda'])[0] == re.search(r'\d+$',item['celda'])[0]), None)
            year = period_key(period['valor']) if period else ''
            if len(year) == 4 and len(months) == 2:
                coverage[year] = [f'{year}-{month:02}' for month in range(months[0], months[1] + 1)]
        return coverage

    def cite(self,field):
        return f'{self.filename} / {field["hoja"]}!{field["celda"]} ({field["encabezado"]})'


def get(row,key):
    return row.get(key,{}).get('valor')


def numeric(value):
    if isinstance(value,bool):
        return None
    if isinstance(value,str):
        text=value.strip().replace('\u00a0',' ').replace('\u202f',' ')
        text=re.sub(r'^(?:S/\.?|(?:USD|PEN|EUR|CLP|COP|MXN))\s*','',text,flags=re.I)
        text=re.sub(r'\s*(?:USD|PEN|EUR|CLP|COP|MXN)$','',text,flags=re.I)
        if re.fullmatch(r'\d{1,3}(?: \d{3})+(?:[.,]\d+)?',text):
            text=text.replace(' ','')
        if ',' in text and '.' in text:
            decimal=',' if text.rfind(',')>text.rfind('.') else '.'
            thousands='.' if decimal==',' else ','
            whole,part=text.rsplit(decimal,1)
            if not re.fullmatch(r'\d{1,3}(?:'+re.escape(thousands)+r'\d{3})+',whole) or not part.isdigit():
                return None
            text=whole.replace(thousands,'')+'.'+part
        elif re.fullmatch(r'\d{1,3}(?:,\d{3}){2,}|\d{1,3}(?:\.\d{3}){2,}',text):
            text=text.replace(',','').replace('.','')
        elif re.fullmatch(r'[1-9]\d{0,2}[,.]\d{3}',text):
            return None
        else:
            text=text.replace(',','.')
        if not re.fullmatch(r'\d+(?:\.\d+)?',text):
            return None
        value=text
    elif not isinstance(value,(int,float,Decimal)):
        return None
    try:
        amount=Decimal(str(value))
    except InvalidOperation:
        return None
    return amount if amount.is_finite() and amount>=0 else None
