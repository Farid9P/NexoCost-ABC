"""Extrae datos de costeo con procedencia, a partir de encabezados reconocidos."""
from collections import defaultdict
from datetime import date
from decimal import Decimal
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
    'objeto': 'objeto de costo|objeto costo|objeto|orden de servicio|numero de orden|orden de trabajo|os|sku',
    'tipo_objeto': 'tipo de objeto',
    'nombre': 'nombre|descripcion|concepto|producto terminado|titulo',
    'actividad': 'actividad|actividad de costeo|id actividad|codigo actividad',
    'centro': 'centro|centro de costo|centro de produccion|centro de costos|centro productivo',
    'tipo_centro': 'tipo|clasificacion|tipo de centro',
    'departamento': 'departamento|area departamental',
    'recurso': 'recurso|elemento de costo|id recurso|codigo recurso',
    'importe': 'importe reportado|importe|costo total|importe de costo|costo reportado|importe global reportado',
    'base': 'base|base de reparto|inductor|inductor reportado|inductor ac oc|criterio de reparto',
    'horas': 'horas|horas hombre|horas de trabajo|horas por orden|horas consumidas',
    'area': 'superficie m2|metros cuadrados|area m2',
    'trabajadores': 'trabajadores|trabajadores en planilla|numero de trabajadores',
    'produccion': 'produccion pen|produccion usd|produccion eur|importe produccion|costo de produccion asignado',
    'cantidad': 'cantidad|unidades|cantidad producida|unidades producidas|cantidad de servicios',
    'precio': 'precio unitario reportado|costo unitario|costo unitario reportado|precio unitario|tarifa por hora reportada|tarifa por hora',
    'ventas': 'ventas netas|ventas netas reportadas|venta neta reportada|total venta sin igv|importe de venta',
    'valor_venta': 'valor de venta sin igv',
    'registro': 'registro tarea|id movimiento|id registro|numero de linea',
    'material': 'material o servicio adquirido|material|insumo',
    'cargo': 'responsable por cargo|cargo|puesto',
    'escenario': 'escenario|caso',
    'etapa': 'etapa|fase del reparto',
    'participantes': 'recursos o centros|recursos incluidos|elementos incluidos|centros incluidos',
    'hoja_base': 'hoja de valores|hoja de la base|fuente de la base',
    'costo_ventas': 'costo de ventas reportado|costo de ventas por objeto',
    'unidades_vendidas': 'cantidad vendida|unidades vendidas',
    'stock_unidades': 'inventario inicial cantidad|unidades inventario inicial|cantidad inicial',
    'stock_valor': 'inventario inicial valor|valor inventario inicial',
    'gasto': 'gasto|tipo de gasto|concepto|partida',
}
ALIASES = {key: set(text.split('|')) for key, text in ALIASES.items()}
META = ('empresa','rubro','sistema_actual','moneda','periodo','anio','mes')
BRANCHES = {
    'objetos': ('objeto','tipo_objeto','nombre','periodo','cantidad','moneda','costo_ventas',
                'unidades_vendidas','stock_unidades','stock_valor'),
    'actividades': ('actividad','nombre','centro','periodo','base'),
    'centros': ('centro','tipo_centro','periodo','horas','area','trabajadores'),
    'recursos': ('recurso','nombre','importe','cantidad','precio','base','periodo','moneda','escenario'),
    'departamentos': ('departamento','horas','area','trabajadores','periodo'),
    'reparto': ('recurso','produccion','periodo','escenario'),
    'horas_oc': ('objeto','centro','actividad','horas','periodo'),
    'ventas': ('objeto','cantidad','ventas','valor_venta','periodo','moneda','escenario','costo_ventas',
               'unidades_vendidas','stock_unidades','stock_valor'),
    'materiales': ('objeto','material','cantidad','precio','periodo','moneda','escenario'),
    'tiempos': ('objeto','registro','cargo','horas','precio','periodo','escenario'),
    'bases': ('etapa','base','periodo','participantes','hoja_base'),
    'gastos': ('gasto','importe','periodo','moneda','escenario'),
}
REQUIRED = {
    'objetos': ('objeto',), 'actividades': ('actividad',), 'centros': ('centro',),
    'recursos': ('recurso',), 'departamentos': ('departamento',), 'reparto': ('recurso','produccion'),
    'horas_oc': ('objeto','horas'), 'ventas': ('objeto',),
    'materiales': ('objeto','material','cantidad','precio'), 'tiempos': ('objeto','horas','precio'),
    'bases': ('etapa','base'),
    'gastos': ('gasto','importe'),
}
MONTHS = 'enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split()


def period_key(value, year=None, month=None):
    if isinstance(value,date):
        return value.strftime('%Y-%m')
    text=str(value or '').strip()
    matched=re.fullmatch(r'(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?',text)
    if matched and 1<=int(matched[2])<=12:
        return f'{matched[1]}-{int(matched[2]):02}'
    words=normalized(text)
    name=next((i for i,label in enumerate(MONTHS,1) if label in words.split()),None)
    found_year=re.search(r'\b(?:19|20)\d{2}\b',words)
    year=found_year[0] if found_year else str(year or '')
    try:
        month_number=name or int(month or 0)
    except (ValueError,TypeError):
        month_number=0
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
    if any(mark in words for mark in ('alternativ','referencia','agregado','semanal','lectura','pendientes','inventarios','perdidas')):
        return ''
    if words in ('empresa','datos empresa','datos de la empresa','perfil empresarial','identificacion','informacion general','ficha abc','periodo','periodos'):
        return 'meta'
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
    if words in ('bases reparto','bases de reparto','inductores','inductores recursos'):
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


class ProfileReader:
    def __init__(self, filename):
        self.filename=filename
        self.metadata=defaultdict(list)
        self.tables=defaultdict(list)
        self.current=None
        self.columns={}

    def start(self,title):
        self.title=title
        self.current=sheet_kind(title)
        self.columns={}
        self.headers=()
        self.vertical=False

    def field(self,value,row,col,header):
        if isinstance(value,date):
            value=value.strftime('%Y-%m-%d')
        elif not isinstance(value,(str,int,float)):
            value=str(value)
        return {'valor':value,'hoja':self.title,'celda':f'{get_column_letter(col+1)}{row}','encabezado':str(header)}

    def add_row(self,index,values):
        if not self.current:
            return
        if self.columns:
            if values==self.headers:
                return
            self.add_record(index,values)
            return
        labels=tuple(normalized(cell_text(value)) for value in values)
        if not any(labels):
            return
        fields=META if self.current=='meta' else BRANCHES[self.current]
        found={key:next((i for i,l in enumerate(labels) if l in ALIASES[key]),None) for key in fields}
        found={key:i for key,i in found.items() if i is not None}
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
                self.columns=found
                self.headers=values
            return
    def add_record(self,index,values):
        row={key:self.field(values[col],index,col,self.headers[col]) for key,col in self.columns.items()
             if col<len(values) and cell_text(values[col])}
        if self.current=='meta':
            if 'periodo' not in row and 'anio' in row:
                value=period_key(None,row['anio']['valor'],row.get('mes',{}).get('valor'))
                if value:
                    year=row['anio']
                    month=row.get('mes')
                    row['periodo']={**year,'valor':value}
                    if month:
                        row['periodo']['celda']=f'{year["celda"]}, {month["celda"]}'
                        row['periodo']['encabezado']=f'{year["encabezado"]}, {month["encabezado"]}'
            for key,field in row.items():
                self.metadata[key].append(field)
            return
        identity=REQUIRED[self.current][0]
        if identity in row and is_data(row[identity]['valor']) and normalized(row[identity]['valor']) not in ALIASES[identity]:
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
            for table in ('objetos','recursos','ventas'):
                for row in self.tables[table]:
                    if 'periodo' in row and (key:=period_key(row['periodo']['valor'])):
                        periods.setdefault(key,row['periodo'])
                if periods:
                    break
        fields, conflicts, missing, completed, evidences={}, [], [], [], []
        names={'empresa':'Empresa','rubro':'Actividad o rubro','sistema_actual':'Sistema de referencia','moneda':'Moneda'}
        info=defaultdict(list,self.metadata)
        if not info['moneda']:
            for group in ('recursos','ventas','materiales'):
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
        for kind,label in (('recursos','recursos'),('actividades','actividades'),
                           ('centros','centros de costo'),('departamentos','bases departamentales'),
                           ('horas_oc','registros de horas por objeto'),('bases','reglas de reparto'),
                           ('materiales','registros de materiales por orden'),('tiempos','registros de tiempos por orden')):
            if self.tables[kind]:
                completed.append(f'{len(self.tables[kind])} {label}')
                evidences.append(self.cite(next(iter(self.tables[kind][0].values()))))
        return {'empresa':fields.get('empresa',''),'rubro':fields.get('rubro',''),
                'sistema_actual':fields.get('sistema_actual',''),'moneda':fields.get('moneda',''),
                'periodos':list(periods),'objetos':list(objects),'pendientes':missing,
                'conflictos':conflicts,'completos':completed,'evidencias':list(dict.fromkeys(evidences)),
                'datos_fuente':{key:rows for key,rows in self.tables.items() if rows},
                'archivo_fuente':self.filename,'version_lectura':2}

    def cite(self,field):
        return f'{self.filename} / {field["hoja"]}!{field["celda"]} ({field["encabezado"]})'


def get(row,key):
    return row.get(key,{}).get('valor')


def numeric(value):
    if isinstance(value,(int,float,Decimal)) and not isinstance(value,bool):
        amount=Decimal(str(value))
        if amount.is_finite() and amount>=0:
            return amount
    return None
