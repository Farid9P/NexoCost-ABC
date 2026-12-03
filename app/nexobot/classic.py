"""Adaptador del formato Nexi para el flujo de importación de la pantalla clásica."""
from calendar import monthrange
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re

import openpyxl

from .guided import audit_template
from .model import number, validate_model
from .storage import connection
from .templates import load_and_calculate


REQUIRED = {
    'Identidad': ('empresa_id','proyecto_id','version','empresa'),
    'Modelo': ('definicion_json',),
    'Periodo': ('periodo','moneda'),
    'Recursos': ('id','nombre','importe_reportado','cantidad','costo_unitario'),
    'Inductores': ('origen','destino','metodo','unidad','valor'),
    'Objetos': ('id','nombre','cantidad','ventas_netas','costo_ventas_reportado','cantidad_vendida',
               'inventario_inicial_cantidad','inventario_inicial_valor'),
    'Gastos': ('concepto','importe'),
}
INPUT_SHEETS = ('Identidad','Periodo','Recursos','Centros','Actividades','Objetos','Inductores','Gastos',
                'Procedencia','Supuestos ABC','Relaciones ABC','Datos fuente ABC','Observaciones fuente','Compras')


def is_template(sheetnames):
    return {'Identidad','Modelo','Recursos','Inductores','Objetos'} <= set(sheetnames)


def limits(value):
    if re.fullmatch(r'\d{4}', value):
        year=int(value)
        return date(year,1,1),date(year,12,31)
    if re.fullmatch(r'\d{4}-\d{2}',value):
        year,month=map(int,value.split('-'))
        return date(year,month,1),date(year,month,monthrange(year,month)[1])
    raise ValueError(f'Periodo no reconocido: {value!r}. Use AAAA-MM, AAAA o un intervalo de esos periodos.')


def period_metadata(identifier, currency, coverage=()):
    identifier=str(identifier or '').strip()
    currency=str(currency or '').strip().upper()
    if not re.fullmatch(r'[A-Z]{3}',currency):
        raise ValueError('Periodo!B2: indique el código de moneda de tres letras.')
    endpoints=identifier.split(' a ')
    if len(endpoints)>2:
        raise ValueError('Periodo!A2: indique una sola cobertura de análisis.')
    start,end=limits(endpoints[0])[0],limits(endpoints[-1])[1]
    if end<start:
        raise ValueError('El fin del periodo es anterior al inicio.')
    coverage=list(dict.fromkeys(coverage))
    ranges=sorted(limits(item) for item in coverage)
    if ranges and (ranges[0][0]!=start or ranges[-1][1]!=end or
                   any(left[1]>=right[0] for left,right in zip(ranges,ranges[1:]))):
        raise ValueError('La cobertura declarada no coincide con el periodo o contiene registros superpuestos.')
    gaps=any(left[1]+timedelta(days=1)<right[0] for left,right in zip(ranges,ranges[1:]))
    year=start.year==end.year and (start.month,end.month)==(1,12) and not gaps
    kind='Anual' if year else ('Mensual' if (start.year,start.month)==(end.year,end.month) else 'Agregado')
    return {'periodo_id':identifier,'periodo':identifier,'tipo_periodo':kind,
            'fecha_inicio':start.isoformat(),'fecha_fin':end.isoformat(),
            'moneda':currency,'cobertura':coverage or [identifier],'cobertura_discontinua':gaps,'formato':'nexi'}


def read_period(book):
    rows=list(book['Periodo'].values)
    if len(rows)<2 or any(any(item not in (None,'') for item in row) for row in rows[2:]):
        raise ValueError('Periodo: indique una sola fila de cobertura.')
    header,values=rows[:2]
    info=dict(zip(header,values))
    reported=[]
    if 'Perfil_confirmado' in book:
        for key,value,*_ in book['Perfil_confirmado'].values:
            if key=='Periodos' and value:
                reported=[item.strip() for item in str(value).split(',') if item.strip()]
    period=period_metadata(info.get('periodo'),info.get('moneda'),reported)
    for field in ('periodo_id','fecha_inicio','fecha_fin'):
        if field in info and info[field] not in (None,''):
            value=info[field]
            normalized=value.date().isoformat() if isinstance(value,datetime) else str(value)
            if normalized!=period[field]:
                raise ValueError(f'Periodo: {field} no coincide con la cobertura declarada.')
    return period


@dataclass
class Template:
    company: str
    owner: str
    project: str
    version: int
    period: dict
    model: dict
    sheets: dict
    pending: list


def _records(book, title):
    rows=book[title].values
    headers=next(rows,())
    keys=[(index,str(value)) for index,value in enumerate(headers) if value not in (None,'')]
    if len({key for _,key in keys})!=len(keys):
        raise ValueError(f'{title}: hay encabezados duplicados.')
    return [{key:row[index] for index,key in keys} for row in rows
            if any(value not in (None,'') for value in row)]


def inspect(book, account=None):
    for sheet,expected in REQUIRED.items():
        if sheet not in book or tuple(next(book[sheet].values,()))[:len(expected)]!=expected:
            raise ValueError(f'{sheet}: faltan hojas o encabezados de la plantilla final de Nexi.')
    identity=_records(book,'Identidad')
    if len(identity)!=1:
        raise ValueError('Identidad: indique una sola empresa, proyecto y versión.')
    data=identity[0]
    owner,project,version,company=(data[key] for key in REQUIRED['Identidad'])
    if not all(isinstance(value,str) and value.strip() for value in (owner,project,company)) or (
            type(version) is not int or version<1):
        raise ValueError('Identidad: la empresa, el proyecto o la versión no son válidos.')
    if account is not None and account!=owner:
        raise ValueError('La plantilla pertenece a otra cuenta de NEXO-COST.')
    try:
        model=json.loads(''.join(str(row['definicion_json']) for row in _records(book,'Modelo')))
        validate_model(model)
    except (TypeError,AttributeError,KeyError,ValueError) as exc:
        raise ValueError(f'Modelo ABC inválido: {exc}') from exc
    period=read_period(book)
    sheets={name:_records(book,name) for name in INPUT_SHEETS if name in book}
    sheets['Periodo']=[period]
    for kind,title in (('EC','Recursos'),('CA','Centros'),('AC','Actividades'),('OC','Objetos')):
        nodes={node['id']:node['name'] for node in model['nodes'] if node['type']==kind}
        rows=sheets.get(title,[])
        if kind in ('CA','AC') and title not in book:
            sheets[title]=[{'id':key,'nombre':name} for key,name in nodes.items()]
        elif len(rows)!=len(nodes) or {row.get('id'):row.get('nombre') for row in rows}!=nodes:
            raise ValueError(f'{title}: los elementos no coinciden con el modelo confirmado.')
    for title,fields in (('Recursos',REQUIRED['Recursos'][2:]),('Objetos',REQUIRED['Objetos'][2:]),
                         ('Inductores',('valor',)),('Gastos',('importe',))):
        for index,row in enumerate(sheets[title],2):
            for field in fields:
                if row.get(field) not in (None,''):
                    number(row[field],f'{title} · fila {index} · {field}',
                           allow_zero=not(title=='Objetos' and field=='cantidad'))
    expense=[row['concepto'] for row in sheets['Gastos']]
    if len(expense)!=len(set(expense)) or set(expense)-{'Administrativos','Comerciales','Financieros'}:
        raise ValueError('Gastos: utilice las categorías de la plantilla, sin duplicados.')
    if any(cell.data_type=='f' for sheet in book for row in sheet for cell in row):
        raise ValueError('Use valores fuente en la plantilla final. Se encontraron fórmulas de Excel.')
    if movements:=sheets.get('Compras'):
        validate_movements(movements,period)
    _,missing,_,_=audit_template(None,{'id':owner},project,version,book=book,model=model,
                                period=period['periodo'],currency=period['moneda'])
    return Template(company,owner,project,version,period,model,sheets,missing)


def validate_movements(rows,period):
    from ..kardex_compras import COMPRA, DEVOLUCION_PROVEEDOR, SALDO_INICIAL, tipo_movimiento

    if period['moneda']!='PEN':
        raise ValueError('Compras: el formato del kardex tradicional está expresado en soles.')
    identities=set()
    ranges=[(limits(block.split(' a ')[0])[0],limits(block.split(' a ')[-1])[1])
            for block in period['cobertura']]
    for row in rows:
        ident=row.get('compra_id')
        kind=tipo_movimiento(row.get('tipo_movimiento'))
        if not ident or ident in identities or not row.get('item_codigo') or not row.get('unidad') or not kind:
            raise ValueError('Compras: identifique cada movimiento, su material, unidad y tipo sin duplicados.')
        identities.add(ident)
        value=row.get('fecha')
        day=value.date() if isinstance(value,datetime) else date.fromisoformat(str(value)[:10])
        if not any(start<=day<=end for start,end in ranges) or row.get('periodo_id')!=period['periodo_id']:
            raise ValueError(f'Compras: el movimiento {ident} está fuera del periodo importado.')
        number(row.get('cantidad'),f'Compras {ident} · cantidad',False)
        if kind==SALDO_INICIAL:
            number(row.get('importe_soles'),f'Compras {ident} · saldo inicial')
        elif kind in (COMPRA,DEVOLUCION_PROVEEDOR):
            if row.get('precio_unitario_con_igv') not in (None,''):
                number(row.get('precio_unitario_con_igv'),f'Compras {ident} · precio',False)
                number(row.get('igv_pct'),f'Compras {ident} · IGV')
            else:
                number(row.get('costo_unitario_soles'),f'Compras {ident} · costo unitario',False)
        if row.get('flete_soles') not in (None,''):
            number(row['flete_soles'],f'Compras {ident} · flete')


def read(path, account=None):
    data=Path(path).read_bytes()
    book=openpyxl.load_workbook(BytesIO(data),read_only=True,data_only=False)
    try:
        return (inspect(book,account),data) if is_template(book.sheetnames) else (None,data)
    finally:
        book.close()


SCHEMA = """
CREATE TABLE IF NOT EXISTS nexi_importaciones (
    id INTEGER PRIMARY KEY, cuenta TEXT NOT NULL, empresa TEXT NOT NULL, proyecto TEXT NOT NULL,
    version INTEGER NOT NULL, periodo_id TEXT NOT NULL, hash TEXT NOT NULL, archivo TEXT NOT NULL,
    cobertura TEXT NOT NULL, modelo TEXT NOT NULL, plantilla BLOB NOT NULL, pendientes TEXT NOT NULL,
    UNIQUE(cuenta,proyecto,version,periodo_id,hash)
);
CREATE TABLE IF NOT EXISTS nexi_filas (
    importacion INTEGER NOT NULL REFERENCES nexi_importaciones(id), hoja TEXT NOT NULL,
    ordinal INTEGER NOT NULL, datos TEXT NOT NULL, PRIMARY KEY(importacion,hoja,ordinal)
);
CREATE TABLE IF NOT EXISTS nexi_calculos (
    importacion INTEGER PRIMARY KEY REFERENCES nexi_importaciones(id),
    fecha TEXT NOT NULL, resultado TEXT NOT NULL
);
"""


def dump(item):
    return json.dumps(item,ensure_ascii=False,default=lambda value:value.isoformat())


def import_template(path, db, account=None):
    template,data=read(path,account)
    if template is None:
        raise ValueError('Seleccione una plantilla final de Nexi.')
    digest=sha256(data).hexdigest()
    with connection(db) as conn:
        conn.executescript(SCHEMA)
        cursor=conn.execute("""
            INSERT INTO nexi_importaciones
            (cuenta,empresa,proyecto,version,periodo_id,hash,archivo,cobertura,modelo,plantilla,pendientes)
            VALUES (?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(cuenta,proyecto,version,periodo_id,hash) DO NOTHING
        """,(template.owner,template.company,template.project,template.version,template.period['periodo_id'],
             digest,Path(path).name,dump(template.period),dump(template.model),data,dump(template.pending)))
        created=cursor.rowcount==1
        if created:
            ident=cursor.lastrowid
            conn.executemany('INSERT INTO nexi_filas VALUES (?,?,?,?)',
                             ((ident,title,index,dump(row)) for title,rows in template.sheets.items()
                              for index,row in enumerate(rows,2)))
        else:
            ident=conn.execute("""SELECT id FROM nexi_importaciones
                WHERE cuenta=? AND proyecto=? AND version=? AND periodo_id=? AND hash=?""",
                (template.owner,template.project,template.version,template.period['periodo_id'],digest)).fetchone()[0]
    return ident,created,{title:len(rows) for title,rows in template.sheets.items()}


def imports(db, account=None):
    if not Path(db).exists():
        return []
    with connection(db) as conn:
        if not conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='nexi_importaciones'").fetchone():
            return []
        rows=conn.execute("""SELECT id,cuenta,empresa,proyecto,version,archivo,cobertura,modelo,pendientes
            FROM nexi_importaciones WHERE (? IS NULL OR cuenta=?) ORDER BY id DESC""",(account,account))
        return [{**dict(row),'cobertura':json.loads(row['cobertura']),'modelo':json.loads(row['modelo']),
                 'pendientes':json.loads(row['pendientes'])} for row in rows]


def input_rows(db, ident, name):
    with connection(db) as conn:
        rows=conn.execute('SELECT datos FROM nexi_filas WHERE importacion=? AND hoja=? ORDER BY ordinal',(ident,name))
        return [json.loads(row[0]) for row in rows]


def calculate_import(db, ident, account=None):
    with connection(db) as conn:
        row=conn.execute("""SELECT * FROM nexi_importaciones WHERE id=? AND (? IS NULL OR cuenta=?)""",
                         (ident,account,account)).fetchone()
        if row is None:
            raise ValueError('No se encontró la importación de la cuenta actual.')
        result=load_and_calculate(BytesIO(row['plantilla']),{'id':row['cuenta']},row['proyecto'],
                                  row['version'],json.loads(row['modelo']))
        conn.execute("""INSERT INTO nexi_calculos VALUES (?,?,?)
            ON CONFLICT(importacion) DO UPDATE SET fecha=excluded.fecha,resultado=excluded.resultado""",
                     (ident,datetime.now().isoformat(timespec='seconds'),dump(result)))
        return result
