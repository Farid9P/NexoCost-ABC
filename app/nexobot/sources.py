"""Inspección local de fuentes: conservar procedencia y no ejecutar fórmulas."""
import hashlib
from io import BytesIO
import json
from pathlib import Path
import re
from uuid import uuid4
import openpyxl
from collections import Counter, deque
from openpyxl.utils import get_column_letter
from .source_profile import NUMERIC_FIELDS, READING_VERSION, ProfileReader, numeric, row_values_key


def cells_at(rownum,row):
    return [{'celda':f'{get_column_letter(i)}{rownum}','valor':str(value)[:500]}
            for i,value in enumerate(row[:36],1) if value not in (None,'')]


def inspect_excel(path):
    path=Path(path)
    if path.suffix.lower()!='.xlsx':
        raise ValueError('Adjunte un archivo .xlsx; convierta los .xls antiguos desde Excel.')
    data=path.read_bytes()
    wb=openpyxl.load_workbook(BytesIO(data),read_only=True,data_only=True)
    try:
        return inspect_workbook(wb, path.name, hashlib.sha256(data).hexdigest())
    finally:wb.close()


def inspect_workbook(book, name, digest, check=lambda: None, *, suggestions=None):
    result={'archivo':name,'sha256':digest,'hojas':[]}
    reader=ProfileReader(name,suggestions)
    applied={}
    relevant=('period','objeto','actividad','recurso','moneda','sistema','unidad','uso','observ','concepto','rubro')
    for sheet in book:
        check()
        sheet.reset_dimensions()
        reader.start(sheet.title)
        rows, notes, headers, profiles = [], [], [], {}
        distributed=[]
        tail=deque(maxlen=2)
        filled = Counter()
        count = 0
        notes_sheet = any(word in sheet.title.casefold() for word in ('pendiente','completar','lectura'))
        for rownum,row in enumerate(sheet.iter_rows(values_only=True),1):
            if rownum % 256 == 0:
                check()
            if not any(value not in (None,'') for value in row):
                continue
            reader.add_row(rownum,row)
            count += 1
            if count > 50000:
                raise ValueError(f'{sheet.title}: excede 50 000 filas; divida el archivo.')
            if count==1 or rownum==reader.header_row:
                headers = [str(value or '')[:160] for value in row]
                profiles = {i: Counter() for i,h in enumerate(headers) if any(k in h.casefold() for k in relevant)}
                filled.clear()
            else:
                filled.update(i for i,h in enumerate(headers) if h and i < len(row) and row[i] not in (None,''))
                for i,profile in profiles.items():
                    if i < len(row) and row[i] is not None and len(profile) < 100:
                        profile[str(row[i])[:250]] += 1
            tail.append((rownum,row[:36]))
            if (count<=3 or count & (count-1)==0 or rownum==reader.header_row) and len(distributed)<18:
                distributed.append((rownum,row[:36]))
            if len(rows)<12 or notes_sheet and len(notes)<100:
                values=cells_at(rownum,row)[:30]
                if len(rows)<12:
                    rows.append(values)
                if count>1 and notes_sheet and len(notes)<100:
                    notes.append(values[:10])
        columns=[{'columna':headers[i],'valores_distintos':list(p),'limite_valores':100} for i,p in profiles.items()]
        if reader.header_row:
            headers=[str(value or '')[:160] for value in reader.headers]
        semantic=dict([*distributed[:6],*distributed[-3:],*tail])
        if reader.applied_suggestion:
            applied[sheet.title]=reader.applied_suggestion
        result['hojas'].append({'hoja':sheet.title,'filas':count,'muestra':rows,
            'muestra_parcial':count>12,'perfil_columnas':columns,'notas_pendientes':notes,
            'tipo_lectura':reader.current if reader.columns else '',
            'fila_encabezados':reader.header_row,'columnas_leidas':reader.columns,
            'muestra_semantica':[cells_at(n,semantic[n]) for n in sorted(semantic)],
            'encabezados_por_columna':{str(i+1):header for i,header in enumerate(headers[:70]) if header},
            'encabezados':[header for header in headers if header],
            'campos_sin_valor':[h for i,h in enumerate(headers) if h and count>1 and not filled[i]]})
    audit=[]
    for kind,records in reader.tables.items():
        if kind in ('recursos','objetos','centros','actividades','saldos_comerciales','recurso_ac'):
            seen={}
            unique=[]
            for row in records:
                key=row_values_key(row)
                anchor=next(iter(row.values()))
                if key in seen:
                    if len(audit)<18:
                        audit.append(f'Fila repetida en {anchor["hoja"]}!{anchor["celda"]}; '
                                     f'se conserva {seen[key]["hoja"]}!{seen[key]["celda"]}.')
                    continue
                seen[key]=anchor
                unique.append(row)
            reader.tables[kind]=unique
    for records in reader.tables.values():
        for row in records:
            for field in NUMERIC_FIELDS.intersection(row):
                item=row[field]
                if numeric(item['valor']) is None and len(audit)<24:
                    audit.append(f'{item["hoja"]}!{item["celda"]} · {item["encabezado"]}: valor numérico sin formato inequívoco.')
    result['perfil_local']=reader.profile()
    result['perfil_local']['sha256_fuente']=digest
    result['perfil_local']['diagnostico_lectura']=audit
    result['interpretacion_aplicada']=applied
    for sheet in result['hojas']:
        if sheet['tipo_lectura'] or not sheet['filas'] or sheet['notas_pendientes']:
            continue
        result['perfil_local']['diagnostico_lectura'].append(
            f'{sheet["hoja"]}: estructura pendiente de interpretar. Encabezados visibles: '
            +', '.join(sheet['encabezados'][:6]))
    return result


def interpretation_path(folder,digest):
    if not re.fullmatch(r'[0-9a-f]{64}',digest):
        raise ValueError('Huella del Excel fuente inválida.')
    return Path(folder)/'fuentes'/f'{digest}.lectura-{READING_VERSION}.json'


def cached_interpretation(folder,digest):
    path=interpretation_path(folder,digest)
    try:
        payload=json.loads(path.read_text(encoding='utf-8'))
    except (OSError,ValueError):
        return {}
    return payload if isinstance(payload,dict) else {}


def remember_interpretation(folder,digest,suggestions):
    path=interpretation_path(folder,digest)
    temp=path.with_name(f'{path.name}.{uuid4().hex}.tmp')
    try:
        temp.write_text(json.dumps(suggestions,ensure_ascii=False),encoding='utf-8')
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)
