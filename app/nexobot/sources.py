"""Inspección local de fuentes: conservar procedencia y no ejecutar fórmulas."""
import hashlib
from io import BytesIO
from pathlib import Path
import openpyxl
from collections import Counter
from openpyxl.utils import get_column_letter
from .source_profile import ProfileReader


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
    relevant=('period','objeto','actividad','recurso','moneda','sistema','unidad','uso','observ','concepto','rubro')
    for sheet in book:
        check()
        sheet.reset_dimensions()
        reader.start(sheet.title)
        rows, notes, headers, profiles = [], [], [], {}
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
            if count == 1:
                headers = [str(value or '')[:160] for value in row]
                profiles = {i: Counter() for i,h in enumerate(headers) if any(k in h.casefold() for k in relevant)}
            else:
                filled.update(i for i,h in enumerate(headers) if h and i < len(row) and row[i] not in (None,''))
                for i,profile in profiles.items():
                    if i < len(row) and row[i] is not None and len(profile) < 100:
                        profile[str(row[i])[:250]] += 1
            if len(rows)<12 or notes_sheet and len(notes)<100:
                values = []
                for i,value in enumerate(row,1):
                    if value not in (None,''):
                        values.append({'celda':f'{get_column_letter(i)}{rownum}','valor':str(value)[:500]})
                        if len(values) == 30:
                            break
                if len(rows)<12:
                    rows.append(values)
                if count>1 and notes_sheet and len(notes)<100:
                    notes.append(values[:10])
        columns=[{'columna':headers[i],'valores_distintos':list(p),'limite_valores':100} for i,p in profiles.items()]
        result['hojas'].append({'hoja':sheet.title,'filas':count,'muestra':rows,
            'muestra_parcial':count>12,'perfil_columnas':columns,'notas_pendientes':notes,
            'tipo_lectura':reader.current if reader.columns else '',
            'encabezados':[header for header in headers if header],
            'campos_sin_valor':[h for i,h in enumerate(headers) if h and count>1 and not filled[i]]})
    result['perfil_local']=reader.profile()
    result['perfil_local']['sha256_fuente']=digest
    return result
