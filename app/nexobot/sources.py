"""Inspección local de fuentes: conservar procedencia y no ejecutar fórmulas."""
import hashlib
from pathlib import Path
import openpyxl
from collections import Counter


def inspect_excel(path):
    path=Path(path)
    if path.suffix.lower()!='.xlsx':
        raise ValueError('Adjunte un archivo .xlsx; convierta los .xls antiguos desde Excel.')
    digest=hashlib.sha256(path.read_bytes()).hexdigest()
    result={'archivo':path.name,'sha256':digest,'hojas':[]}
    wb=openpyxl.load_workbook(path,read_only=True,data_only=True)
    try:
        for sheet in wb:
            rows=[];count=0;headers=[];profiles=[];notes=[]
            for row in sheet.iter_rows():
                values=[{'celda':c.coordinate,'valor':str(c.value)[:500]} for c in row if c.value is not None]
                if values:
                    count+=1
                    if len(rows)<12:rows.append(values[:30])
                    if count==1:
                        headers=[str(c.value or '') for c in row];profiles=[Counter() for c in row]
                    else:
                        for i,c in enumerate(row[:len(profiles)]):
                            if c.value is not None and len(profiles[i])<100:profiles[i][str(c.value)[:250]]+=1
                        if any(word in sheet.title.casefold() for word in ('pendiente','completar','lectura')) and len(notes)<100:notes.append(values[:10])
                if count>50000:raise ValueError(f'{sheet.title}: excede 50 000 filas; divida el archivo.')
            relevant=('period','objeto','actividad','recurso','moneda','sistema','unidad','uso','observ','concepto')
            columns=[{'columna':h,'valores_distintos':list(p),'limite_valores':100} for h,p in zip(headers,profiles) if any(k in h.casefold() for k in relevant)]
            result['hojas'].append({'hoja':sheet.title,'filas':count,'muestra':rows,'muestra_parcial':count>12,'perfil_columnas':columns,'notas_pendientes':notes})
    finally:wb.close()
    return result
