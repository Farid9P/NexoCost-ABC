"""Escenarios separados de la base: cambios explícitos y cálculo local."""
from decimal import Decimal, InvalidOperation
from pathlib import Path
import json
import uuid
import openpyxl
from .mappings import FIELDS
from .model import number
from .templates import load_and_calculate


def validate(proposal):
    if not isinstance(proposal,dict) or not isinstance(proposal.get('supuestos'),str):raise ValueError('El escenario necesita explicar sus supuestos.')
    changes=proposal.get('cambios')
    if not isinstance(changes,list) or not 1<=len(changes)<=50:raise ValueError('El escenario necesita de 1 a 50 cambios.')
    seen=set()
    for c in changes:
        if not isinstance(c,dict) or c.get('tabla') not in FIELDS or c.get('campo') not in FIELDS[c['tabla']]:raise ValueError('Campo de escenario no permitido.')
        key=(c['tabla'],c.get('elemento'),c['campo'])
        if key in seen:raise ValueError('El escenario cambia dos veces el mismo dato.')
        seen.add(key)
        try:variation=Decimal(str(c.get('variacion_porcentual')))
        except InvalidOperation:raise ValueError('Indique un porcentaje de variación válido.') from None
        if not variation.is_finite() or variation < -100 or variation > 1000:raise ValueError('Las variaciones admitidas van de -100 % a 1000 %.')
    return proposal


def run(path,folder,account,project,version,model,proposal):
    validate(proposal)
    baseline=load_and_calculate(path,account,project,version,model)
    directory=Path(folder)/project/str(version)/'escenarios'/uuid.uuid4().hex
    directory.mkdir(parents=True)
    target=directory/'entradas.xlsx';wb=openpyxl.load_workbook(path)
    evidence=[]
    try:
        for change in proposal['cambios']:
            ws=wb[change['tabla']];headers=[c.value for c in ws[1]]
            candidates=[]
            for row in ws.iter_rows(min_row=2):
                ident=str(row[0].value)+' → '+str(row[1].value) if change['tabla']=='Inductores' else row[0].value
                if ident==change['elemento']:candidates.append(row[0].row)
            if len(candidates)!=1:raise ValueError('El escenario menciona un elemento que no está en la plantilla.')
            cell=ws.cell(candidates[0],headers.index(change['campo'])+1)
            original=number(cell.value,'Base del escenario')
            value=original*(Decimal(1)+Decimal(str(change['variacion_porcentual']))/100)
            cell.value=float(value)
            evidence.append({**change,'original':str(original),'propuesto':str(value),'celda':cell.coordinate})
        wb.save(target)
    finally:wb.close()
    result=load_and_calculate(target,account,project,version,model)
    original={r['id']:r for r in baseline['objetos']};comparison=[]
    for row in result['objetos']:
        before=Decimal(original[row['id']]['Costo total']);after=Decimal(row['Costo total'])
        comparison.append({'Objeto':row['Objeto'],'Costo base':str(before),'Costo escenario':str(after),'Variación del costo':str(after-before)})
    record={'supuestos':proposal['supuestos'],'cambios':evidence,'comparacion':comparison,'resultado':result,'base':baseline,'estado':'simulado, no aplicado'}
    (directory/'resultado.json').write_text(json.dumps(record,ensure_ascii=False,indent=2),encoding='utf-8')
    return record
