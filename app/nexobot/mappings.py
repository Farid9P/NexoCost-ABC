"""Copiar datos confirmados desde celdas reales, nunca desde cifras generadas por IA."""
import hashlib
import re
from pathlib import Path
import openpyxl
from .model import number


FIELDS={
    'Recursos':('importe_reportado','cantidad','costo_unitario'),
    'Inductores':('valor',),
    'Objetos':('cantidad','ventas_netas','costo_ventas_reportado','cantidad_vendida','inventario_inicial_cantidad','inventario_inicial_valor'),
    'Gastos':('importe',),
}


def resolve(proposals,folder,sources,model):
    """La IA sugiere coordenadas; se lee el número del archivo local inalterado."""
    if not isinstance(proposals,list) or len(proposals)>1000:raise ValueError('La propuesta de celdas no es válida.')
    known={s['archivo']:s for s in sources}
    valid={
        'Recursos':{n['id'] for n in model['nodes'] if n['type']=='EC'},
        'Objetos':{n['id'] for n in model['nodes'] if n['type']=='OC'},
        'Inductores':{e['source']+' → '+e['target'] for e in model['edges']},
        'Gastos':{'Administrativos','Comerciales','Financieros'},
    }
    resolved=[];seen=set();books={}
    try:
        for item in proposals:
            sheet=item.get('tabla');ident=item.get('elemento');field=item.get('campo')
            if sheet not in FIELDS or field not in FIELDS[sheet] or ident not in valid[sheet]:
                raise ValueError('Una propuesta apunta a un campo ajeno al modelo confirmado.')
            target=(sheet,ident,field)
            if target in seen:raise ValueError('Hay fuentes alternativas para un mismo campo. Elija una antes de confirmar.')
            seen.add(target)
            filename=item.get('archivo');source=known.get(filename)
            cell=item.get('celda','');tab=item.get('hoja')
            if source is None or not re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]{0,6}',cell):
                raise ValueError('La propuesta no identifica una fuente y celda válidas.')
            if filename not in books:
                path=Path(folder)/'fuentes'/(source['sha256']+'.xlsx')
                if hashlib.sha256(path.read_bytes()).hexdigest()!=source['sha256']:raise ValueError('La fuente guardada fue modificada; adjúntela de nuevo.')
                books[filename]=openpyxl.load_workbook(path,read_only=True,data_only=False)
            book=books[filename]
            if tab not in book:raise ValueError(f'{filename}: no existe la hoja propuesta.')
            value=book[tab][cell].value
            if not isinstance(value,(int,float)) or isinstance(value,bool):
                raise ValueError(f'{filename} / {tab}!{cell}: no contiene un número fuente. Complete este dato manualmente.')
            value=number(value,f'{filename} / {tab}!{cell}')
            resolved.append({**{k:item[k] for k in ('tabla','elemento','campo','archivo','hoja','celda')},'valor':str(value),'sha256':source['sha256'],'estado':'propuesta'})
        return resolved
    finally:
        for book in books.values():book.close()


def describe(rows):
    return '\n'.join(f'{r["tabla"]} · {r["elemento"]} · {r["campo"]}: {r["valor"]} ({r["archivo"]} / {r["hoja"]}!{r["celda"]})'
                     +(f' · {r["criterio"]}' if r.get('criterio') and r['criterio']!='Valor fuente' else '') for r in rows)


def apply(workbook,rows,*,references=()):
    for entry in rows:
        if entry.get('estado')!='confirmada':raise ValueError('Hay datos fuente sin confirmar.')
        ws=workbook[entry['tabla']];headers=[c.value for c in ws[1]]
        matches=[]
        for row in ws.iter_rows(min_row=2):
            ident=str(row[0].value)+' → '+str(row[1].value) if entry['tabla']=='Inductores' else row[0].value
            if ident==entry['elemento']:matches.append(row[0].row)
        if len(matches)!=1:raise ValueError('La propuesta fuente no corresponde a un elemento único de la plantilla.')
        ws.cell(matches[0],headers.index(entry['campo'])+1).value=float(number(entry['valor'],'Dato confirmado'))
    if rows or references:
        ws=workbook.create_sheet('Procedencia')
        keys=('tabla','elemento','campo','valor','archivo','hoja','celda','sha256','estado','tipo','origen','criterio')
        ws.append(keys)
        for entry in (*rows,*references):
            kind=entry.get('tipo') or ('calculado' if entry.get('criterio','Valor fuente')!='Valor fuente' else 'original')
            record={**entry,'tipo':kind}
            ws.append([record.get(k) for k in keys])
        for row in ws:
            for c in row:
                if c.data_type=='f':c.data_type='s'
