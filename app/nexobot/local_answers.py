"""Respuestas exactas que no necesitan consumir tokens."""
from decimal import Decimal, InvalidOperation
import re
import unicodedata


def _normalized(text):
    return ''.join(c for c in unicodedata.normalize('NFKD', str(text).casefold()) if not unicodedata.combining(c))


def _number(value):
    try:
        number = Decimal(str(value))
        return number if number.is_finite() else None
    except InvalidOperation:
        return None


def _mentioned(question, rows):
    matches = []
    for row in rows:
        names = {_normalized(row.get(key) or '') for key in ('Objeto', 'id', 'codigo_producto', 'codigo_ot', 'descripcion')}
        matching = [name for name in names if len(name) >= 2 and re.search(r'(?<!\w)' + re.escape(name) + r'(?!\w)', question)]
        if matching:
            matches.append((max(map(len, matching)), row))
    if not matches:
        return []
    longest = max(length for length, _ in matches)
    return [row for length, row in matches if length == longest]


def answer(question,result):
    q = _normalized(question)
    if not result:return None
    objects = result.get('objetos', [])
    currency = result.get('moneda', '')
    source = f'Último cálculo del periodo {result.get("periodo", "activo")}'
    mentions = _mentioned(q, objects) if objects else []
    if (objects and not mentions and 'unitario' not in q and 'venta' not in q and
            re.search(r'\b(?:mas costos[oa]|mayor costo|mas costos?|costo mas alto)\b', q)):
        amounts = [_number(row.get('Costo total')) for row in objects]
        if all(amount is not None for amount in amounts):
            maximum = max(amounts)
            names = ', '.join(row['Objeto'] for row, amount in zip(objects, amounts) if amount == maximum)
            return f'**{names} registró el mayor costo total: {currency} {maximum:,.2f}.**\n\n{source}. Se comparó el costo total por objeto.'
    if objects and any(term in q for term in ('rentabilidad', 'margen bruto')) and 'operativ' not in q:
        selected = mentions or (objects if len(objects) == 1 else [])
        if len(selected) == 1:
            name = selected[0]['Objeto']
            state = next((row for row in result.get('estado_resultados', []) if row.get('Objeto') == name), None)
            if state:
                margin = _number(state.get('Margen bruto'))
                sales = _number(state.get('Ventas'))
                if margin is None or sales is None:
                    return f'**La rentabilidad de {name} está pendiente.**\n\nCompleta las ventas y el costo de ventas en el periodo activo.'
                if sales == 0:
                    return f'**{name} tiene ventas de {currency} 0, por lo que el margen bruto porcentual no está definido.**\n\n{source}.'
                return (f'**{name} obtuvo un margen bruto de {margin / sales:.2%} ({currency} {margin:,.2f}).**\n\n'
                        f'{source}. El porcentaje se obtiene al dividir el margen bruto entre las ventas netas.')
    if any(x in q for x in ('que periodo','periodo actual','periodo estoy')):
        return f'Periodo analizado: **{result["periodo"]}**. Moneda: {result["moneda"]}. Fuente: aplicación.'
    if any(x in q for x in ('costos totales','costo total de cada','costos unitarios','costo unitario de cada')):
        aggregate=set(result.get('unidades_analisis_global',[]))
        lines=[]
        for row in result['objetos']:
            if row.get('id') in aggregate:
                lines.append(f'**{row["Objeto"]}: costo total agregado {row["Costo total"]}** para el periodo. Costo unitario físico no aplicable.')
            else:
                lines.append(f'**{row["Objeto"]}: costo total {row["Costo total"]}, costo unitario {row["Costo unitario"]}.** Cantidad: {row["Cantidad"]}.')
        source='\nFuente: última ejecución.'
        if not aggregate:
            source+=' Costo unitario = costo total / cantidad.'
        return '\n'.join(lines)+source
    return None
