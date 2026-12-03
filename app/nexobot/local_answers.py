"""Respuestas exactas que no necesitan consumir tokens."""
import unicodedata


def answer(question,result):
    q=''.join(c for c in unicodedata.normalize('NFKD',question.casefold()) if not unicodedata.combining(c))
    if not result:return None
    if any(x in q for x in ('que periodo','periodo actual','periodo estoy')):
        return f'Periodo analizado: {result["periodo"]}. Moneda: {result["moneda"]}. Fuente: última ejecución de la aplicación.'
    if any(x in q for x in ('costos totales','costo total de cada','costos unitarios','costo unitario de cada')):
        return '\n'.join(f'{r["Objeto"]}: costo total {r["Costo total"]}; cantidad {r["Cantidad"]}; costo unitario {r["Costo unitario"]}.' for r in result['objetos'])+'\nFuente: última ejecución. Costo unitario = costo total / cantidad.'
    return None
