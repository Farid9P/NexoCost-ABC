"""Respuestas exactas que no necesitan consumir tokens."""
import unicodedata


def answer(question,result):
    q=''.join(c for c in unicodedata.normalize('NFKD',question.casefold()) if not unicodedata.combining(c))
    if not result:return None
    if any(x in q for x in ('que periodo','periodo actual','periodo estoy')):
        return f'Periodo analizado: {result["periodo"]}. Moneda: {result["moneda"]}. Fuente: última ejecución de la aplicación.'
    if any(x in q for x in ('costos totales','costo total de cada','costos unitarios','costo unitario de cada')):
        aggregate=set(result.get('unidades_analisis_global',[]))
        lines=[]
        for row in result['objetos']:
            if row['id'] in aggregate:
                lines.append(f'{row["Objeto"]}: costo total agregado {row["Costo total"]} para el periodo. Costo unitario físico no aplicable.')
            else:
                lines.append(f'{row["Objeto"]}: costo total {row["Costo total"]}; cantidad {row["Cantidad"]}; costo unitario {row["Costo unitario"]}.')
        source='\nFuente: última ejecución.'
        if not aggregate:
            source+=' Costo unitario = costo total / cantidad.'
        return '\n'.join(lines)+source
    return None
