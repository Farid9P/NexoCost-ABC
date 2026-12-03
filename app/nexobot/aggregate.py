"""Unidad de análisis para objetos monetarios sin cantidades físicas."""
from .conversation import normalized
from .source_profile import get, numeric


GLOBAL_UNIT = 'Unidad de análisis global'
GLOBAL_EXPLANATION = ('El valor 1 representa la totalidad del objeto de costo durante el periodo '
                      'seleccionado. El importe resultante es un costo total agregado, no un costo por unidad física.')


def aggregate_estimates(profile, model, mappings):
    from .source_model import scope, unique
    from .template_plan import key, make_row

    objects = unique(scope(profile, 'objetos'), 'objeto')
    physical = {str(get(row,'objeto')) for kind in ('objetos','ventas','viajes')
                for row in scope(profile,kind) if any(get(row,field) not in (None,'') for field in
                    ('cantidad','unidades_vendidas','stock_unidades','viajes'))}
    known = {key(row): row for row in mappings}
    for node in model['nodes']:
        if node['type'] != 'OC':
            continue
        ident, name = node['id'], node['name']
        record = objects.get(name, {})
        classification = next((record[field] for field in ('nivel', 'tipo_objeto', 'tipo')
                               if field in record and is_aggregate_label(get(record, field))), None)
        if not classification or name in physical:
            continue
        if any(('Objetos', ident, field) in known for field in ('cantidad','cantidad_vendida','inventario_inicial_cantidad')):
            continue
        incoming = [edge for edge in model['edges'] if edge['target'] == ident]
        references = [known.get(('Recursos', edge['source'], 'importe_reportado')) for edge in incoming]
        if not references or not all(references) or any(edge['method'] != 'direct' for edge in incoming):
            continue
        reference = references[0]
        row = make_row('Objetos', ident, 'cantidad', 1, [classification], profile.get('archivo_fuente', ''),
                       reference.get('sha256', profile.get('sha256_fuente', '')), GLOBAL_UNIT)
        related = [ref.get('origen') for ref in references if ref.get('origen')]
        if related:
            row['origen'] += '; ' + '; '.join(dict.fromkeys(related))
        row.update(tipo='estimado', estado='propuesta', justificacion=GLOBAL_EXPLANATION,
                   incertidumbre='Baja · convención de análisis, sin estimación de volumen físico')
        yield row


def is_aggregate_label(value):
    labels = normalized(value or '').split()
    return any(word in labels for word in ('agregado','agregada','consolidado','consolidada','global')) or (
        'total' in labels and 'empresa' in labels)


def approved_global_units(book):
    if 'Supuestos ABC' not in book:
        return set()
    rows = book['Supuestos ABC'].values
    fields = next(rows, ())
    return {record.get('Elemento') for row in rows if (
        (record := dict(zip(fields, row))).get('Criterio') == GLOBAL_UNIT
        and record.get('Tabla') == 'Objetos' and record.get('Campo') == 'cantidad'
        and record.get('Elemento') and numeric(record.get('Valor aprobado')) == 1
    )}


def present_objects(result):
    rows = result.get('objetos', [])
    aggregate_ids = set(result.get('unidades_analisis_global', ()))
    if not aggregate_ids:
        return rows
    return [{'Objeto': row['Objeto'], 'id': row['id'], 'Cantidad': row['Cantidad'],
             'Base de cantidad': 'Unidad de análisis global' if row['id'] in aggregate_ids else 'Unidad física',
             'Costo total': row['Costo total'],
             'Costo unitario físico': 'No aplica' if row['id'] in aggregate_ids else row['Costo unitario']}
            for row in rows]
