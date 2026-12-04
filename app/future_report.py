"""Exportación de resultados, validación histórica y supuestos de un escenario futuro."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


RESULT_COLUMNS = {
    'periodo': 'Periodo', 'escenario': 'Escenario', 'objeto': 'Objeto de costo', 'unidad': 'Unidad',
    'cantidad': 'Producción', 'moneda': 'Moneda', 'costo': 'Costo ABC', 'costo_unitario': 'Costo unitario',
    'ventas': 'Ventas netas', 'costo_ventas': 'Costo de ventas', 'margen': 'Margen bruto',
    'margen_pct': 'Margen bruto %', 'diferencia_costo': 'Cambio de costo vs. base',
    'diferencia_margen': 'Cambio de margen vs. base',
}
DECIMALS = {'cantidad', 'costo', 'costo_unitario', 'ventas', 'costo_ventas', 'margen',
            'diferencia_costo', 'diferencia_margen', 'error_absoluto', 'base_proyectada'}


def export(path, run):
    workbook = Workbook()
    workbook.remove(workbook.active)

    def sheet(title, titles, rows, formats=None):
        page = workbook.create_sheet(title)
        page.append(titles)
        widths = [len(str(value)) for value in titles]
        for row in rows:
            page.append([value if value is not None else 'Pendiente' for value in row])
            for index, cell in enumerate(page[page.max_row]):
                if isinstance(cell.value, str):
                    cell.data_type = 's'
                elif formats and index in formats:
                    cell.number_format = formats[index]
                widths[index] = max(widths[index], len(str(cell.value)))
        for cell in page[1]:
            cell.fill = PatternFill('solid', fgColor='123F4B')
            cell.font = Font(bold=True, color='FFFFFF')
            cell.alignment = Alignment(wrap_text=True, vertical='center')
        page.row_dimensions[1].height = 30
        for index, width in enumerate(widths, 1):
            page.column_dimensions[get_column_letter(index)].width = min(54, max(14, width + 3))
        page.freeze_panes = 'A2'
        page.auto_filter.ref = page.dimensions

    def from_records(title, fields, records):
        formats = {i: ('0.00%' if key == 'margen_pct' else '#,##0.00' if key != 'costo_unitario' else '#,##0.0000')
                   for i, key in enumerate(fields) if key == 'margen_pct' or key in DECIMALS}
        sheet(title, list(fields.values()), ([row.get(key) for key in fields] for row in records), formats)

    from_records('Resultados', RESULT_COLUMNS, run['resultados'])
    from_records('Periodos base de proyeccion', {k: v for k, v in RESULT_COLUMNS.items()
                 if k not in ('costo_unitario', 'margen', 'margen_pct', 'diferencia_costo', 'diferencia_margen')},
                 run['detalle_periodos'])
    from_records('Validacion historica', {
        'periodo': 'Periodo futuro', 'entrada': 'Entrada', 'metodo': 'Método',
        'datos': 'Datos consecutivos', 'horizonte_validado': 'Horizonte validado (periodos)',
        'error_absoluto': 'Error histórico absoluto medio',
        'base_proyectada': 'Entrada proyectada base',
    }, run['detalle_proyeccion'])
    from_records('Compras adicionales', {
        'escenario': 'Escenario', 'fecha': 'Fecha', 'material': 'Material', 'unidad': 'Unidad',
        'cantidad': 'Cantidad', 'costo': 'Costo', 'compra_referencia': 'Compra de referencia',
    }, run['compras_adicionales'])
    from_records('Fuentes importadas', {'periodo': 'Periodo', 'archivo': 'Archivo', 'procesado_en': 'Fecha de proceso'},
                 run['fuentes'])
    metadata = [('Nombre', run['nombre']), ('Origen', run['origen']), ('Método', run['metodo']),
                ('Creado', run['creado']), ('Frecuencia en meses', run['frecuencia_meses']),
                ('Cobertura de demanda con compras', 'Sí' if run['completar_compras'] else 'No'),
                ('Costo de ventas igual a fabricación si se vende toda la producción (Modelo 1)',
                 'Sí' if run['costo_ventas_modelo1'] else 'No'), ('Guía de datos', run['guia'])]
    sheet('Configuracion', ['Concepto', 'Valor'], metadata)
    sheet('Variaciones', ['Escenario', 'Entrada o categoría', 'Variación %'], (
        (scenario, field, float(str(change).replace(',', '.')) / 100)
        for scenario, values in {'Base': (), **run['supuestos']}.items()
        for field, change in [*zip(('Volumen', 'Costos de recursos', 'Precio de venta'), values),
                              *run['ajustes_por_entrada'].get(scenario, {}).items()]
    ), {2: '0.00%'})
    workbook.save(path)
    workbook.close()
