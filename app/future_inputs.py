"""Adaptadores entre las entradas proyectadas y los motores ABC existentes."""
from calendar import monthrange
from copy import deepcopy
from datetime import date
from io import BytesIO
import math
from pathlib import Path

import openpyxl

from . import analisis_periodos as ap
from .costing_abc import run_model_1_calculation
from .database import db_session, initialize_database
from .future_forecast import month_index, month_label, period_label
from .kardex_compras import (
    COMPRA, CONSUMO, DEVOLUCION_PROVEEDOR, KardexItem, SALDO_INICIAL,
    TOLERANCIA, tipo_movimiento, valorizar,
)
from .nexobot import classic
from .nexobot.aggregate import approved_global_units
from .nexobot.model import number


CLASSIC_FIELDS = {
    'objetos_costo': (('objeto_costo_id', 'codigo_producto', 'unidad'),
                     {'cantidad_producida': 'volumen', 'cantidad_piezas': 'volumen'}),
    'Personal_directos': (('codigo_actividad',), {
        'kg_producidos_periodo': 'volumen', 'salario_mensual_operario_soles': 'recursos',
    }),
    'servicios_directos': (('ot_id', 'servicio_directo'), {'cantidad': 'volumen', 'costo_unitario_soles': 'recursos'}),
    'costo_otros_recursos(CI)': (('codigo_recurso',), {'importe_soles': 'recursos'}),
    'Soporte_Mantenimiento(CI)': (('equipo_codigo',), {'costo_equipo_soles': 'recursos'}),
    'Soporte_Control_Calidad(CI)': (('prueba_laboratorio',), {'costo_unitario_soles': 'recursos'}),
    'Soporte_Ingenieria(CI)': (('tipo_plano',), {'costo_unitario_soles': 'recursos'}),
}


def numeric(value):
    if value in ('', None):
        return None
    if isinstance(value, bool):
        raise ValueError('Una entrada numérica contiene un valor lógico.')
    val = float(value)
    if not math.isfinite(val) or val < 0:
        raise ValueError('Las entradas proyectables deben ser números finitos no negativos.')
    return val


def by_key(rows, columns):
    counts = {}
    for row in rows:
        key = tuple(row.get(column) for column in columns)
        counts[key] = counts.get(key, 0) + 1
        yield (*key, counts[key]), row


def apply_fields(data, change, specifications):
    for table, (keys, fields) in specifications.items():
        for key, row in by_key(data.get(table, ()), keys):
            for field, category in fields.items():
                if row.get(field) not in (None, ''):
                    row[field] = change((table, *key, field), row[field], category)


def set_sales(row, key, change, quantity, updated, sales_field):
    # Con cantidad conocida, estimar precio y volumen por separado. Con solo el
    # importe, el escenario modela su variación sin afirmar un precio unitario.
    sales = numeric(row.get(sales_field))
    if sales is None:
        return
    if quantity:
        price = change((*key, 'precio derivado'), sales / quantity, 'precio')
        row[sales_field] = price * updated
    elif quantity == 0 and updated and sales == 0:
        row[sales_field] = None
    else:
        price_adjusted = change((*key, sales_field), sales, 'precio')
        row[sales_field] = change((*key, 'factor de ventas'), price_adjusted, 'volumen', history=False)


def change_movements(rows, change):
    ordered = sorted(rows, key=lambda row: str(row['fecha'])[:10])
    for key, row in by_key(ordered, ('item_codigo', 'tipo_movimiento', 'destino', 'unidad')):
        kind = tipo_movimiento(row['tipo_movimiento'])
        if kind == SALDO_INICIAL:
            continue
        row['cantidad'] = change(('Compras', *key, 'cantidad'), row['cantidad'], 'volumen')
        if kind in (COMPRA, DEVOLUCION_PROVEEDOR):
            for field in ('costo_unitario_soles', 'precio_unitario_con_igv', 'flete_soles'):
                if row.get(field) not in (None, ''):
                    row[field] = change(('Compras', *key, field), row[field], 'recursos')


def material_unit(row):
    return str(row.get('unidad') or '').strip().casefold()


def initial_materials(rows):
    units = {}
    for row in rows:
        code = str(row['item_codigo'])
        unit = material_unit(row)
        if units.setdefault(code, unit) != unit:
            raise ValueError(f'Kardex de materias primas. {code} tiene movimientos con distintas unidades.')
    balances = valorizar(rows)
    if any(item.avisos or not item.cuadra for item in balances):
        detail = next((f'{item.item_codigo}: {item.avisos[0]}' for item in balances if item.avisos),
                      'Los saldos no concilian.')
        raise ValueError(f'Kardex de materias primas. {detail}')
    return {item.item_codigo: (item.saldo_final_cantidad, item.saldo_final_total) for item in balances}


def future_movements(rows, balances, first, span, period_id, source_first):
    if not rows:
        return []
    opening, movements, materials = [], [], {}
    # Varios días de origen pueden coincidir al proyectar un mes más corto.
    for row in sorted(rows, key=lambda item: str(item['fecha'])[:10]):
        code = str(row['item_codigo'])
        materials.setdefault(code, row)
        if tipo_movimiento(row['tipo_movimiento']) == SALDO_INICIAL:
            continue
        original = date.fromisoformat(str(row['fecha'])[:10])
        relative = month_index(original) - source_first
        target = date.fromisoformat(month_label(first + min(max(relative, 0), span - 1)) + '-01')
        day = min(original.day, monthrange(target.year, target.month)[1])
        movements.append({**row, 'periodo_id': period_id, 'fecha': target.replace(day=day).isoformat()})
    for index, (code, (units, amount)) in enumerate(balances.items(), 1):
        if units <= 0:
            continue
        source = materials[code]
        opening.append({
            **dict.fromkeys(source), 'item_codigo': code, 'periodo_id': period_id,
            **{k: source.get(k) for k in ('item_descripcion', 'almacen', 'unidad')},
            'compra_id': f'SIM-SALDO-{index}', 'tipo_movimiento': SALDO_INICIAL,
            'cantidad': units, 'importe_soles': max(0.0, amount), 'fecha': month_label(first) + '-01',
            'fuente': 'Saldo final del periodo anterior del escenario o base de origen',
        })
    return opening + movements


def supplemental_purchases(rows, enabled, audit):
    if not enabled:
        return rows
    inventory, previous, output = {}, {}, []
    ordered = sorted(rows, key=lambda row: (row['fecha'], tipo_movimiento(row['tipo_movimiento']) != SALDO_INICIAL))
    for row in ordered:
        code = str(row['item_codigo'])
        item = inventory.setdefault(code, KardexItem(code))
        kind = tipo_movimiento(row['tipo_movimiento'])
        key = (code, material_unit(row))
        shortage = numeric(row['cantidad']) - item.saldo_final_cantidad
        if kind == CONSUMO and shortage > TOLERANCIA and key in previous:
            buy = previous[key]
            extra = {
                **buy, 'cantidad': shortage, 'fecha': row['fecha'], 'documento': None,
                'compra_id': f'SIM-EXTRA-{len(output)}-{row["compra_id"]}',
                'flete_soles': numeric(buy.get('flete_soles') or 0) * shortage / numeric(buy['cantidad']),
                'detalle': 'Compra proyectada para cubrir el faltante de este consumo',
                'fuente': f'Precio y flete unitario de la compra proyectada {buy["compra_id"]}',
            }
            value = item.registrar(extra).ing_total
            output.append(extra)
            audit.append({'material': code, 'fecha': row['fecha'], 'unidad': row['unidad'],
                          'cantidad': shortage, 'costo': value, 'compra_referencia': buy['compra_id']})
        registered = item.registrar(row)
        if kind == COMPRA and registered is not None and registered.ing_total > 0:
            previous[key] = row
        output.append(row)
    return output


def classic_inputs(data, change):
    previous_kg = [numeric(row.get('kg_producidos_periodo')) for row in data.get('Personal_directos', [])]
    apply_fields(data, change, CLASSIC_FIELDS)
    for row, before in zip(data.get('Personal_directos', []), previous_kg):
        # Mantener las relaciones físicas usadas por el MOD. La dotación, los
        # tiempos por kg y las reglas de redondeo se conservan del periodo base.
        if before:
            ratio = row['kg_producidos_periodo'] / before
            for col in ('horas_reales_trabajadas_periodo', 'horas_estandar_totales_periodo',
                        'tiempo_real_total_minutos_periodo'):
                if row.get(col) is not None:
                    row[col] *= ratio
    units = {row['objeto_costo_id']: row.get('unidad') for row in data.get('objetos_costo', ())}
    for key, row in by_key(data.get('ventas', ()), ('ot_id', 'codigo_producto')):
        key = (*key, units.get(row.get('ot_id')))
        quantity = numeric(row.get('cantidad_vendida'))
        updated = change(('Ventas', *key, 'cantidad_vendida'), quantity, 'volumen') if quantity is not None else None
        set_sales(row, ('Ventas', *key), change, quantity, updated, 'ventas_netas_soles')
        if updated is not None:
            row['cantidad_vendida'] = updated
            row['valor_venta_unitario_soles'] = row['ventas_netas_soles'] / updated if updated and row.get('ventas_netas_soles') is not None else None
    change_movements(data.get('compras', ()), change)


def nexi_inputs(data, change, global_units):
    for row in data['Recursos']:
        key = ('Recursos', row['id'])
        if row.get('cantidad') is not None and row.get('costo_unitario') is not None:
            row['cantidad'] = change((*key, 'cantidad'), row['cantidad'], 'ninguno')
            row['costo_unitario'] = change((*key, 'costo_unitario'), row['costo_unitario'], 'recursos')
            if row.get('importe_reportado') is not None:
                row['importe_reportado'] = row['cantidad'] * row['costo_unitario']
        elif row.get('importe_reportado') is not None:
            row['importe_reportado'] = change((*key, 'importe_reportado'), row['importe_reportado'], 'recursos')
    for row in data['Inductores']:
        if row['metodo'] == 'quantity':
            row['valor'] = change(('Inductores', row['origen'], row['destino'], 'valor'), row['valor'], 'ninguno')
    for row in data['Objetos']:
        key = ('Objetos', row['id'])
        if row['id'] not in global_units:
            row['cantidad'] = change((*key, 'cantidad'), row['cantidad'], 'volumen')
        quantity = numeric(row.get('cantidad_vendida'))
        if quantity is not None:
            row['cantidad_vendida'] = change((*key, 'cantidad_vendida'), quantity, 'volumen')
        elif row['costo_ventas_reportado'] is not None:
            cost = change((*key, 'costo_ventas_reportado'), row['costo_ventas_reportado'], 'ninguno')
            row['costo_ventas_reportado'] = change((*key, 'factor del costo de ventas'), cost, 'volumen', history=False)
        set_sales(row, key, change, quantity, row.get('cantidad_vendida'), 'ventas_netas')
    for row in data['Gastos']:
        if row['importe'] is not None:
            row['importe'] = change(('Gastos', row['concepto'], 'importe'), row['importe'], 'recursos')
    change_movements(data.get('Compras', ()), change)


def recalc_classic(data, base, start, scratch, carry, assume_cogs, top_up, audit):
    if any(numeric(row.get('cantidad_producida')) in (None, 0) for row in data['objetos_costo']):
        raise ValueError('Verifique que cada objeto tenga una producción proyectada mayor que cero.')
    period = data['periodo'][0]
    current = month_label(start)
    end = date.fromisoformat(current + '-01')
    period_id = period['periodo_id']
    for rows in data.values():
        for row in rows:
            if row.get('periodo_id') == period_id:
                row['periodo_id'] = current
    period.update(periodo=current, fecha_inicio=end.isoformat(),
                  fecha_fin=end.replace(day=monthrange(end.year, end.month)[1]).isoformat())
    data['compras'] = future_movements(data.get('compras', []), carry, start, 1, current, base)
    data['compras'] = supplemental_purchases(data['compras'], top_up, audit)
    carry = initial_materials(data['compras'])
    db = Path(scratch) / 'escenario.sqlite'
    initialize_database(db)
    with db_session(db) as conn:
        ap.cargar_datos_en_base(conn, data)
    run_model_1_calculation(db)
    with db_session(db) as conn:
        costs = ap.volcar_resultados(conn)['hoja_costos_ot']
    sales = {}
    for row in data.get('ventas', []):
        sales.setdefault(row['ot_id'], []).append(row)
    objects = {r['objeto_costo_id']: r for r in data['objetos_costo']}
    output = []
    for cost in costs:
        obj = objects[cost['objeto_costo_id']]
        group = sales.get(cost['ot_id'], [])
        income = [numeric(row.get('ventas_netas_soles')) for row in group]
        sold = [numeric(row.get('cantidad_vendida')) for row in group]
        units = cost['cantidad_producida']
        amount = cost['costo_total_ot']
        cogs = (amount if assume_cogs and sold and all(q is not None for q in sold)
                and math.isclose(sum(sold), units, rel_tol=1e-9, abs_tol=1e-7) else None)
        output.append({'objeto_id': obj['objeto_costo_id'],
                       'objeto': obj['descripcion_producto'], 'unidad': obj['unidad'],
                       'cantidad': units, 'costo': amount,
                       'ventas': sum(income) if income and all(v is not None for v in income) else None,
                       'costo_ventas': cogs})
    return output, carry, {}


def closing_objects(data, result):
    costs = {row['id']: number(row['Costo total'], 'Costo del objeto') for row in result['objetos']}
    balances = {}
    for row in data['Objetos']:
        if row.get('cantidad_vendida') is not None:
            available = (number(row['inventario_inicial_cantidad'], 'Inventario inicial') +
                         number(row['cantidad'], 'Producción', False))
            units = available - number(row['cantidad_vendida'], 'Cantidad vendida')
            value = number(row['inventario_inicial_valor'], 'Valor inicial') + costs[row['id']]
            balances[row['id']] = units, value / available * units
    return balances


def nexi_book(blob):
    with BytesIO(blob) as source:
        return openpyxl.load_workbook(source)


def recalc_nexi(data, source, start, span, carry, finished, top_up, audit):
    period_id = period_label(start, span)
    period = classic.period_metadata(period_id, source['cobertura']['moneda'])
    if 'Compras' in data:
        data['Compras'] = future_movements(data['Compras'], carry, start, span, period_id, source['inicio'])
        data['Compras'] = supplemental_purchases(data['Compras'], top_up, audit)
        carry = initial_materials(data['Compras'])
    for row in data['Objetos']:
        if row['id'] in finished:
            row['inventario_inicial_cantidad'], row['inventario_inicial_valor'] = finished[row['id']]
            # El COGS reportado de la base ya se validó. En el futuro lo calcula el promedio.
            row['costo_ventas_reportado'] = None
    book = nexi_book(source['plantilla'])
    try:
        if 'Perfil_confirmado' in book:
            for cells in book['Perfil_confirmado'].iter_rows():
                if cells[0].value == 'Periodos':
                    cells[1].value = period_id
        data['Periodo'] = [{**period, 'periodo': period_id}]
        for sheet in ('Periodo', 'Recursos', 'Inductores', 'Objetos', 'Gastos', 'Compras'):
            if sheet not in book:
                continue
            page = book[sheet]
            keys = [c.value for c in page[1]]
            if sheet == 'Compras' and data[sheet]:
                for field in ('importe_soles', 'flete_soles', 'fuente', 'detalle'):
                    if field not in keys:
                        keys.append(field)
                        page.cell(1, len(keys), field)
            if page.max_row > 1:
                page.delete_rows(2, page.max_row - 1)
            for row in data[sheet]:
                page.append([row.get(field) for field in keys])
        with BytesIO() as buffer:
            book.save(buffer)
            result = classic.calculate_workbook(buffer.getvalue(), source)
    finally:
        book.close()
    global_units = set(result.get('unidades_analisis_global', ()))
    costs, states = result['objetos'], result['estado_resultados']
    model_nodes = {n['id']: n for n in source['definition']['nodes']}
    input_objects = {row['id']: row for row in data['Objetos']}
    if len(costs) != len(states):
        raise ValueError('El motor no devolvió un estado por cada objeto de costo.')
    # El estado conserva el orden de la hoja Objetos, que puede diferir del modelo.
    by_id = dict(zip(input_objects, states))
    output = []
    for cost in costs:
        ident = cost['id']
        state = by_id[ident]
        units, amount = numeric(cost['Cantidad']), numeric(cost['Costo total'])
        income = numeric(state['Ventas']) if state['Ventas'] != 'Pendiente' else None
        cogs = numeric(state['Costo de ventas']) if state['Costo de ventas'] != 'Pendiente' else None
        output.append({'objeto_id': ident, 'objeto': cost['Objeto'],
                       'unidad': ('Análisis global' if ident in global_units else model_nodes[ident].get('unit', '')),
                       'cantidad': None if ident in global_units else units, 'costo': amount,
                       'ventas': income, 'costo_ventas': cogs})
    return output, carry, closing_objects(data, result)


def load_nexi(record):
    book = nexi_book(record['plantilla'])
    try:
        template = classic.inspect(book, record['cuenta'])
        return deepcopy(template.sheets), set(approved_global_units(book))
    finally:
        book.close()
