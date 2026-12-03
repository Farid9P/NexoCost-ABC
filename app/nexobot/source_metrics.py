"""Mediciones operativas y entradas comerciales con trazabilidad por periodo."""
from collections import defaultdict

from .conversation import normalized
from .source_model import annual_coverage, grouped, named, scope, sum_field, unique
from .source_profile import get, numeric, period_key, selected_periods


def driver_kind(label):
    text = normalized(label or '')
    if 'viaj' in text:
        return 'viajes'
    if 'kilometr' in text or 'km' in text.split():
        return 'kilómetros'
    if 'hora' in text:
        return 'horas'
    return ''


def transport_metrics(profile):
    objects = unique(scope(profile, 'objetos'), 'objeto')
    metrics = {}
    for code, records in grouped(scope(profile, 'viajes'), 'objeto').items():
        by_period = grouped(records, 'periodo')
        if any(len(rows) != 1 for rows in by_period.values()):
            continue
        trips, refs = sum_field(records, 'viajes')
        if trips is None:
            continue
        metrics[code] = {'viajes': (trips, refs, 'Suma de viajes reportados')}
        master = objects.get(code, {})
        for unit, field in (('kilómetros', 'distancia'), ('horas', 'duracion')):
            value = numeric(get(master, field))
            if value is not None:
                metrics[code][unit] = (trips * value, [*refs, master[field]],
                                       f'Viajes reportados × {unit} por viaje del catálogo maestro')
    return metrics


def commercial_inputs(profile):
    """Relaciona compras y saldos contables. Conserva por separado las demás bases."""
    objects = named(scope(profile, 'objetos'), 'objeto')
    purchases = grouped(scope(profile, 'compras_objeto'), 'objeto')
    inventory = grouped(scope(profile, 'saldos_comerciales'), 'objeto')
    observed = {str(get(row, 'objeto')) for kind in ('compras_objeto', 'saldos_comerciales')
                for row in profile.get('datos_fuente', {}).get(kind, [])}
    result = {}
    for code in objects.keys() & observed:
        result[code] = commercial_cost(profile, purchases.get(code, []), inventory.get(code, []))
    return result


def compatible_total_period(profile, periods):
    years = {period[:4] for period in periods}
    data = profile.get('datos_fuente', {})
    if len(years) < 2 or not (data.get('compras_objeto') and data.get('saldos_comerciales')):
        return True
    totals = commercial_inputs({**profile, 'periodos_seleccionados': periods})
    return bool(totals) and all(value is not None for value in totals.values())


def commercial_cost(profile, purchases, inventory):
    periods = set()
    for period in selected_periods(profile):
        periods.update(annual_coverage(profile, period) if len(period) == 4 else [period])
    if not periods:
        return None
    months = sorted(periods)
    ordinals = [int(month[:4]) * 12 + int(month[5:]) for month in months]
    if len(months) != ordinals[-1] - ordinals[0] + 1:
        return None
    monthly_purchase = defaultdict(list)
    for row in purchases:
        monthly_purchase[period_key(get(row, 'periodo'))].append(row)
    monthly_inventory = {period_key(get(row, 'periodo')): row for row in inventory}
    if set(monthly_purchase) != periods or set(monthly_inventory) != periods or len(monthly_inventory) != len(inventory):
        return None
    balances = [monthly_inventory[period] for period in months]
    bases = {normalized(get(row, 'base') or '') for row in balances}
    if len(bases) != 1 or any('fisic' in base or 'alternativ' in base for base in bases):
        return None
    opening = [numeric(get(row, 'inicio')) for row in balances]
    closing = [numeric(get(row, 'cierre')) for row in balances]
    bought, refs = sum_field(purchases, 'importe')
    if bought is None or None in (*opening, *closing) or closing[:-1] != opening[1:]:
        return None
    value = opening[0] + bought - closing[-1]
    if value < 0:
        return None
    return value, [balances[0]['inicio'], *refs, balances[-1]['cierre']]
