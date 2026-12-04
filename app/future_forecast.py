"""Proyección local de entradas no negativas y calendario de escenarios ABC."""
from dataclasses import dataclass
from math import isfinite
from statistics import mean


@dataclass(frozen=True)
class Estimate:
    value: float
    method: str
    samples: int
    error: float | None = None
    validation_horizon: int | None = None


def estimate(values, step, season, *, manual=False):
    """Escoge por error absoluto fuera de muestra en los mismos cortes para cada método."""
    n = len(values)

    def average(x, _):
        return mean(x[-3:])

    def trend(x, distance):
        middle = (len(x) - 1) / 2
        level = mean(x)
        slope = sum((i - middle) * (v - level) for i, v in enumerate(x))
        slope /= sum((i - middle) ** 2 for i in range(len(x)))
        return level + slope * (len(x) - 1 + distance - middle)

    methods = {'Último dato': lambda x, _: x[-1]}
    warmup = 3
    if manual or n < warmup + 2:
        return Estimate(values[-1], 'Último dato', n)
    methods['Promedio de 3 periodos'] = average
    methods['Tendencia de 3 periodos'] = lambda x, h: trend(x[-3:], h)
    if season and n >= max(warmup, season) + 2:
        warmup = max(warmup, season)
        methods['Estacional'] = lambda x, h: x[-season + (h - 1) % season]
    horizon = min(step, n - warmup - 1)

    def score(method):
        return mean(abs(values[i + horizon - 1] - max(0.0, method(values[:i], horizon)))
                    for i in range(max(warmup, n - horizon - 4), n - horizon + 1))

    errors = {name: score(method) for name, method in methods.items()}
    name = min(errors, key=errors.get)
    return Estimate(max(0.0, methods[name](values, step)), name, n, errors[name], horizon)


def month_index(value):
    return (value.year - 1) * 12 + value.month - 1


def month_label(index):
    year, month = divmod(index, 12)
    return f'{year + 1:04d}-{month + 1:02d}'


def period_label(start, months):
    if months == 1:
        return month_label(start)
    if months == 12 and start % 12 == 0:
        return month_label(start)[:4]
    return f'{month_label(start)} a {month_label(start + months - 1)}'


def factor(value):
    number = float(str(value).strip().replace(',', '.'))
    if not isfinite(number) or number <= -100:
        raise ValueError('Cada variación debe ser finita y mayor que −100 %.')
    return 1.0 + number / 100.0


def consolidate(rows, start, group):
    """Agrupa importes y cantidades; si un dato falta, el total correspondiente queda pendiente."""
    bands = {}
    for row in rows:
        block = (row['inicio'] - start) // group
        bands.setdefault((block, row['escenario'], row['objeto_id']), []).append(row)
    output = []
    totals = ('cantidad', 'costo', 'ventas', 'costo_ventas')
    for (block, _, _), entries in bands.items():
        first = entries[0]
        row = {key: first[key] for key in ('escenario', 'objeto_id', 'objeto', 'unidad', 'moneda')}
        row['periodo'] = period_label(start + block * group, group)
        for key in totals:
            values = [item[key] for item in entries]
            row[key] = sum(values) if all(value is not None for value in values) else None
        row['costo_unitario'] = row['costo'] / row['cantidad'] if row['cantidad'] else None
        sales, cogs = row['ventas'], row['costo_ventas']
        row['margen'] = sales - cogs if sales is not None and cogs is not None else None
        row['margen_pct'] = row['margen'] / sales if sales and row['margen'] is not None else None
        output.append(row)
    return output
