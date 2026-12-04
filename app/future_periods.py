"""Simulaciones futuras por empresa y versión con los motores ABC de la aplicación."""
from collections import Counter
from copy import deepcopy
from dataclasses import dataclass
from datetime import date, datetime
from hashlib import sha256
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4

from . import analisis_periodos as ap
from . import future_inputs as inputs
from .future_forecast import consolidate, estimate, factor, month_index, month_label, period_label
from .nexobot import classic
from .nexobot.storage import connection


MODES = ('Manual', 'Histórica', 'Híbrida')
PERIODS = {**ap.TIPOS_ANALISIS}
CATEGORIES = ('volumen', 'recursos', 'precio')
SCENARIOS = ('Base', 'Favorable', 'Adverso')
DEFAULTS = {'Favorable': (5, -5, 2), 'Adverso': (-5, 5, -2)}
MAX_MONTHS = 60


@dataclass(frozen=True)
class Source:
    key: tuple
    label: str
    months: int
    records: tuple
    omitted: int

    @property
    def start(self):
        return self.records[-1]['inicio'] + self.months

    @property
    def periods(self):
        names = [name for name, span in PERIODS.items() if span % self.months == 0]
        if self.months not in PERIODS.values():
            names.insert(0, f'Cada {self.months} meses')
        return names

    def guidance(self):
        n = len(self.records)
        period = self.records[-1]['periodo']
        text = f'Base {period}. {n} periodo(s) consecutivos de {self.months} mes(es) en la serie.'
        if self.omitted:
            text += f' Se excluyeron {self.omitted} importación(es) por cobertura, revisión o interrupciones en la serie.'
        if n < 5:
            text += ' Con menos de cinco periodos comparables se usa el último dato. Completa periodos consecutivos con la misma moneda, objetos y versión del modelo para evaluar otros métodos.'
        else:
            text += ' La aplicación compara métodos con periodos ya observados. Más datos comparables pueden mejorar la proyección. Revisa el error y contrasta los supuestos.'
        if self.months > 1:
            text += ' La frecuencia de origen se conserva. Para simular meses individuales, importa entradas mensuales.'
        return text


def sources(db, account):
    """Elige una revisión por cobertura y una serie contigua por proyecto y versión."""
    groups = {}
    if Path(db).is_file():
        legacy = [dict(row, inicio=(row['anio'] - 1) * 12 + row['mes'] - 1, span=1)
                  for row in ap.periodos_procesados(db)]
        if legacy:
            groups[('classic',)] = legacy
    for item in classic.imports(db, account):
        cover = item['cobertura']
        start, end = (month_index(date.fromisoformat(cover[field])) for field in ('fecha_inicio', 'fecha_fin'))
        signature = sha256(json.dumps(item['modelo'], sort_keys=True).encode()).hexdigest()
        key = ('nexi', item['cuenta'], item['proyecto'], item['version'], cover['moneda'], signature)
        groups.setdefault(key, []).append(dict(item, inicio=start, span=end - start + 1,
                                               periodo=cover['periodo'], valido=not cover['cobertura_discontinua']))
    available = {}
    for key, rows in groups.items():
        newest = max(row['inicio'] + row['span'] for row in rows)
        widths = sorted({row['span'] for row in rows if row.get('valido', True) and row['span'] <= MAX_MONTHS})
        for width in widths:
            by_end = {}
            # Classic.imports devuelve primero la revisión más reciente.
            for row in rows:
                if row['span'] == width and row.get('valido', True):
                    by_end.setdefault(row['inicio'] + row['span'], row)
            contiguous = []
            cursor = newest
            while cursor in by_end:
                contiguous.append(by_end[cursor])
                cursor -= width
            if not contiguous:
                continue
            base = contiguous[0]
            label = ('Modelo 1 · Excel maestros' if key[0] == 'classic' else
                     f'{base["empresa"]} · {base["modelo"]["name"]} · {base["proyecto"][:8]} v{base["version"]} · {key[4]}')
            label += f' · {base["periodo"]} ({width} mes(es))'
            scope = (*key, width)
            if label in available:
                label += f' · {key[-1][:8]}'
            available[label] = Source(scope, label, width, tuple(reversed(contiguous)), len(rows) - len(contiguous))
    return available


def open_sources(db, source, account, *, latest_only=False):
    records = source.records[-1:] if latest_only else source.records
    if source.key[0] == 'classic':
        tables = []
        with connection(db) as conn:
            conn.execute('BEGIN')
            for record in records:
                rows = conn.execute(
                    'SELECT d.tabla,d.filas_json FROM mp_datos d JOIN mp_periodos p USING (anio,mes) '
                    'WHERE p.anio=? AND p.mes=? AND p.procesado_en=? AND p.archivo=? AND p.periodo_id=?',
                    tuple(record[key] for key in ('anio', 'mes', 'procesado_en', 'archivo', 'periodo_id')),
                )
                table = {row['tabla']: json.loads(row['filas_json']) for row in rows}
                if not table.get('objetos_costo') or not table.get('periodo'):
                    raise ValueError('Una base mensual cambió o ya no está disponible. Actualice los datos de origen.')
                tables.append(table)
        return tables, None, [set() for _ in tables]
    query = 'SELECT plantilla, modelo, hash FROM nexi_importaciones WHERE id=? AND cuenta=? AND proyecto=? AND version=?'
    revisions = []
    with connection(db) as conn:
        conn.execute('BEGIN')
        for record in records:
            row = conn.execute(query, (record['id'], account or source.key[1], source.key[2], source.key[3])).fetchone()
            if row is None or record['modelo'] != json.loads(row['modelo']):
                raise ValueError('Una plantilla del proyecto cambió. Vuelva a elegir el origen.')
            revisions.append({**record, **dict(row), 'definition': record['modelo']})
    tables, global_units = zip(*(inputs.load_nexi(record) for record in revisions))
    return tables, revisions[-1], global_units


def collect(transform, table):
    values = {}

    def save(key, value, _category, *, history=True):
        if history:
            values[key] = inputs.numeric(value)
        return inputs.numeric(value)

    transform(deepcopy(table), save)
    return values


def input_label(key):
    return ' · '.join(str(part) for part in key if part is not None)


def adjustable_inputs(db, source, account):
    tables, nexi, global_units = open_sources(db, source, account, latest_only=True)
    transform = inputs.classic_inputs if nexi is None else lambda data, change: inputs.nexi_inputs(data, change, global_units[-1])
    return {input_label(key): value for key, value in collect(transform, tables[-1]).items()}


def calculate(db, account, source, mode, group, count, changes, *, assume_cogs=False, top_up=False,
              name='Simulación futura', per_input=None, progress=lambda *_: None):
    if mode not in MODES or type(count) is not int or type(group) is not int:
        raise ValueError('Elija el método, la frecuencia y el número de periodos.')
    if count < 1 or group < source.months or group % source.months or group * count > MAX_MONTHS:
        raise ValueError(f'Use un máximo de {MAX_MONTHS} meses completos, en grupos compatibles con la base.')
    end = source.start + group * count - 1
    if end >= 9999 * 12:
        raise ValueError('La simulación supera el último año que admite el calendario.')
    fresh = next((s for s in sources(db, account).values() if s.key == source.key), None)
    if fresh is None or fresh.records != source.records:
        raise ValueError('Los periodos importados cambiaron. Actualice la selección antes de simular.')
    if mode == 'Histórica':
        changes = {}
        per_input = {}
    per_input = per_input or {}
    factors = {'Base': {}}
    for label, entries in changes.items():
        if label not in SCENARIOS[1:] or len(entries) != len(CATEGORIES):
            raise ValueError('Indique las tres variaciones de cada escenario.')
        factors[label] = dict(zip(CATEGORIES, map(factor, entries)))
    tables, nexi, global_units = open_sources(db, source, account, latest_only=mode == 'Manual')
    base = tables[-1]
    materials = inputs.initial_materials(base.get('Compras' if nexi else 'compras', []))
    initial_finished = {}
    currency = 'PEN'
    if nexi:
        currency = nexi['cobertura']['moneda']
        initial_finished = inputs.closing_objects(base, classic.calculate_workbook(nexi['plantilla'], nexi))
        # El resultado inicial de productos se obtiene con los saldos reportados,
        # mientras que cada escenario arranca con los cierres de esa cobertura.
        transform = lambda data, change: inputs.nexi_inputs(data, change, global_units[-1])
        histories = [collect(lambda data, change: inputs.nexi_inputs(data, change, units), table)
                     for table, units in zip(tables, global_units)]
    else:
        transform = inputs.classic_inputs
        histories = [collect(transform, table) for table in tables]
    known = {input_label(key) for key in histories[-1]}
    overrides = {}
    for scenario, changes_by_input in per_input.items():
        if scenario not in factors or set(changes_by_input) - known:
            raise ValueError('Los ajustes por entrada deben pertenecer a un escenario y al periodo base.')
        overrides[scenario] = {key: factor(value) for key, value in changes_by_input.items()}
    season = 12 // source.months if 12 % source.months == 0 and source.months < 12 else None
    estimates = {}
    detail = []
    monthly = []
    extra_purchases = []
    steps = group * count // source.months
    with TemporaryDirectory(prefix='nexocost_futuro_') as scratch:
        for scenario, adjustments in factors.items():
            carry, finished = materials, initial_finished
            for index in range(steps):
                start = source.start + index * source.months
                period = period_label(start, source.months)
                progress(scenario, period)

                def change(key, original, category, *, history=True):
                    cache_key = (index, key)
                    label = input_label(key)
                    if history and cache_key not in estimates:
                        values = []
                        for snapshot in reversed(histories):
                            if snapshot.get(key) is None:
                                break
                            values.append(snapshot[key])
                        stats = estimate(list(reversed(values)) or [inputs.numeric(original)],
                                         index + 1, season, manual=mode == 'Manual')
                        estimates[cache_key] = stats
                        detail.append({
                            'periodo': period, 'entrada': label,
                            'categoria': category, 'metodo': stats.method, 'datos': stats.samples,
                            'error_absoluto': stats.error, 'horizonte_validado': stats.validation_horizon,
                            'base_proyectada': stats.value,
                        })
                    target = estimates[cache_key].value if history else inputs.numeric(original)
                    multiplier = overrides.get(scenario, {}).get(label, adjustments.get(category, 1.0))
                    return inputs.numeric(target * multiplier)

                data = deepcopy(base)
                additions = []
                try:
                    transform(data, change)
                    if nexi:
                        rows, carry, finished = inputs.recalc_nexi(data, nexi, start, source.months, carry, finished,
                                                                  top_up, additions)
                    else:
                        rows, carry, finished = inputs.recalc_classic(data, source.records[-1]['inicio'], start,
                                                                     scratch, carry, assume_cogs, top_up, additions)
                except (ArithmeticError, TypeError, ValueError) as exc:
                    raise ValueError(f'{scenario} · {period}. {exc}') from exc
                monthly.extend(dict(row, inicio=start, periodo=period, escenario=scenario, moneda=currency)
                               for row in rows)
                extra_purchases.extend(dict(item, periodo=period, escenario=scenario) for item in additions)
    rows = consolidate(monthly, source.start, group)
    methods = dict(Counter(row['metodo'] for row in detail))
    base_index = {(r['periodo'], r['objeto_id']): r for r in rows if r['escenario'] == 'Base'}
    for row in rows:
        ref = base_index[row['periodo'], row['objeto_id']]
        row['diferencia_costo'] = row['costo'] - ref['costo']
        row['diferencia_margen'] = (None if row['margen'] is None or ref['margen'] is None
                                    else row['margen'] - ref['margen'])
    return {'schema': 1, 'id': uuid4().hex, 'nombre': name.strip() or 'Simulación futura', 'cuenta': account,
            'creado': datetime.now().isoformat(timespec='seconds'), 'alcance': list(source.key),
            'origen': source.label, 'metodo': mode, 'frecuencia_meses': group,
            'periodos': count, 'moneda': currency, 'supuestos': changes, 'ajustes_por_entrada': per_input,
            'costo_ventas_modelo1': assume_cogs, 'completar_compras': top_up, 'compras_adicionales': extra_purchases,
            'fuentes': [{key: r.get(key) for key in ('id', 'periodo', 'archivo', 'procesado_en')}
                        for r in source.records], 'guia': source.guidance(), 'metodos': methods,
            'resultados': rows, 'detalle_periodos': monthly, 'detalle_proyeccion': detail}


def scenario_dir(db):
    return Path(db).parent / 'simulaciones_futuras'


def save(db, result):
    database = Path(db).name.casefold()
    scope = sha256(json.dumps([database, result.get('cuenta'), result['alcance']]).encode()).hexdigest()[:24]
    folder = scenario_dir(db) / scope
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f'{result["id"]}.json'
    temp = path.with_suffix('.tmp')
    try:
        temp.write_text(json.dumps({**result, 'base_archivo': database}, ensure_ascii=False, allow_nan=False),
                        encoding='utf-8')
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)
    return path


def saved(db, account):
    database = Path(db)
    folder = scenario_dir(database)
    if not folder.is_dir():
        return []
    # Las primeras simulaciones se guardaban en la carpeta común, sin nombre de base.
    unambiguous = not any(path.is_file() and path.name.casefold() != database.name.casefold()
                          and path.suffix.lower() in ('.db', '.sqlite', '.sqlite3') for path in database.parent.iterdir())
    records = []
    for path in folder.glob('*/*.json'):
        try:
            info = json.loads(path.read_text(encoding='utf-8'))
            scope = info['alcance']
            owner_ok = scope[0] == 'classic' or account is None or scope[1] == account
            if 'base_archivo' in info:
                owner_ok = owner_ok and info['cuenta'] == account
                base_ok = info['base_archivo'] == database.name.casefold()
            else:
                base_ok = unambiguous
            if (info['schema'] == 1 and owner_ok and base_ok
                    and all(isinstance(info.get(key), str) for key in ('id', 'creado', 'nombre', 'metodo', 'origen', 'moneda'))
                    and isinstance(info.get('resultados'), list) and info['resultados']):
                records.append(info)
        except (ValueError, OSError, KeyError, IndexError, TypeError, AttributeError):
            continue
    return sorted(records, key=lambda info: info['creado'], reverse=True)


def chat_context(result, guidance=None, source=None):
    if not result:
        return {'diagnostico': guidance,
                'origen': source.label if source else None,
                'periodos_comparables': [r['periodo'] for r in source.records] if source else [],
                'ajustes_disponibles': ('Volumen, costo de recursos y precio de venta, con ajustes por entrada '
                                        'incluidos los inductores por cantidad cuando existan.'),
                'interpretacion': ('Recomienda entradas para completar y supuestos que la persona pueda revisar '
                                   'y editar antes de pulsar Calcular. Distingue sugerencias de datos confirmados.')}
    return {
        'nombre': result['nombre'], 'origen': result['origen'], 'diagnostico': result['guia'],
        'metodo': result['metodo'], 'supuestos': result['supuestos'],
        'ajustes_por_entrada': result['ajustes_por_entrada'], 'moneda': result['moneda'],
        'resultados_proyectados': result['resultados'], 'metodos_por_entrada': result['metodos'],
        'compras_adicionales': result['compras_adicionales'],
        'interpretacion': ('Usa estas filas para las preguntas sobre esta simulación futura. '
                           'Comenta los supuestos y propone ajustes concretos para que la persona los revise en la pantalla. '
                           'Los valores ausentes están pendientes. No presentes estas cifras como ventas o costos reales.'),
    }
