"""Regresiones de simulación futura, con ambos motores de la aplicación."""
from datetime import date
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
import unittest
from unittest.mock import Mock

import openpyxl

from app import analisis_periodos as ap
from app import future_periods as future
from app.future_forecast import estimate, month_index
from app.future_inputs import closing_objects, future_movements, initial_materials, set_sales
from app.future_report import export
from app.nexobot.app_context import projection_sample
from app.nexobot import classic
from app.nexobot.templates import generate


ROOT = Path(__file__).resolve().parents[1]
MODEL = {
    'name': 'Costeo por centro',
    'nodes': [{'id': ident, 'type': kind, 'name': name, 'unit': unit} for ident, kind, name, unit in (
        ('R', 'EC', 'Recurso', ''), ('C', 'CA', 'Centro', ''), ('A', 'AC', 'Actividad', ''),
        ('O', 'OC', 'Producto', 'pieza'),
    )],
    'edges': [{'source': first, 'target': last, 'method': 'direct', 'unit': ''}
              for first, last in (('R', 'C'), ('C', 'A'), ('A', 'O'))],
}


class ForecastMethodsTest(unittest.TestCase):
    def test_insufficient_data_uses_last_and_trend_has_measured_error(self):
        self.assertEqual(estimate([1, 2, 3, 4], 1, 12).value, 4)
        trend = estimate([10, 20, 30, 40, 50, 60], 2, 12)
        self.assertEqual((trend.value, trend.error), (80, 0))
        seasonal = estimate([10, 100] * 8, 1, 2)
        self.assertEqual((seasonal.method, seasonal.value, seasonal.error), ('Estacional', 10, 0))

    def test_shorter_month_keeps_inventory_movements_in_original_order(self):
        january = month_index(date(2026, 1, 1))
        common = {'item_codigo': 'M', 'unidad': 'kg', 'cantidad': 5}
        rows = [
            dict(common, fecha='2026-01-31', compra_id='S', tipo_movimiento='Consumo'),
            dict(common, fecha='2026-01-30', compra_id='C', tipo_movimiento='Compra', costo_unitario_soles=2),
        ]
        projected = future_movements(rows, {}, january + 1, 1, '2026-02', january)
        self.assertEqual([(r['fecha'], r['compra_id']) for r in projected], [('2026-02-28', 'C'), ('2026-02-28', 'S')])
        self.assertEqual(initial_materials(projected), {'M': (0, 0)})
        with self.assertRaisesRegex(ValueError, 'distintas unidades'):
            initial_materials([rows[0], dict(rows[1], unidad='litro')])

    def test_zero_finished_stock_has_zero_value_even_with_decimal_costs(self):
        data = {'Objetos': [{'id': 'A', 'cantidad_vendida': 11, 'cantidad': 10,
                             'inventario_inicial_cantidad': 1, 'inventario_inicial_valor': '0.1'}]}
        actual = {'objetos': [{'id': 'A', 'Costo total': '0.2'}]}
        self.assertEqual(closing_objects(data, actual), {'A': (0, 0)})

    def test_forecasted_sales_without_a_price_stay_pending(self):
        row = {'ventas': 0}
        set_sales(row, ('O',), lambda _key, amount, _category: amount, 0, 5, 'ventas')
        self.assertIsNone(row['ventas'])

    def test_nexobot_sample_keeps_scenarios_for_each_included_object(self):
        rows = [{'periodo': '2026-01', 'objeto_id': str(index), 'escenario': label}
                for label in future.SCENARIOS for index in range(25)]
        sample = projection_sample(rows, 'compara escenarios')
        self.assertLessEqual(len(sample), 35)
        for row in sample:
            self.assertEqual({r['escenario'] for r in sample if r['objeto_id'] == row['objeto_id']}, set(future.SCENARIOS))


class FutureFrenosaTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = TemporaryDirectory()
        cls.db = Path(cls.tmp.name) / 'historia.sqlite'
        fixtures = sorted((ROOT / 'data/simulacion_2010').glob('*_2010_*.xlsx'))
        _, errors = ap.procesar_varios(fixtures, cls.db)
        if errors:
            raise AssertionError(errors)
        cls.source = next(iter(future.sources(cls.db, None).values()))

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_hybrid_leaves_history_intact_and_consolidates_exact_costs(self):
        original = ap.analizar(self.db, [(2010, 12)])
        r = future.calculate(self.db, None, self.source, 'Híbrida', 2, 2, future.DEFAULTS,
                             assume_cogs=True, top_up=True)
        self.assertEqual(len(r['resultados']), 18)
        self.assertTrue(r['compras_adicionales'])
        self.assertEqual(len(r['fuentes']), 12)
        first = r['resultados'][0]
        self.assertEqual(first['periodo'], '2011-01 a 2011-02')
        months = [x for x in r['detalle_periodos'] if x['objeto_id'] == first['objeto_id']
                  and x['escenario'] == 'Base'][:2]
        self.assertAlmostEqual(first['costo_unitario'], sum(x['costo'] for x in months) / sum(x['cantidad'] for x in months))
        self.assertEqual(ap.analizar(self.db, [(2010, 12)]), original)
        future.save(self.db, r)
        self.assertEqual(future.saved(self.db, None)[0]['id'], r['id'])
        report = self.db.parent / 'resultado.xlsx'
        export(report, r)
        book = openpyxl.load_workbook(report, read_only=True)
        try:
            self.assertEqual(book['Resultados']['G2'].value, first['costo'])
            self.assertGreater(book['Compras adicionales'].max_row, 1)
        finally:
            book.close()

    def test_manual_preserves_margin_pending_and_invalid_kardex_is_blocked(self):
        r = future.calculate(self.db, None, self.source, 'Manual', 1, 1, future.DEFAULTS)
        self.assertTrue(all(row['margen'] is None for row in r['resultados']))
        with self.assertRaisesRegex(ValueError, 'Kardex .*stock insuficiente'):
            future.calculate(self.db, None, self.source, 'Histórica', 2, 1, {})

    def test_distinct_objects_can_share_a_product_code(self):
        with TemporaryDirectory() as tmp:
            master = Path(tmp) / 'dos_objetos.xlsx'
            book = openpyxl.load_workbook(ROOT / 'data/simulacion_2010/frenosa_datos_entrada_abc_2010_12.xlsx')
            try:
                objects = book['Objetos_Costo']
                code_col = [cell.value for cell in objects[1]].index('codigo_producto') + 1
                objects.cell(3, code_col).value = objects.cell(2, code_col).value
                book.save(master)
            finally:
                book.close()
            db = Path(tmp) / 'objetos.sqlite'
            ap.procesar_excel(master, db)
            source = next(iter(future.sources(db, None).values()))
            result = future.calculate(db, None, source, 'Manual', 2, 1, {})
        self.assertEqual({row['objeto_id'] for row in result['resultados']}, {'OT001', 'OT002', 'OT003'})

    def test_initial_screen_opens_and_runs_planner(self):
        from tkinter import ttk
        from app.ui.main_window import CostosABCApp
        from app.ui.nexobot_chat import ChatView
        from app.ui.nexobot_panel import install

        app = CostosABCApp(self.db)
        app.withdraw()
        client = Mock()
        client.usage_text.return_value = 'Consumo de prueba'
        client.ask.return_value = {'respuesta': 'Consulta de simulación recibida.'}
        install(app, client=client, account_root=self.db.parent)
        try:
            buttons = [child for frame in app.home_page.winfo_children() for child in frame.winfo_children()
                       if isinstance(child, ttk.Button) and child['text'] == 'Simular periodos futuros']
            self.assertEqual(len(buttons), 1)
            buttons[0].invoke()
            planner = app.future_planner
            planner.mode.set('Manual')
            planner.count.set('1')
            planner.run_button.invoke()
            deadline = monotonic() + 15
            while planner.result is None and monotonic() < deadline:
                app.update()
                sleep(0.01)
            self.assertIsNotNone(planner.result, planner.status.get())
            self.assertEqual(len(planner.result_tree.get_children()), 9)
            planner.nexobot.invoke()
            chat = next(child for window in app.winfo_children() for child in window.winfo_children()
                        if isinstance(child, ChatView))
            chat.send_button.invoke()
            deadline = monotonic() + 8
            while chat.last_reply != 'Consulta de simulación recibida.' and monotonic() < deadline:
                app.update()
                sleep(0.01)
            self.assertEqual(chat.last_reply, 'Consulta de simulación recibida.')
            context = client.ask.call_args.args[1]
            self.assertNotIn('hoja_costos', context)
            self.assertEqual(len(context['simulacion_futura']['resultados_proyectados']), 9)
            planner.scenario_filter.current(1)
            planner.fill_results()
            planner.nexobot.invoke()
            chat.send_button.invoke()
            deadline = monotonic() + 8
            while client.ask.call_count < 2 and monotonic() < deadline:
                app.update()
                sleep(0.01)
            context = client.ask.call_args.args[1]['simulacion_futura']
            self.assertEqual(context['filtros_resultados'], {'escenario': 'Base'})
            self.assertEqual(len(context['resultados_proyectados']), 3)
        finally:
            app.destroy()


class FutureNexiTest(unittest.TestCase):
    def setUp(self):
        self.tmp = TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.db = self.root / 'nexi.sqlite'

    def add_template(self, period, *, owner='cuenta', cost=100, version=1, monthly_inventory=False, global_unit=False):
        path = self.root / f'{owner}-{period}-{cost}.xlsx'
        data = [('Recursos', 'R', 'importe_reportado', cost), ('Objetos', 'O', 'cantidad', 1 if global_unit else 10),
                ('Objetos', 'O', 'ventas_netas', 180)]
        if monthly_inventory:
            data.extend(('Objetos', 'O', field, value) for field, value in (
                ('cantidad_vendida', 9), ('inventario_inicial_cantidad', 1), ('inventario_inicial_valor', 20),
            ))
        mappings = [dict(tabla=sheet, elemento=ident, campo=field, valor=value, estado='confirmada')
                    for sheet, ident, field, value in data]
        generate(path, {'id': owner, 'empresa': owner}, 'proyecto', version, MODEL,
                 {'moneda': 'PEN', 'periodos': [period]}, mappings)
        if monthly_inventory or global_unit:
            book = openpyxl.load_workbook(path)
            if monthly_inventory:
                sheet = book.create_sheet('Compras')
                sheet.append(['compra_id','periodo_id','fecha','item_codigo','unidad','tipo_movimiento',
                              'cantidad','costo_unitario_soles'])
                sheet.append(['M1', period, period + '-01', 'INS', 'kg', 'Compra', 3, 12])
            if global_unit:
                sheet = book['Supuestos ABC']
                fields = {'Tabla': 'Objetos', 'Elemento': 'O', 'Campo': 'cantidad',
                          'Valor aprobado': 1, 'Criterio': 'Unidad de análisis global'}
                sheet.append([fields.get(cell.value) for cell in sheet[1]])
            book.save(path)
            book.close()
        return classic.import_template(path, self.db, owner)[0]

    def test_annual_isolation_and_latest_revision(self):
        self.add_template('2024', cost=90)
        self.add_template('2025', cost=110)
        latest = self.add_template('2025', cost=120)
        self.add_template('2025', owner='otra cuenta', cost=900)
        source = next(iter(future.sources(self.db, 'cuenta').values()))
        self.assertEqual(source.periods, ['Anual'])
        self.assertEqual(source.records[-1]['id'], latest)
        self.assertEqual(len(source.records), 2)
        with self.assertRaisesRegex(ValueError, 'compatibles'):
            future.calculate(self.db, 'cuenta', source, 'Manual', 1, 1, {})
        with self.assertRaisesRegex(ValueError, 'cambiaron'):
            future.calculate(self.db, 'otra cuenta', source, 'Manual', 12, 1, {})
        result = future.calculate(self.db, 'cuenta', source, 'Histórica', 12, 1, {})
        row, = result['resultados']
        self.assertEqual((row['periodo'], row['costo'], row['margen']), ('2026', 120, None))
        saved = future.save(self.db, result)
        saved.with_name('incompleta.json').write_text(json.dumps({'schema': 1, 'alcance': result['alcance']}),
                                                     encoding='utf-8')
        self.assertEqual(future.saved(self.db, 'otra cuenta'), [])
        self.assertEqual(future.saved(self.db.with_name('otra.sqlite'), 'cuenta'), [])
        self.assertEqual([row['id'] for row in future.saved(self.db, 'cuenta')], [result['id']])

    def test_global_units_from_earlier_imports_are_not_used_as_physical_units(self):
        for month in range(1, 5):
            self.add_template(f'2026-{month:02d}', global_unit=True)
        self.add_template('2026-05')
        source = next(iter(future.sources(self.db, 'cuenta').values()))
        result = future.calculate(self.db, 'cuenta', source, 'Histórica', 1, 1, {})
        production, = [row for row in result['detalle_proyeccion'] if row['entrada'] == 'Objetos · O · cantidad']
        self.assertEqual((production['datos'], production['base_proyectada']), (1, 10))

    def test_finished_inventory_is_carried_forward_with_model_engine(self):
        ident = self.add_template('2025-12', monthly_inventory=True)
        source = next(iter(future.sources(self.db, 'cuenta').values()))
        result = future.calculate(self.db, 'cuenta', source, 'Manual', 1, 2,
                                  {'Favorable': (0, -10, 0)}, per_input={'Favorable': {
                                      'Recursos · R · importe_reportado': 20,
                                  }})
        base = [row for row in result['resultados'] if row['escenario'] == 'Base']
        self.assertAlmostEqual(base[0]['costo_ventas'], 9 * ((120 - 9 * 120 / 11) + 100) / 12)
        self.assertLess(base[1]['costo_ventas'], base[0]['costo_ventas'])
        self.assertEqual(result['resultados'][2]['costo'], 120)
        self.assertEqual(classic.calculate_import(self.db, ident, 'cuenta')['periodo'], '2025-12')
