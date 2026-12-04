"""Regresiones de funciones clásicas recuperadas en el flujo Nexi."""
import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import openpyxl
from app.nexobot import classic
from app.nexobot.templates import generate


MODEL={'name':'ABC','nodes':[{'id':'R','name':'Energía','type':'EC'},
       {'id':'A','name':'Fabricar','type':'AC'},{'id':'O','name':'Producto','type':'OC'}],
       'edges':[{'source':'R','target':'A','method':'direct','unit':''},
                {'source':'A','target':'O','method':'direct','unit':''}]}


def fixture(folder):
    path=folder/'source.xlsx'
    generate(path,{'id':'account','empresa':'Empresa'},'project',1,MODEL,{'periodos':['2026-12'],'moneda':'PEN'})
    wb=openpyxl.load_workbook(path);wb['Recursos']['C2']=120;wb['Objetos']['C2']=2;wb.save(path);wb.close()
    return path


class RecoveredFunctionsTest(unittest.TestCase):
    def test_simulation_uses_excel_row_and_keeps_last_valid_result(self):
        from app.nexobot.storage import connection

        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, db = fixture(root), root / 'test.sqlite'
            book = openpyxl.load_workbook(source)
            try:
                purchases = book.create_sheet('Compras')
                purchases.append(['compra_id', 'periodo_id', 'fecha', 'item_codigo', 'unidad',
                                  'tipo_movimiento', 'cantidad', 'costo_unitario_soles'])
                purchases.append(['M1', '2026-12', '2026-12-01', 'MAT', 'kg', 'Compra', 3, 10])
                purchases.append([])
                purchases.append(['M2', '2026-12', '2026-12-02', 'MAT', 'kg', 'Consumo', 2, None])
                book.save(source)
            finally:
                book.close()
            ident = classic.import_template(source, db, 'account')[0]
            original = classic.calculate_import(db, ident, 'account')
            classic.edit_input(db, ident, 'Compras', 1, 'cantidad', 4, 'account')
            self.assertEqual(classic.simulation_changes(db, ident)[0]['Fila'], 4)
            self.assertEqual(classic.input_rows(db, ident, 'Periodo')[0]['periodo_id'], '2026-12')
            with self.assertRaisesRegex(ValueError, 'stock insuficiente'):
                classic.calculate_import(db, ident, 'account')
            with connection(db) as conn:
                self.assertEqual(json.loads(conn.execute('SELECT resultado FROM nexi_calculos').fetchone()[0]), original)
            self.assertEqual(classic.calculate_import(db, ident, 'account', restore=True), original)
            self.assertEqual(classic.input_rows(db, ident, 'Compras')[1]['cantidad'], 2)

    def test_legacy_chat_costs_work_without_configurable_object_ids(self):
        from app.nexobot.local_answers import answer

        result = {'objetos': [{'Objeto': 'Forro', 'Costo total': 120, 'Cantidad': 2, 'Costo unitario': 60}]}
        self.assertIn('Forro: costo total 120', answer('¿Cuáles son los costos totales?', result))
    def test_simulate_restore_export_and_isolate(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp);source=fixture(root);original=source.read_bytes();db=root/'test.sqlite'
            ident=classic.import_template(source,db,'account')[0]
            baseline=classic.calculate_import(db,ident,'account')
            with self.assertRaises(ValueError):classic.edit_input(db,ident,'Recursos',0,'importe_reportado',240,'other')
            with self.assertRaises(ValueError):classic.edit_input(db,ident,'Recursos',0,'id',240,'account')
            classic.edit_input(db,ident,'Recursos',0,'importe_reportado',240,'account')
            self.assertEqual(classic.input_rows(db,ident,'Recursos')[0]['importe_reportado'],240)
            result=classic.calculate_import(db,ident,'account')
            self.assertEqual(float(result['objetos'][0]['Costo total']),240)
            self.assertEqual(float(result['objetos'][0]['Costo unitario']),120)
            self.assertEqual(source.read_bytes(),original)
            export=root/'simulated.xlsx';classic.export_inputs(db,ident,export,'account')
            self.assertEqual(classic.read(export,'account')[0].sheets['Recursos'][0]['importe_reportado'],240)
            classic.restore_inputs(db,ident,'account')
            self.assertEqual(classic.calculate_import(db,ident,'account'),baseline)
            self.assertEqual(classic.simulation_changes(db,ident),[])

    def test_classic_ui_details_simulation_and_proposals(self):
        from app.ui.main_window import CostosABCApp
        from app.ui.flujo_nexi import NEXI_TYPE
        with TemporaryDirectory() as tmp:
            root=Path(tmp);source=fixture(root);db=root/'test.sqlite'
            ident=classic.import_template(source,db,'account')[0]
            app=CostosABCApp(db);app.withdraw();app.nexi_account='account'
            try:
                self.assertFalse(app.nexi_imports)
                app.activar_importaciones(plantillas=[ident])
                app.tipo_analisis_var.set(NEXI_TYPE);app.actualizar_opciones_periodo()
                app.periodo_analisis_var.set(next(iter(app.nexi_options)));app.seleccionar_analisis()
                with patch('app.ui.flujo_nexi.messagebox.showinfo'):app.execute_calculation()
                self.assertIsNotNone(app.nexi_result)
                self.assertTrue(all(str(b.cget('state'))=='normal' for b in app.modelo_tab.botones.values()))
                self.assertIn('Propuestas',app.navegacion.cget('values'))
                details=next(iter(app.tree_row_data['proceso1'].values()))
                self.assertIn('Formula',details)
                self.assertTrue(any('120' in line for line in app.build_calculation_detail_lines('proceso1',details)))
                row=next(iter(app.tree_row_data['datos'].values()))
                self.assertTrue(app.celda_editable('datos',row,'importe_reportado'))
                app.aplicar_cambio('datos',row,'importe_reportado',240)
                self.assertTrue(app.nexi_dirty)
                with patch('app.ui.flujo_nexi.messagebox.showinfo'):app.ejecutar_nuevos_calculos()
                self.assertEqual(float(app.nexi_result['objetos'][0]['Costo total']),240)
                app.generate_improvement_proposal()
                self.assertIn('240',app.proposal_text.get('1.0','end'))
                from app.ui.nexobot_panel import active_context
                from app.nexobot.app_context import enrich,select_rows
                context=enrich(active_context(app),app,'Qué cambio hicimos y qué propone el informe')
                self.assertIn('240',context['propuesta_editada'])
                self.assertEqual(context['cambios_simulacion'][0]['Nuevo'],'240')
                self.assertIn('Simulación',context['ayuda_aplicacion'])
                self.assertFalse(context['hay_cambios_sin_recalcular'])
                self.assertIn({'Objeto':'Producto especial 99'},select_rows([{'Objeto':f'Producto especial {i}'} for i in range(100)],'especial 99'))
                output = root / 'destino'
                output.mkdir()
                with (patch('app.ui.report_output.filedialog.askdirectory', return_value=str(output)),
                      patch('app.ui.report_output.messagebox.showinfo'),
                      patch('app.ui.report_output.messagebox.showerror', side_effect=AssertionError)):
                    app.run_tests()
                    app.generate_reports()
                    app.generate_documents()
                    app.generate_dashboard_png()
                self.assertIn('CONFORME', (output / 'Informe_pruebas.txt').read_text(encoding='utf-8'))
                self.assertEqual({path.name for path in output.iterdir()}, {
                    'Informe_pruebas.txt', 'Costeo_ABC.xlsx', 'Entradas_simulacion.xlsx',
                    'Costeo_ABC.docx', 'Costeo_ABC.png',
                })
                with patch('app.ui.nexi_functions.messagebox.askyesno',return_value=True),patch('app.ui.flujo_nexi.messagebox.showinfo'):app.restablecer_valores()
                self.assertEqual(float(app.nexi_result['objetos'][0]['Costo total']),120)
            finally:app.destroy()
