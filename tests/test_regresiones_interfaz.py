"""Ejercita los controles reales de Tk y la persistencia de simulaciones en bases temporales."""
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
import tkinter as tk
from tkinter import ttk

from app import analisis_periodos as ap
from app.database import db_session
from app.ui.main_window import CostosABCApp, TABLE_LABELS

ROOT=Path(__file__).resolve().parent.parent


class TestRegresionesInterfaz(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp=tempfile.TemporaryDirectory(prefix='abc_ui_')
        cls.app=CostosABCApp(Path(cls.tmp.name)/'sesion.sqlite')
        cls.app.withdraw()
        cls.errores=[]
        cls.app.report_callback_exception=lambda *error:cls.errores.append(error)
        for mes in (1,2):
            ap.procesar_excel(ROOT/'data/simulacion_2010'/f'frenosa_datos_entrada_abc_2010_{mes:02d}.xlsx',cls.app.db_path)
        cls.app.activar_importaciones(meses=[(2010, 1), (2010, 2)])

    @classmethod
    def tearDownClass(cls):
        cls.app.destroy()
        cls.tmp.cleanup()

    def setUp(self):
        a=self.app
        ap.borrar_ajustes(a.db_path)
        a.analisis={'tipo':'Mensual','titulo':'Enero 2010','meses':[(2010,1)]}
        a.fijar_mes_visible((2010,1))
        a.ejecutar_analisis()
        a.update()
        self.errores.clear()

    def tearDown(self):
        self.app.update()
        self.assertEqual(self.errores,[])

    def datos(self,nombre):
        self.app.table_var.set(nombre)
        self.app.on_imported_table_selected()
        return list(self.app.tree_row_data['datos'].values())

    def resultado(self):
        with db_session(self.app.db_path) as c:
            return [dict(r) for r in c.execute('SELECT * FROM hoja_costos_ot ORDER BY ot_id')]

    def test_report_destination_cancellation_and_no_overwrite(self):
        from openpyxl import load_workbook

        app = self.app
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory)
            with patch('app.ui.report_output.filedialog.askdirectory', return_value='') as cancel:
                app.generate_reports()
                cancel.assert_called_once()
            self.assertEqual(list(output.iterdir()), [])
            with (patch('app.ui.report_output.filedialog.askdirectory', return_value=directory) as picker,
                  patch('app.ui.report_output.messagebox.showinfo'),
                  patch('app.ui.report_output.messagebox.showerror', side_effect=AssertionError)):
                app.generate_reports()
                app.generate_kardex()
                app.generate_dashboard_png()
                app.generate_documents()
            self.assertEqual(picker.call_count, 4)
            self.assertTrue((output / 'Reporte_Kardex_Promedio (2).xlsx').is_file())
            self.assertTrue((output / 'Dashboard_Costos_ABC.png').is_file())
            self.assertTrue((output / 'Manual_usuario.docx').is_file())
            file = output / 'Reporte_Hoja_Costos_OT.xlsx'
            book = load_workbook(file, read_only=True)
            try:
                self.assertIn('hoja_matriz', book.sheetnames)
            finally:
                book.close()
            self.assertIn(str(file), [row['ruta'] for row in app.tree_row_data['salidas'].values()])

    def test_cannot_export_calculation_with_pending_adjustments(self):
        self.app.cambios_pendientes = 1
        with (patch('app.ui.report_output.messagebox.showwarning') as warning,
              patch('app.ui.report_output.filedialog.askdirectory') as picker):
            self.app.generate_reports()
            warning.assert_called_once()
            picker.assert_not_called()

    def test_comparison_does_not_calculate_pending_changes_in_another_month(self):
        from app.kardex_compras import CONSUMO, tipo_movimiento

        app = self.app
        rows = ap.datos_mes(app.db_path, 2010, 2)['compras']
        index, row = next((i, row) for i, row in enumerate(rows)
                          if tipo_movimiento(row['tipo_movimiento']) == CONSUMO)
        ap.registrar_ajuste(app.db_path, 2010, 2, 'dato', 'compras', 'cantidad', row['cantidad'], 1e9, fila=index)
        with self.assertRaisesRegex(ValueError, 'stock insuficiente'):
            ap.calcular_mes(app.db_path, 2010, 2)
        app.ejecutar_analisis()
        self.assertTrue(app.calculo_ejecutado)
        self.assertEqual(app.analisis_payload['meses_con_datos'], [(2010, 1)])
        self.assertEqual(app.evolucion_tab.comparativo[0]['meses_con_datos'], '2/3')

    def test_todas_las_tablas_y_ventas_identificadas(self):
        for nombre in TABLE_LABELS:
            self.datos(nombre)
            self.assertNotIn('No se pudo cargar',self.app.status_text.get(),nombre)
        ventas=self.datos('Ventas')
        self.assertEqual(len(ventas),3)
        for r in ventas:
            self.assertTrue(r['Objeto de costo'].startswith('FORRO'))
            self.assertGreater(r['valor_venta_unitario_soles'],0)
            self.assertTrue(self.app.celda_editable('datos',r,'valor_venta_unitario_soles'))

    def test_inductores_nombres_totales_y_detalles(self):
        a=self.app
        a.table_var.set('Inductores CI -> AC')
        # Usar el nombre publico real del selector para no depender de su etiqueta.
        from app.costing_views import datos_publicos
        with db_session(a.db_path) as conn:
            inductores=datos_publicos(conn,'inductores_unificados')
            recursos={r['nombre_recurso'] for r in conn.execute('SELECT nombre_recurso FROM "costo_otros_recursos(CI)"')}
        self.assertTrue(recursos <= {r['Elemento'] for r in inductores})
        self.assertFalse(any(r['Elemento'].startswith('REC') for r in inductores))
        a.populate_tree('datos',inductores)
        for key,tree in a.trees.items():
            if a.tree_row_data.get(key):
                self.assertIn('ver_detalles',tree['columns'],key)
        tree=a.trees['datos'];item=tree.get_children()[0]
        column=list(tree['columns']).index('ver_detalles')+1
        with patch.object(tree,'identify',return_value='cell'), patch.object(tree,'identify_column',return_value=f'#{column}'), patch.object(tree,'identify_row',return_value=item), patch.object(a,'show_record_detail') as abrir:
            a.open_record_detail_from_event('datos',SimpleNamespace(x=1,y=1))
            abrir.assert_called_once_with('datos',inductores[0])
        antes=set(a.winfo_children())
        a.show_record_detail('datos',inductores[0])
        ventana=next(w for w in a.winfo_children() if w not in antes)
        def textos(w):
            return ([w.get('1.0',tk.END)] if isinstance(w,tk.Text) else []) + [t for c in w.winfo_children() for t in textos(c)]
        self.assertIn(inductores[0]['Elemento'],' '.join(textos(ventana)))
        ventana.destroy()
        resultados=self.resultado()
        totales=list(a.tree_row_data['p2_totales'].values())
        self.assertEqual(len(totales),2)
        for r in resultados:
            self.assertAlmostEqual(totales[0][r['codigo_ot']],r['mod_ot']+r['otros_recursos_ot']+r['costo_soporte_ot'])
            self.assertAlmostEqual(totales[1][r['codigo_ot']],r['otros_recursos_ot']+r['costo_soporte_ot'])

    def test_selector_ofrece_solo_modelo_1(self):
        self.app.refresh_model_statuses()
        self.assertEqual([m.code for m in self.app.model_statuses], ['MODELO_1'])
        self.assertEqual(len(self.app.model_combo['values']), 1)
        self.assertEqual(self.app.selected_model().code, 'MODELO_1')

    def test_navegacion_pestanas_selector_y_regreso(self):
        a=self.app
        a.show_modules_screen()
        for tab,titulo in a.module_tabs:
            a.notebook.select(tab);a.update()
            self.assertEqual(a.navegacion.get(),titulo)
        a.show_home_screen();a.update()
        self.assertEqual(a.navegacion.get(),'Pantalla inicial')
        for _,titulo in a.module_tabs:
            a.navegacion.set(titulo);a.navegacion.event_generate('<<ComboboxSelected>>');a.update()
            self.assertEqual(a.notebook.tab(a.notebook.select(),'text'),titulo)

    def test_kardex_tres_materiales_y_edicion(self):
        a=self.app
        filas=self.datos('Kardex valorizado')
        self.assertEqual(len({r['Material'] for r in filas}),3)
        self.assertEqual(a.kardex_item_frame.winfo_manager(),'pack')
        for etiqueta in a.kardex_item_combo['values'][1:]:
            a.kardex_item_var.set(etiqueta);a.load_selected_imported_table()
            self.assertEqual(len({r['Material'] for r in a.tree_row_data['datos'].values()}),1)
        antes=sum(r['cmd_ot'] for r in self.resultado())
        fila=next(r for r in filas if r.get('descripcion')=='Compras')
        self.assertTrue(a.celda_editable('datos',fila,'precio_unitario_con_igv'))
        self.assertFalse(a.celda_editable('datos',fila,'saldo_cto_total'))
        a.aplicar_cambio('datos',fila,'precio_unitario_con_igv',fila['precio_unitario_con_igv']*1.1)
        a.ejecutar_analisis()
        self.assertGreater(sum(r['cmd_ot'] for r in self.resultado()),antes)
        with patch('tkinter.messagebox.askyesno',return_value=True),patch('tkinter.messagebox.showinfo'):
            a.restablecer_valores()
        self.assertAlmostEqual(sum(r['cmd_ot'] for r in self.resultado()),antes,places=8)

    def test_objeto_cantidad_persistente(self):
        a=self.app
        fila=self.datos('Objetos de costo')[0]
        antes=self.resultado()[0]
        self.assertTrue(a.celda_editable('datos',fila,'cantidad_producida'))
        a.aplicar_cambio('datos',fila,'cantidad_producida',fila['cantidad_producida']*2)
        a.ejecutar_analisis()
        despues=self.resultado()[0]
        self.assertEqual(despues['cantidad_producida'],antes['cantidad_producida']*2)
        self.assertAlmostEqual(despues['costo_unitario_ot'],antes['costo_unitario_ot']/2)

    def test_costos_indirectos_editables_por_categoria(self):
        a=self.app
        for categoria,col in [('Otros recursos','Importe S/'),('Mantenimiento','Importe S/'),
                              ('Control de calidad','Cantidad'),('Ingenieria y desarrollo','Costo unitario S/')]:
            with self.subTest(categoria=categoria):
                antes=sum(r['costo_total_ot'] for r in self.resultado())
                fila=next(r for r in self.datos('Costos indirectos') if r['Categoria']==categoria)
                self.assertTrue(a.celda_editable('datos',fila,col))
                a.aplicar_cambio('datos',fila,col,fila[col]*1.1)
                a.ejecutar_analisis()
                self.assertGreater(sum(r['costo_total_ot'] for r in self.resultado()),antes)

    def test_inductores_editables_y_resultados_actualizados(self):
        a=self.app
        fila=next(r for r in self.datos('Inductores CI → AC') if r.get('_tabla')=='ec_ac_inductores' and r['Participacion']>0)
        self.assertTrue(a.celda_editable('datos',fila,'Participacion'))
        a.aplicar_cambio('datos',fila,'Participacion',fila['Participacion']/2)
        a.ejecutar_analisis()
        actual=next(r for r in self.datos('Inductores CI → AC') if r.get('_tabla')==fila['_tabla'] and r.get('_fila')==fila['_fila'])
        self.assertEqual(actual['Participacion'],fila['Participacion']/2)

    def test_revertir_ultimo_ajuste_mantiene_aviso_hasta_recalcular(self):
        a=self.app
        fila=self.datos('Ventas')[0];inicial=fila['ventas_netas_soles']
        a.aplicar_cambio('datos',fila,'ventas_netas_soles',inicial*1.1)
        a.ejecutar_analisis()
        fila=self.datos('Ventas')[0]
        a.aplicar_cambio('datos',fila,'ventas_netas_soles',inicial)
        self.assertTrue(a.cambios_pendientes)
        self.assertEqual(a.sim_banner.winfo_manager(),'pack')
        a.ejecutar_analisis()
        self.assertEqual(a.cambios_pendientes,0)

    def test_detalles_y_clic_para_simular(self):
        a=self.app
        a.deiconify();a.update()
        for clave in ('proceso1','proceso2_produccion','proceso2_soporte','hoja','estado'):
            fila=next(iter(a.tree_row_data[clave].values()))
            lineas=a.build_calculation_detail_lines(clave,fila)
            self.assertTrue(lineas)
            self.assertFalse(any('sin detalle' in s for s in lineas))
            tree=a.trees[clave]
            ventana=tree.winfo_toplevel()
            titulo=next(t for t,v in a.modelo_tab.detalles.items() if v==ventana)
            a.modelo_tab.botones[titulo].invoke()
            a.after(500,lambda:a.setvar('test_wait',1))
            a.wait_variable('test_wait')
            panel=tree.master.master.master
            if isinstance(panel,ttk.Notebook):panel.select(tree.master.master)
            a.update()
            item=tree.get_children()[0];tree.see(item);a.update()
            box=tree.bbox(item,'#1')
            self.assertTrue(box,clave)
            self.assertTrue(tree.winfo_ismapped(),clave)
            with patch.object(a,'show_calculation_detail') as ver:
                tree.event_generate('<ButtonRelease-1>',x=box[0]+10,y=box[1]+10)
                a.update();ver.assert_called_once()
            campo=next(iter(__import__('app.ui.simulacion',fromlist=['EDITABLES_CALCULO']).EDITABLES_CALCULO[clave]))
            self.assertTrue(a.celda_editable(clave,fila,campo),clave)
            columnas=list(tree['columns'])
            previo=sum(tree.column(c,'width') for c in columnas[:columnas.index(campo)])
            total=sum(tree.column(c,'width') for c in columnas)
            tree.xview_moveto(previo/total)
            a.update()
            box=tree.bbox(item,campo)
            with patch.object(a,'abrir_editor') as editar:
                tree.event_generate('<ButtonRelease-1>',x=max(5,box[0]+10),y=box[1]+10)
                a.update();editar.assert_called_once()
            ventana.withdraw()

    def test_simulacion_consolidada_y_cambio_mes(self):
        a=self.app
        a.analisis={'tipo':'Bimestral','titulo':'Enero-febrero','meses':[(2010,1),(2010,2)]}
        a.ejecutar_analisis()
        r=next(iter(a.tree_row_data['hoja'].values()))
        a.aplicar_cambio('hoja',r,'cantidad_producida',r['cantidad_producida']*1.1)
        a.ejecutar_analisis()
        despues=next(iter(a.tree_row_data['hoja'].values()))
        self.assertAlmostEqual(despues['cantidad_producida'],r['cantidad_producida']*1.1)
        matrices_antes=list(a.tree_row_data['p1'].values())
        a.fijar_mes_visible((2010,2));a.load_selected_imported_table();a.modelo_tab.refrescar()
        self.assertEqual(matrices_antes,list(a.tree_row_data['p1'].values()))


if __name__=='__main__':unittest.main()
