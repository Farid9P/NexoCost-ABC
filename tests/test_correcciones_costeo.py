"""Regresiones de integridad de costos, simulacion, reportes y pruebas aisladas."""
from __future__ import annotations

import copy
import hashlib
import shutil
import sqlite3
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from app import analisis_periodos as ap
from app.costing_abc import run_model_1_calculation
from app.database import db_session, initialize_database
from app.importers import import_excel_to_sqlite
from app.reports import generate_kardex_report, generate_proceso_1_report, generate_proceso_2_report
from app.tests_runner import run_selected_files_tests

MAESTRO = ROOT / 'data/frenosa_datos_entrada_abc.xlsx'


class TestCorreccionesCosteo(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sesion = tempfile.TemporaryDirectory(prefix='abc_regresion_')
        cls.carpeta = Path(cls.sesion.name)
        cls.base = cls.carpeta / 'base.sqlite'
        assert import_excel_to_sqlite(MAESTRO, cls.base).ok
        run_model_1_calculation(cls.base)

    @classmethod
    def tearDownClass(cls):
        cls.sesion.cleanup()

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(dir=self.carpeta)
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)
        self.db = self.dir / 'trabajo.sqlite'
        shutil.copyfile(self.base, self.db)

    def filas(self, tabla):
        with db_session(self.db) as c:
            return [dict(r) for r in c.execute(f'SELECT * FROM {tabla}')]

    def excel_modificado(self, hoja, columna, valor, condicion=lambda f: True):
        w = openpyxl.load_workbook(MAESTRO)
        s = w[hoja]
        cols = [c.value for c in s[1]]
        for i in range(2, s.max_row + 1):
            if condicion(dict(zip(cols, [c.value for c in s[i]]))):
                s.cell(i, cols.index(columna) + 1, valor)
                break
        p = self.dir / f'{hoja}.xlsx'
        w.save(p)
        w.close()
        return p

    def test_importacion_bloquea_consumo_sin_stock_y_destino_invalido(self):
        for columna, valor, mensaje in [('cantidad', 1e9, 'stock insuficiente'), ('destino', 'OT-INEXISTENTE', 'no es una OT'),
                                        ('tipo_movimiento', 'Movimiento desconocido', 'no reconocido')]:
            with self.subTest(columna=columna):
                ruta = self.excel_modificado('Compras', columna, valor, lambda f: f['tipo_movimiento'] == 'Consumo')
                resultado = import_excel_to_sqlite(ruta, self.db)
                self.assertFalse(resultado.ok)
                self.assertTrue(any(mensaje in e.message for e in resultado.errors))
                with self.assertRaisesRegex(ValueError, 'Corrija la hoja Compras'):
                    run_model_1_calculation(self.db)

    def test_motor_rechaza_datos_invalidos_sin_borrar_resultado_previo(self):
        previo = self.filas('hoja_costos_ot')
        with db_session(self.db) as c:
            c.execute("UPDATE compras SET cantidad = 1e9 WHERE compra_id = (SELECT compra_id FROM compras WHERE tipo_movimiento = 'Consumo' LIMIT 1)")
        with self.assertRaisesRegex(ValueError, 'stock insuficiente'):
            run_model_1_calculation(self.db)
        self.assertEqual(self.filas('hoja_costos_ot'), previo)

    def test_csd_disminuye_margen_y_se_consolida_sin_redondear(self):
        previo = self.filas('estado_resultados_ot')[0]
        delta = 1000.123456789
        run_model_1_calculation(self.db, [{'tabla':'csd_ot', 'clave':previo['ot_id'], 'valor':delta}])
        actual = next(f for f in self.filas('estado_resultados_ot') if f['ot_id'] == previo['ot_id'])
        self.assertAlmostEqual(actual['margen_bruto'], previo['margen_bruto'] - delta, places=8)
        self.assertAlmostEqual(actual['margen_operativo'], previo['margen_operativo'] - delta, places=8)
        self.assertEqual(actual['csd_ot'], delta)
        for h in self.filas('hoja_costos_ot'):
            e = next(e for e in self.filas('estado_resultados_ot') if e['ot_id'] == h['ot_id'])
            self.assertAlmostEqual(e['ventas_netas_soles'] - h['costo_total_ot'], e['margen_operativo'], places=8)

    def test_ajustes_de_actividad_coinciden_con_sus_detalles(self):
        act = self.filas('actividad_total')[0]
        cambios = {campo: act[campo] + 123.456789 for campo in
                   ('costo_mod_ac','costo_otros_recursos_ac','costo_soporte_ac')}
        run_model_1_calculation(self.db, [{'tabla':'actividad_total','clave':act['actividad_id'],'columna':k,'valor':v}
                                        for k,v in cambios.items()])
        with db_session(self.db) as c:
            a = dict(c.execute('SELECT * FROM actividad_total WHERE actividad_id = ?', (act['actividad_id'],)).fetchone())
            for campo, tabla, detalle in [('costo_mod_ac','mod_actividad','costo_mod_ac'),
                                          ('costo_otros_recursos_ac','otros_recursos_ac_detalle','costo_recurso_ac')]:
                rows = [dict(f) for f in c.execute(f'SELECT * FROM {tabla} WHERE actividad_id = ?', (act['actividad_id'],))]
                self.assertAlmostEqual(sum(f[detalle] for f in rows), cambios[campo], places=9)
                self.assertAlmostEqual(a[campo], cambios[campo], places=9)
                for f in rows:
                    self.assertAlmostEqual(f['base_calculada_soles'] + f['ajuste_simulacion_soles'], f[detalle], places=9)
            soporte = c.execute('SELECT * FROM soporte_actividad WHERE actividad_id = ?', (act['actividad_id'],)).fetchone()
            for tabla, campo in [('soporte_mantenimiento_ac','costo_mantenimiento_ac'),
                                  ('soporte_control_calidad_ac','costo_control_calidad_ac'),('soporte_ingenieria_ac','costo_ingenieria_ac')]:
                total = c.execute(f'SELECT SUM({campo}) FROM {tabla} WHERE actividad_id = ?', (act['actividad_id'],)).fetchone()[0]
                self.assertAlmostEqual(total, soporte[campo], places=9)
            self.assertAlmostEqual(soporte['costo_soporte_ac'], cambios['costo_soporte_ac'], places=9)
        ruta = generate_proceso_1_report(self.db, self.dir)
        w = openpyxl.load_workbook(ruta)
        self.addCleanup(w.close)
        encabezados = [c.value for c in w['PD_AC'][2]]
        self.assertIn('ajuste_simulacion_soles', encabezados)

    def test_simulacion_soporte_cero_y_restauracion(self):
        act = self.filas('actividad_total')[0]
        run_model_1_calculation(self.db, [{'tabla':'actividad_total','clave':act['actividad_id'], 'columna':'costo_soporte_ac','valor':0}])
        for tabla,campo in [('soporte_mantenimiento_ac','costo_mantenimiento_ac'),('soporte_control_calidad_ac','costo_control_calidad_ac'),('soporte_ingenieria_ac','costo_ingenieria_ac')]:
            self.assertEqual(sum(f[campo] for f in self.filas(tabla) if f['actividad_id']==act['actividad_id']),0)
        run_model_1_calculation(self.db)
        restaurado = next(f for f in self.filas('actividad_total') if f['actividad_id']==act['actividad_id'])
        self.assertEqual(restaurado['costo_soporte_ac'], act['costo_soporte_ac'])

    def preparar_bimestre(self):
        archivos = [ROOT/'data/simulacion_2010'/f'frenosa_datos_entrada_abc_2010_{m:02}.xlsx' for m in (7,8)]
        hechos, errores = ap.procesar_varios(archivos,self.db)
        self.assertEqual(errores,[])
        meses = [(2010,7),(2010,8)]
        resultados = ap.resultados_meses(self.db,meses)
        p = ap.analizar(self.db,meses,'Bimestral',resultados=resultados)
        ap.preparar_mes_en_base(self.db,2010,7)
        ap.consolidar_en_base(self.db,p,resultados)
        return resultados

    def test_kardex_exporta_ambos_meses_independientemente_del_visible(self):
        resultados = self.preparar_bimestre()
        p = generate_kardex_report(self.db,self.dir/'julio')
        ap.preparar_mes_en_base(self.db,2010,8)
        q = generate_kardex_report(self.db,self.dir/'agosto')
        w1,w2 = openpyxl.load_workbook(p),openpyxl.load_workbook(q)
        self.addCleanup(w1.close); self.addCleanup(w2.close)
        self.assertEqual(len(w1.sheetnames),7)
        self.assertTrue(any('2010-07' in n for n in w1.sheetnames))
        self.assertTrue(any('2010-08' in n for n in w1.sheetnames))
        for nombre in w1.sheetnames:
            self.assertEqual(list(w1[nombre].values),list(w2[nombre].values))
        for mes in resultados:
            from app.kardex_compras import conciliacion_desde_filas, valorizar
            conc = conciliacion_desde_filas(valorizar(resultados[mes]['compras']),resultados[mes]['cmd_ot'])
            self.assertTrue(all(c['cuadra'] for c in conc))
        self.assertIn('2010-07',w1['Resumen']['I4'].value)
        self.assertIn('2010-08',w1['Resumen']['I4'].value)

    def test_csd_en_consolidado_y_formulas_del_reporte(self):
        from app.reporte_periodos import generar_reporte_periodos

        self.preparar_bimestre()
        meses = [(2010,7),(2010,8)]
        antes = ap.analizar(self.db,meses,'Bimestral')
        ap.registrar_ajuste(self.db,2010,7,'resultado','csd_ot','csd_ot',0,987.654321,clave='OT001')
        resultados = ap.resultados_meses(self.db,meses)
        despues = ap.analizar(self.db,meses,'Bimestral',resultados=resultados)
        self.assertAlmostEqual(antes['kpis']['margen_operativo'] - despues['kpis']['margen_operativo'],987.654321,places=8)
        self.assertAlmostEqual(sum(f['csd_ot'] for f in despues['estado']),987.654321,places=8)
        ap.consolidar_en_base(self.db,despues,resultados)
        self.assertAlmostEqual(sum(f['csd_ot'] for f in self.filas('estado_resultados_ot')),987.654321,places=8)
        w = openpyxl.load_workbook(generar_reporte_periodos(self.db,meses,'Bimestral','Julio-agosto',self.dir,resultados))
        self.addCleanup(w.close)
        self.assertEqual(w['Detalle_mensual_OT']['R5'].value, '=Q5-O5')
        self.assertEqual(w['Estado_resultados']['H5'].value, '=C5-SUM(D5:G5)')
        self.assertEqual(w['Evolucion_mensual']['J5'].value, '=E5-I5')
        self.assertIn('$N$', w['Estado_resultados']['G5'].value)

    def test_reporte_proceso2_conserva_codigos_ot_consolidados(self):
        self.preparar_bimestre()
        w = openpyxl.load_workbook(generate_proceso_2_report(self.db,self.dir))
        self.addCleanup(w.close)
        for nombre in ('Proceso_2_Produccion','Proceso_2_Soporte'):
            rows = list(w[nombre].values)
            cols = rows[1]
            self.assertTrue(all(r[cols.index('codigo_ot')].startswith('FORRO FEF') for r in rows[2:] if r[0] is not None))

    def test_no_reemplaza_empresa_o_modelo_distintos(self):
        self.preparar_bimestre()
        datos = ap.datos_mes(self.db,2010,7,con_ajustes=False)
        resultado = ap._cargar_meses(self.db,[(2010,7)])[(2010,7)]
        antes = ap.datos_mes(self.db,2010,7,con_ajustes=False)
        for tabla,campo in [('empresas','empresa_id'),('modelos_costeo','modelo_id')]:
            cambio = copy.deepcopy(datos)
            cambio[tabla][0][campo]='OTRO'
            with self.assertRaisesRegex(ValueError,'otra empresa o modelo'):
                ap.guardar_mes(self.db,cambio,resultado,'otro.xlsx')
            self.assertEqual(ap.datos_mes(self.db,2010,7,con_ajustes=False),antes)
        valido = ap.guardar_mes(self.db,datos,resultado,'mismo_contexto.xlsx')
        self.assertTrue(valido.reemplazado)

    def test_advertencias_de_importacion_se_conservan_y_devuelven(self):
        ruta = self.excel_modificado('Ventas','valor_venta_unitario_soles',1)
        h = ap.procesar_excel(ruta,self.db)
        self.assertTrue(h.advertencias)
        datos = ap.datos_mes(self.db,h.anio,h.mes,con_ajustes=False)
        self.assertTrue(datos['incidencias_importacion'])

    def test_boton_envia_rutas_reales_sin_usar_la_base_activa(self):
        from app.ui.main_window import CostosABCWindow
        from types import SimpleNamespace
        rutas = [str(MAESTRO),str(MAESTRO)]
        app = SimpleNamespace(archivos_excel=rutas, generate_output=lambda _title, write: write(self.dir))
        antes = hashlib.sha256(self.db.read_bytes()).hexdigest()
        with patch('app.tests_runner.run_selected_files_tests',return_value=([{'ok':True}],self.dir/'pruebas.docx')) as runner:
            CostosABCWindow.run_tests(app)
        self.assertEqual(runner.call_args.args[0],rutas)
        self.assertEqual(hashlib.sha256(self.db.read_bytes()).hexdigest(),antes)

    def test_pruebas_aisladas_ejecutan_cada_excel_en_su_propia_base(self):
        antes = hashlib.sha256(self.db.read_bytes()).hexdigest()
        bases = []
        def verificar(ruta,db,reportes,documentos):
            self.assertEqual(Path(ruta),MAESTRO)
            self.assertNotEqual(Path(db),self.db)
            bases.append(Path(db))
            initialize_database(db)
            return [{'prueba':'aislada','ok':True,'detalle':'Conforme'}]
        with patch('app.tests_runner.run_functional_tests',side_effect=verificar):
            resultado,informe = run_selected_files_tests([MAESTRO,MAESTRO],self.dir)
        self.assertEqual(len(resultado),2)
        self.assertNotEqual(bases[0],bases[1])
        self.assertTrue(all(not p.exists() for p in bases))
        self.assertTrue(informe.exists())
        self.assertEqual(hashlib.sha256(self.db.read_bytes()).hexdigest(),antes)

    def test_comando_de_pruebas_por_defecto_tambien_es_aislado(self):
        from app.tests_runner import main

        with (patch.object(sys,'argv',['app.tests_runner']),
              patch('app.tests_runner.run_selected_files_tests',return_value=([{'prueba':'aislada','ok':True,'detalle':'Conforme'}],self.dir/'pruebas.docx')) as aisladas,
              patch('app.tests_runner.run_functional_tests') as directas,
              patch('builtins.print')):
            main()
        self.assertEqual(aisladas.call_count,1)
        directas.assert_not_called()
