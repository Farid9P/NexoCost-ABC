import json
import tempfile
import unittest
from pathlib import Path
import openpyxl
from app.importers import import_excel_to_sqlite
from app.costing_abc import run_model_1_calculation
from app.database import db_session
from app.costing_views import matrices

ROOT=Path(__file__).resolve().parent.parent


class TestModeloObjetos(unittest.TestCase):
    def test_formato_unificado_y_resultados_de_los_doce_meses(self):
        referencia=json.loads((ROOT/'tests/fixtures/referencia_2010.json').read_text(encoding='utf-8'))
        with tempfile.TemporaryDirectory() as tmp:
            for mes,r in enumerate(referencia,1):
                archivo=ROOT/'data/simulacion_2010'/f'frenosa_datos_entrada_abc_2010_{mes:02d}.xlsx'
                w=openpyxl.load_workbook(archivo,read_only=True,data_only=True)
                self.assertIn('Costos_Indirectos',w.sheetnames)
                self.assertIn('Inductores_CI_AC',w.sheetnames)
                self.assertNotIn('Ordenes_Trabajo',w.sheetnames)
                w.close()
                db=Path(tmp)/f'{mes}.sqlite'
                self.assertTrue(import_excel_to_sqlite(archivo,db).ok)
                run_model_1_calculation(db)
                with db_session(db) as c:
                    self.assertEqual(c.execute("SELECT type FROM sqlite_master WHERE name='ordenes_trabajo'").fetchone()[0],'view')
                    h=[dict(f) for f in c.execute('SELECT * FROM hoja_costos_ot')]
                    self.assertAlmostEqual(sum(f['costo_total_ot'] for f in h),r['costo_total'],places=8)
                    self.assertAlmostEqual(sum(f['cmd_ot'] for f in h),r['cmd'],places=8)
                    self.assertEqual(sum(f['cantidad_producida'] for f in h),r['unidades'])
                    for f,e in zip(h,r['por_ot']):
                        self.assertAlmostEqual(f['costo_total_ot'],e['ventas']-e['margen_operativo'],places=8)
                    v=matrices(c)
                    self.assertEqual(len(v['p1']),9)
                    self.assertEqual(len(v['estado_matriz']),4)
                    self.assertAlmostEqual(sum(f['Total S/'] for f in v['p2']),r['produccion']+r['soporte'],places=8)
                    e=[dict(f) for f in c.execute('SELECT * FROM estado_resultados_ot')]
                    self.assertAlmostEqual(sum(f['margen_bruto'] for f in e),r['margen_operativo'],places=8)
