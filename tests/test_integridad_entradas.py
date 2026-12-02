import tempfile
import unittest
import random
from pathlib import Path
from unittest.mock import patch
import openpyxl

from app.importers import validate_workbook,import_excel_to_sqlite
from app.input_layout import normalizar,registros
from app.ui.etiquetas import etiqueta_campo
from app.ui.simulacion import _a_numero
from app.database import db_session
from app.costing_abc import run_model_1_calculation
from app.costing_views import matrices

ROOT=Path(__file__).resolve().parent.parent
MAESTRO=ROOT/'data/frenosa_datos_entrada_abc.xlsx'


class TestIntegridadEntradas(unittest.TestCase):
    def test_precios_numericos_documentacion_y_hojas(self):
        for p in [MAESTRO,*sorted((ROOT/'data/simulacion_2010').glob('frenosa*.xlsx'))]:
            with self.subTest(archivo=p.name):
                wb=openpyxl.load_workbook(p,data_only=False)
                for r in registros(wb,'Ventas'):
                    self.assertIsInstance(r['valor_venta_unitario_soles'],(int,float))
                    self.assertAlmostEqual(r['cantidad_vendida']*r['valor_venta_unitario_soles'],r['ventas_netas_soles'],places=6)
                for r in registros(wb,'Diccionario'):
                    self.assertIn(r['hoja'],wb.sheetnames)
                self.assertFalse(any(c.data_type=='f' for s in wb for row in s for c in row),p.name)
                wb.close()

    def test_precio_faltante_lo_completa_la_aplicacion(self):
        wb=openpyxl.load_workbook(MAESTRO,data_only=True)
        ws=wb['Ventas'];headers=list(next(ws.values));col=headers.index('valor_venta_unitario_soles')+1
        ws.cell(2,col).value=None
        normalizar(wb)
        r=registros(wb,'Ventas')[0]
        self.assertAlmostEqual(r['valor_venta_unitario_soles'],r['ventas_netas_soles']/r['cantidad_vendida'])
        wb.close()

    def test_categoria_invalida_no_descarta_costos_silenciosamente(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb=openpyxl.load_workbook(MAESTRO)
            ws=wb['Costos_Indirectos'];col=list(next(ws.values)).index('categoria')+1
            ws.cell(2,col,'Categoria equivocada')
            p=Path(tmp)/'invalido.xlsx';wb.save(p);wb.close()
            resultado=validate_workbook(p)
            self.assertFalse(resultado.ok)
            self.assertIn('categoria',resultado.errors[0].message)

    def test_matrices_no_normalizan_los_porcentajes_del_caso(self):
        with tempfile.TemporaryDirectory() as tmp:
            db=Path(tmp)/'mes.sqlite'
            self.assertTrue(import_excel_to_sqlite(MAESTRO,db).ok)
            run_model_1_calculation(db)
            with db_session(db) as c:
                vistas=matrices(c)
                for fila in c.execute('SELECT * FROM otros_recursos_ac_detalle'):
                    matriz=next(r for r in vistas['p1_pesos'] if r['Elemento']==fila['nombre_recurso'])
                    self.assertAlmostEqual(matriz['Costo S/'],fila['importe_recurso_soles'])
                    self.assertAlmostEqual(matriz[fila['nombre_actividad']],fila['porcentaje_inductor'])

    def test_generador_acepta_maestro_unificado_sin_reintroducir_formulas(self):
        from tools import simular_periodos_2010 as generar
        from tools.migrar_entrada_unificada import migrar
        with tempfile.TemporaryDirectory() as tmp, patch.object(generar,'SALIDA',Path(tmp)):
            p,_=generar.construir_mes(1,1.0,random.Random(1001))
            migrar(p)
            w=openpyxl.load_workbook(p)
            self.assertIn('Costos_Indirectos',w.sheetnames)
            self.assertNotIn('Ordenes_Trabajo',w.sheetnames)
            self.assertTrue(all(isinstance(r['valor_venta_unitario_soles'],(int,float)) for r in registros(w,'Ventas')))
            w.close()

    def test_etiquetas_y_numeros_invalidos(self):
        self.assertEqual(etiqueta_campo('costo_otros_recursos_ac'),'Otros recursos de la actividad S/')
        self.assertEqual(etiqueta_campo('nombre_actividad'),'Actividad')
        for valor in ('NaN','Inf','-Infinity'):
            with self.assertRaises(ValueError):_a_numero(valor)

    def test_exportacion_conserva_detalles_y_formatos(self):
        from app.reports import generate_all_reports
        with tempfile.TemporaryDirectory() as tmp:
            db=Path(tmp)/'reportes.sqlite'
            import_excel_to_sqlite(MAESTRO,db);run_model_1_calculation(db)
            paths=generate_all_reports(db,Path(tmp)/'salida')
            wb=openpyxl.load_workbook(paths[0]);self.assertEqual(wb.sheetnames[:2],['p1_pesos','p1'])
            self.assertIn('Total_Actividad',wb.sheetnames)
            self.assertTrue(any(s._charts for s in wb))
            self.assertEqual(wb['p1_pesos']['D3'].number_format,'0.00%');wb.close()
            wb=openpyxl.load_workbook(paths[3]);self.assertIn('Estado_Resultados',wb.sheetnames)
            ws=wb['Estado_Resultados'];headers=[c.value for c in ws[2]]
            self.assertNotIn('%',ws.cell(3,headers.index('margen_bruto')+1).number_format)
            self.assertIn('%',ws.cell(3,headers.index('margen_bruto_pct')+1).number_format)
            wb.close()


if __name__=='__main__':unittest.main()
