from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import openpyxl

from app.analisis_periodos import leer_periodo_excel
from app.database import db_session
from app.importers import import_excel_to_sqlite, validate_workbook
from app.nexobot.classic import calculate_import, imports, input_rows
from app.nexobot.templates import generate, load_and_calculate


class NexiClassicTest(unittest.TestCase):
    def test_import_reuses_template_costs_and_preserves_existing_data(self):
        model={'name':'Asignación directa','nodes':[
            {'id':'R','name':'Servicio','type':'EC'},{'id':'O','name':'Objeto','type':'OC'}],
            'edges':[{'source':'R','target':'O','method':'direct','unit':''}]}
        account={'id':'cuenta','empresa':'Taller'}
        mappings=[{'tabla':sheet,'elemento':ident,'campo':field,'valor':value,'estado':'confirmada'}
                  for sheet,ident,field,value in [('Recursos','R','importe_reportado','120'),
                                                   ('Objetos','O','cantidad','2')]]
        profile={'moneda':'PEN','periodos':['2019-06','2019-07']}
        with TemporaryDirectory() as temp:
            root=Path(temp)
            template=root/'final.xlsx'
            database=root/'proyecto.sqlite'
            generate(template,account,'proyecto',1,model,profile,mappings)
            with db_session(database) as conn:
                conn.execute('CREATE TABLE historial (id INTEGER PRIMARY KEY)')
                conn.execute('INSERT INTO historial VALUES (1)')
            period=leer_periodo_excel(template)
            self.assertEqual((period['periodo_id'],period['fecha_inicio'],period['fecha_fin']),
                             ('2019-06 a 2019-07','2019-06-01','2019-07-31'))
            checked=validate_workbook(template)
            self.assertTrue(checked.ok)
            self.assertEqual(checked.format,'nexi')
            imported=import_excel_to_sqlite(template,database)
            self.assertEqual(imported.batch_id,import_excel_to_sqlite(template,database).batch_id)
            self.assertEqual(len(imports(database,account['id'])),1)
            self.assertFalse(imports(database,'otra cuenta'))
            expected=load_and_calculate(template,account,'proyecto',1,model)
            self.assertEqual(calculate_import(database,imported.batch_id,account['id']),expected)
            self.assertEqual(len(input_rows(database,imported.batch_id,'Procedencia')),2)
            with db_session(database) as conn:
                self.assertEqual(conn.execute('SELECT COUNT(*) FROM historial').fetchone()[0],1)
                self.assertEqual(conn.execute('SELECT COUNT(*) FROM nexi_calculos').fetchone()[0],1)
            book=openpyxl.load_workbook(template)
            book['Periodo'].delete_cols(3,3)
            book.save(template)
            book.close()
            self.assertTrue(validate_workbook(template).ok)
            self.assertEqual(leer_periodo_excel(template),period)
            book=openpyxl.load_workbook(template)
            purchases=book.create_sheet('Compras')
            purchases.append(['compra_id','periodo_id','fecha','item_codigo','unidad','tipo_movimiento',
                              'cantidad','costo_unitario_soles'])
            purchases.append(['M1',period['periodo_id'],'2019-06-01','INS','kg','Compra',3,12])
            book.save(template)
            book.close()
            revised=import_excel_to_sqlite(template,database)
            self.assertTrue(revised.ok)
            self.assertNotEqual(revised.batch_id,imported.batch_id)
            from app.kardex_compras import valorizar
            ledger=valorizar(input_rows(database,revised.batch_id,'Compras'))
            self.assertEqual(ledger[0].saldo_final_total,36)
            self.assertEqual(calculate_import(database,revised.batch_id,account['id']),expected)
