from datetime import date
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import openpyxl

from app.nexobot.contracts import source_suggestions
from app.nexobot.conversation import compact_source
from app.nexobot.guided import ROUTES, recommend
from app.nexobot.source_model import build_from_source
from app.nexobot.source_profile import numeric, period_key
from app.nexobot.sources import cached_interpretation, inspect_workbook, remember_interpretation


def workbook(tables):
    source=openpyxl.Workbook()
    source.remove(source.active)
    for title,rows in tables.items():
        tab=source.create_sheet(title)
        for row in rows:
            tab.append(row)
    stream=BytesIO()
    source.save(stream)
    source.close()
    return openpyxl.load_workbook(stream,read_only=True,data_only=True)


class NexiSemanticsTest(unittest.TestCase):
    def test_reattachment_reuses_semantics_and_invalidates_changed_source(self):
        from app.nexobot.accounts import read_state
        from app.ui.nexobot_app import NexoApp
        from test_nexobot import drain_ui

        with TemporaryDirectory() as temp:
            root=Path(temp)
            path=root/'fuente.xlsx'
            book=openpyxl.Workbook()
            book.active.title='Libro A'
            book.active.append(['Momento','Familia','Cifra observada'])
            book.active.append(['2025-03','Operación',36])
            book.save(path)
            book.close()
            app=NexoApp(root/'accounts')
            app.withdraw()
            try:
                app.account=app.accounts.register('Usuario','clave1234','Taller','Servicios')
                app.folder=app.accounts.workspace(app.account)
                app.state_data=read_state(app.folder)
                app.workspace()
                app.attach([path])
                drain_ui(app)
                reply={'respuesta':'Identifiqué el registro de recursos.','tablas_fuente':[
                    {'hoja':'Libro A','tipo':'recursos','fila_encabezados':1,
                     'columnas':[{'campo':'periodo','columna':1},{'campo':'recurso','columna':2},
                                 {'campo':'importe','columna':3}]}]}
                with patch.object(app.client,'ask',return_value=reply) as ask:
                    app.interpret_sources()
                    drain_ui(app)
                    app.interpret_sources()
                    self.assertEqual(ask.call_count,1)
                original=app.state_data['fuentes'][0]['sha256']
                app.state_data['periodos_seleccionados']=['2025-03']
                app.attach([path])
                drain_ui(app)
                self.assertEqual(app.state_data['periodos_seleccionados'],['2025-03'])
                with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=True):
                    app.new_project()
                app.attach([path])
                drain_ui(app)
                self.assertEqual(app.state_data['perfil_propuesto']['datos_fuente']['recursos'][0]['importe']['valor'],36)
                book=openpyxl.load_workbook(path)
                book.active['C2']=43
                book.save(path)
                book.close()
                app.attach([path])
                drain_ui(app)
                self.assertNotEqual(app.state_data['fuentes'][0]['sha256'],original)
                self.assertFalse(app.state_data['perfil_propuesto']['datos_fuente'])
            finally:
                app.destroy()

    def test_renamed_and_reordered_sheets_with_repeated_monthly_data(self):
        book=workbook({
            'Institucional': [('Nombre Legal','Sector económico','Código moneda'),('Taller','Construcción','CLP')],
            'Sectores operativos': [('Denominación','Id proceso'),('Corte','A1')],
            'Catálogo sin nombre técnico': [('Unidades elaboradas','Denominación','Clave producto'),
                                            (6,'Piezas','P1')],
            'X17': [('Registro mensual de gastos internos',),
                    ('Id proceso','Monto devengado (CLP)','Clave recurso','Mes imputado'),
                    ('A1','1.200,50','R1','31/03/2025'),('A1','1.200,50','R1','31/03/2025'),
                    ('A1','2 240,75','R1','abr-2025')],
            'Registro de uso': [('Horas imputadas','Clave producto','Id proceso','Mes imputado'),
                                (8,'P1','A1',date(2025,3,1)),(16,'P1','A1','202504')],
        })
        try:
            source=inspect_workbook(book,'distinto.xlsx','f'*64)
        finally:
            book.close()
        profile=source['perfil_local']
        self.assertEqual(profile['periodos'],['2025-03','2025-04'])
        self.assertEqual(profile['moneda'],'CLP')
        self.assertEqual(len(profile['datos_fuente']['recursos']),2)
        self.assertIn('Fila repetida',profile['diagnostico_lectura'][0])
        profile['periodos_seleccionados']=profile['periodos']
        route,message=recommend(profile,'')
        self.assertIn('Construcción',message)
        model,mappings,_=build_from_source(profile,route,ROUTES[route],source['sha256'])
        self.assertFalse(model.get('borrador'))
        self.assertEqual(len(model['edges']),2)
        self.assertEqual(next(Decimal(row['valor']) for row in mappings if row['tabla']=='Recursos'),Decimal('3441.25'))
        self.assertEqual(next(Decimal(row['valor']) for row in mappings if row['tabla']=='Inductores'),24)

    def test_semantic_extension_preserves_verified_columns_and_caches_by_hash(self):
        data=workbook({
            'Recursos': [('Recurso','Periodo','Acumulado Q','Margen desconocido','DNI'),
                         ('R1','2024-03',45,'1.200',12345678)],
            'Notas sin estructura': [('Encabezado ambiguo','Serie'),('otro',24)],
        })
        digest='a'*64
        try:
            source=inspect_workbook(data,'parcial.xlsx',digest)
            offers=source_suggestions([{
                'hoja':'Recursos','tipo':'recursos','fila_encabezados':1,
                'columnas':[{'campo':'recurso','columna':3},{'campo':'importe','columna':3},
                            {'campo':'cantidad','columna':4}],
            }],source)
            self.assertNotIn('recurso',offers['Recursos']['columnas'])
            reread=inspect_workbook(data,'parcial.xlsx',digest,suggestions=offers)
        finally:
            data.close()
        row=reread['perfil_local']['datos_fuente']['recursos'][0]
        self.assertEqual((row['recurso']['valor'],row['importe']['valor'],row['importe']['celda']),('R1',45,'C2'))
        self.assertIsNone(numeric(row['cantidad']['valor']))
        self.assertTrue(any('D2' in note for note in reread['perfil_local']['diagnostico_lectura']))
        summary=compact_source(reread,'Revisar Recursos')
        self.assertNotIn('12345678',str(summary))
        with TemporaryDirectory() as temp:
            (Path(temp)/'fuentes').mkdir()
            remember_interpretation(temp,digest,reread['interpretacion_aplicada'])
            self.assertTrue(cached_interpretation(temp,digest))
            self.assertFalse(cached_interpretation(temp,'b'*64))

    def test_period_formats_and_partial_graph(self):
        examples=['7/2024','31/07/2024','2024/7/31','julio de 2024','202407',date(2024,7,1)]
        self.assertEqual([period_key(item) for item in examples],['2024-07']*len(examples))
        self.assertEqual(period_key('31/02/2024'),'')
        data=workbook({'S1':[('Clave servicio','Denominación'),('S1','Contrato sin costos')]})
        try:
            profile=inspect_workbook(data,'incompleto.xlsx','a'*64)['perfil_local']
        finally:
            data.close()
        model,_,pending=build_from_source(profile,'ABC',('EC','OC'),'a'*64)
        self.assertTrue(model['borrador'])
        self.assertEqual(len(model['nodes']),1)
        self.assertIn('Recursos o costos directos identificados',pending)
