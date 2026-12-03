import gc
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from threading import Event
from time import monotonic, sleep
from unittest.mock import patch

import openpyxl

from app.nexobot.accounts import read_state
from app.nexobot.contracts import source_suggestions
from app.nexobot.diagram import layouts
from app.nexobot.relations import add_relation, update_model
from app.nexobot.source_model import build_from_source, scope
from app.nexobot.source_profile import costing_periods
from app.nexobot.sources import inspect_excel, inspect_workbook
from app.nexobot.template_plan import propose, selected_estimates, validate_distributions
from app.nexobot.templates import generate
from test_nexobot import MODEL, drain_ui


class TestExcelScope(unittest.TestCase):
    def tearDown(self):
        # Libera variables de Tk en el hilo que creó las ventanas de cada caso.
        gc.collect()

    def test_global_quantity_requires_approval_and_has_two_traces(self):
        from app.nexobot.aggregate import GLOBAL_UNIT, present_objects
        from app.nexobot.guided import apply_estimates, audit_template
        from app.nexobot.source_profile import ProfileReader
        from app.nexobot.templates import load_and_calculate

        reader=ProfileReader('fuente.xlsx')
        for sheet, rows in {
            'Empresa': [('Empresa','Moneda'),('Tienda','PEN')],
            'Periodos': [('Periodo',),('2024-01',)],
            'Objetos_Costo': [('Objeto de costo','Nivel disponible'),('MERC-GLOBAL','Agregado empresa')],
            'Compras': [('Periodo','Objeto de costo','Importe reportado'),('2024-01','MERC-GLOBAL',50)],
            'Inventarios_Mensuales': [('Periodo','Objeto de costo','Saldo inicial reportado','Saldo final reportado'),
                                      ('2024-01','MERC-GLOBAL',25,15)],
        }.items():
            reader.start(sheet)
            for line,row in enumerate(rows,1):
                reader.add_row(line,row)
        profile=reader.profile()
        model,rows,_=build_from_source(profile,'ABC',('EC','OC'),'digest')
        mappings=[{**row,'estado':'confirmada'} for row in rows]
        estimates=selected_estimates(propose(profile,model,mappings))
        self.assertEqual([(row['criterio'],row['valor']) for row in estimates],[(GLOBAL_UNIT,'1')])
        with tempfile.TemporaryDirectory() as tmp:
            draft=Path(tmp)/'borrador.xlsx'
            final=Path(tmp)/'aprobada.xlsx'
            account={'id':'tienda','empresa':'Tienda'}
            with self.assertRaises(ValueError):
                generate(draft,account,'p',1,model,profile,mappings,estimates=estimates)
            generate(draft,account,'p',1,model,profile,mappings)
            *_, offers=audit_template(draft,account,'p',1,model=model,proposed=estimates)
            self.assertEqual(offers[0][:3],('Objetos','C2','1'))
            self.assertEqual(offers[0][3]['referencia']['estado'],'propuesta')
            apply_estimates(draft,final,offers)
            completed,missing,_,repeat=audit_template(final,account,'p',1,model=model,proposed=estimates)
            self.assertFalse(missing)
            self.assertFalse(repeat)
            self.assertIn(('Objetos','C2','MERC-GLOBAL · unidad de análisis global'),completed)
            with final.open('rb') as stream:
                book=openpyxl.load_workbook(stream,read_only=True)
                self.assertTrue(all(any(GLOBAL_UNIT in row for row in book[sheet].values)
                                    for sheet in ('Procedencia','Supuestos ABC')))
                book.close()
            result=present_objects(load_and_calculate(final,account,'p',1,model))
            self.assertEqual(float(result[0]['Costo total']),60)
            self.assertEqual(result[0]['Costo unitario físico'],'No aplica')

    def test_audio_button_new_project_toggle_and_close_interrupt_queue(self):
        from app.ui.nexobot_app import NexoApp

        class PlaybackProcess:
            def __init__(self):
                self.started=Event()
                self.finished=Event()
                self.returncode=None

            def communicate(self, *_args, **_kwargs):
                self.started.set()
                self.finished.wait(3)
                return b'',b''

            def poll(self):
                return self.returncode

            def kill(self):
                self.returncode=1
                self.finished.set()

        with tempfile.TemporaryDirectory() as tmp:
            app=NexoApp(Path(tmp)/'accounts')
            app.withdraw()
            try:
                app.account=app.accounts.register('Usuario','clave1234','Empresa','Servicios')
                app.folder=app.accounts.workspace(app.account)
                app.state_data=read_state(app.folder)
                app.workspace()
                processes=[]
                def spawn(*_args, **_kwargs):
                    process=PlaybackProcess()
                    processes.append(process)
                    return process
                def start(text):
                    count=len(processes)
                    app.chat.read(text)
                    deadline=monotonic()+2
                    while len(processes)==count and monotonic()<deadline:
                        sleep(.01)
                    self.assertEqual(len(processes),count+1)
                    self.assertTrue(processes[-1].started.wait(2))
                    return processes[-1]
                with patch('app.ui.nexobot_chat.subprocess.Popen',side_effect=spawn):
                    first=start('Primera respuesta')
                    app.chat.read('Respuesta antigua en cola')
                    app.chat.working('Analizando')
                    messages=list(app.state_data['mensajes'])
                    self.assertEqual(app.chat.stop_audio_button.cget('text'),'Detener audio')
                    self.assertTrue(app.chat.stop_audio_button.winfo_manager())
                    app.chat.stop_audio_button.invoke()
                    self.assertTrue(first.finished.is_set())
                    self.assertEqual(app.chat.activity,'Analizando')
                    self.assertEqual(app.state_data['mensajes'],messages)

                    second=start('Respuesta del costeo anterior')
                    app.chat.read('Respuesta anterior pendiente')
                    old_chat=app.chat
                    def confirm(*_args, **_kwargs):
                        self.assertTrue(second.finished.is_set())
                        self.assertFalse(old_chat.audio_queue)
                        return True
                    with patch('app.ui.nexobot_app.messagebox.askyesno',side_effect=confirm):
                        app.new_project()
                    self.assertIsNot(app.chat,old_chat)

                    third=start('Respuesta del nuevo costeo')
                    app.chat.voice.set(False)
                    app.chat.change_voice()
                    self.assertTrue(third.finished.is_set())
                    fourth=start('Lectura solicitada manualmente')
                    app.close_guide()
                    self.assertTrue(fourth.finished.is_set())
                    self.assertEqual(len(processes),4)
            finally:
                app.destroy()

    def test_failed_relation_request_retries_without_restarting_model(self):
        from app.nexobot.guided import ROUTES
        from app.ui.nexobot_app import NexoApp

        with tempfile.TemporaryDirectory() as tmp:
            app=NexoApp(Path(tmp)/'accounts')
            app.withdraw()
            try:
                account=app.accounts.register('Usuario','clave1234','Empresa','Servicios')
                app.account=account
                app.folder=app.accounts.workspace(account)
                model={'name':tuple(ROUTES)[1],'borrador':True,
                       'nodes':[{'id':'EC1','name':'Energía','type':'EC'},
                                {'id':'AC1','name':'Operación','type':'AC'},
                                {'id':'OC1','name':'Servicio','type':'OC'}],
                       'edges':[{'source':'AC1','target':'OC1','method':'direct','unit':''}]}
                profile={'empresa':'Empresa','rubro':'Servicios','moneda':'PEN','periodos':['2024-02']}
                app.state_data=read_state(app.folder)
                app.state_data.update(fase='modelo_validacion',model=model,perfil_confirmado=profile)
                app.workspace()
                response={'respuesta':'Revise el vínculo propuesto.','relaciones':[
                    {'origen':'EC1','destino':'AC1','justificacion':'La operación utiliza energía.'}]}
                with patch.object(app.client,'ask',side_effect=[ValueError('Consulta fallida'),response]) as ask:
                    app.consult_relations()
                    drain_ui(app)
                    self.assertIs(app.state_data['model'],model)
                    self.assertEqual(app.state_data['ultimo_error_remoto'],'Consulta fallida')
                    self.assertTrue(app.answer_known('reintentar'))
                    drain_ui(app)
                    self.assertEqual(ask.call_count,2)
                self.assertEqual(app.state_data['fase'],'modelo_validacion')
                self.assertEqual(app.state_data['perfil_confirmado'],profile)
                self.assertNotIn('borrador',app.state_data['model'])
                self.assertEqual(app.state_data['model']['edges'][-1]['estado'],'propuesta')
            finally:
                app.destroy()

    def test_unknown_resource_remains_in_editable_diagram(self):
        from app.nexobot.source_profile import ProfileReader

        reader = ProfileReader('fuente.xlsx')
        tables = {
            'Empresa': [('Empresa', 'Moneda'), ('Taller', 'PEN')],
            'Periodos': [('Periodo',), ('2024-05',)],
            'Recursos': [('Recurso', 'Concepto', 'Importe reportado'), ('R1', 'Partida general', 12)],
            'Actividades': [('Actividad', 'Descripción'), ('A1', 'Clasificar'), ('A2', 'Verificar')],
            'Objetos': [('Objeto de costo', 'Cantidad producida'), ('X', 5)],
        }
        for sheet, records in tables.items():
            reader.start(sheet)
            for line, row in enumerate(records, 1):
                reader.add_row(line, row)
        model, mappings, _ = build_from_source(reader.profile(), 'ABC', ('EC', 'AC', 'OC'), 'digest')
        self.assertTrue(model['borrador'])
        self.assertEqual(len(layouts(model)['cards']), 4)
        self.assertTrue(any(row['tabla'] == 'Recursos' and row['valor'] == '12' for row in mappings))
        edges = list(model['edges'])
        add_relation(model, edges, 'EC1', 'AC1')
        add_relation(model, edges, 'EC1', 'AC2')
        updated, warning = update_model(model, edges)
        self.assertFalse(warning)
        self.assertNotIn('borrador', updated)
        self.assertEqual([edge['method'] for edge in updated['edges'] if edge['source'] == 'EC1'],
                         ['percentage', 'percentage'])
        self.assertTrue(all(edge['estado'] == 'manual' for edge in updated['edges'] if edge['source'] == 'EC1'))

    def test_ambiguous_headers_only_supply_coordinates(self):
        book = openpyxl.Workbook()
        book.active.title = 'Registro interno'
        book.active.append(['Momento', 'Familia', 'Cifra observada'])
        book.active.append(['2024-02', 'Energía', 82])
        data = BytesIO()
        book.save(data)
        book.close()
        book = openpyxl.load_workbook(data, read_only=True)
        source = inspect_workbook(book, 'fuente.xlsx', 'digest')
        self.assertFalse(source['perfil_local']['datos_fuente'])
        suggestions = source_suggestions([{
            'hoja': 'Registro interno', 'tipo': 'recursos', 'fila_encabezados': 1, 'columnas': [
                {'campo': 'periodo', 'columna': 1},
                {'campo': 'recurso', 'columna': 2},
                {'campo': 'importe', 'columna': 3, 'valor': 999},
            ],
        }], source)
        result = inspect_workbook(book, 'fuente.xlsx', 'digest', suggestions=suggestions)
        amount = result['perfil_local']['datos_fuente']['recursos'][0]['importe']
        self.assertEqual((amount['valor'], amount['hoja'], amount['celda']), (82, 'Registro interno', 'C2'))
        book.close()

    def test_periods_keep_sales_purchases_and_inductors_separate(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'fuente.xlsx'
            book = openpyxl.Workbook()
            book.remove(book.active)
            tables = {
                'Empresa': [('Empresa', 'Moneda'), ('Taller', 'PEN')],
                'Periodos': [('Periodo', 'Cobertura'), ('2024-02', 'Detalle febrero'),
                             ('2024-03', 'Detalle marzo'), ('2024', 'Cobertura de febrero a marzo')],
                'Productos': [('Objeto de costo', 'Producto terminado'), ('X', 'Producto X'), ('Y', 'Producto Y')],
                'Operaciones': [('Actividad', 'Nombre'), ('A1', 'Fabricación')],
                'Costos registrados': [('Periodo', 'Recurso', 'Importe reportado', 'Actividad'),
                                       ('2024-02', 'Energía', 9, 'A1'), ('2024-03', 'Energía', 11, 'A1'),
                                       ('2024', 'Energía', 20, 'A1')],
                'Detalle facturado': [('Periodo', 'Objeto de costo', 'Cantidad vendida', 'Venta neta reportada'),
                                      ('2024-02', 'X', 2, 14), ('2024-03', 'X', 3, 21),
                                      ('2024-02', 'Y', 1, 8), ('2024-03', 'Y', 2, 16)],
                'Ventas semanales': [('Periodo', 'Objeto de costo', 'Semana', 'Cantidad vendida', 'Venta reportada'),
                                     ('2024-02', 'X', 1, 3, 25)],
                'Insumos adquiridos': [('Periodo', 'Recurso', 'Importe de adquisición'), ('2024-02', 'Acero', 100)],
                'Consumo de tiempo': [('Periodo', 'Actividad', 'Objeto de costo', 'Horas reportadas'),
                                      ('2024', 'A1', 'X', 6), ('2024', 'A1', 'Y', 3)],
            }
            for name, records in tables.items():
                sheet = book.create_sheet(name)
                for row in records:
                    sheet.append(row)
            book.save(path)
            book.close()
            source = inspect_excel(path)
            profile = source['perfil_local']
            self.assertEqual(costing_periods(profile), ['2024-02', '2024-03'])
            for periods, amount, units in [(['2024-02'], 9, 2), (['2024-02', '2024-03'], 20, 5)]:
                with self.subTest(periods=periods):
                    profile['periodos_seleccionados'] = periods
                    model, rows, _ = build_from_source(profile, 'ABC', ('EC', 'AC', 'OC'), source['sha256'])
                    values = {(row['tabla'], row['elemento'], row['campo']): row['valor'] for row in rows}
                    self.assertEqual(values['Recursos', 'EC1', 'importe_reportado'], str(amount))
                    self.assertEqual(values['Objetos', 'OC1', 'cantidad_vendida'], str(units))
                    self.assertNotIn(('Objetos', 'OC1', 'cantidad'), values)
                    self.assertEqual(len(scope(profile, 'compras')), 1)
                    self.assertEqual(len(scope(profile, 'horas_oc')), 0 if len(periods) == 1 else 2)
                    self.assertEqual(len(model['edges']), 3)
                    plan = propose(profile, model, rows)
                    estimates = selected_estimates(plan)
                    validate_distributions(model, [*rows, *estimates])
                    self.assertTrue(all(row['origen'] and row['incertidumbre'] for row in estimates))

    def test_final_attachment_preserves_source_and_ignores_scenario_for_template(self):
        from app.ui.nexobot_app import NexoApp

        with tempfile.TemporaryDirectory() as tmp:
            app = NexoApp(Path(tmp) / 'accounts')
            app.withdraw()
            try:
                account = app.accounts.register('Usuario', 'clave1234', 'Empresa', 'Servicios')
                app.account = account
                app.folder = app.accounts.workspace(account)
                profile = {'empresa': 'Empresa', 'moneda': 'PEN', 'periodos': ['2024-02']}
                source = {'archivo': 'fuente.xlsx', 'hojas': [], 'sha256': 'source'}
                app.state_data = read_state(app.folder)
                app.state_data.update(fase='listo', project='abc', version=1, model=MODEL,
                                      plantilla='generada.xlsx', perfil_confirmado=profile,
                                      fuentes=[source], archivo_activo=source['archivo'],
                                      periodos_seleccionados=['2024-02'], estimaciones_plantilla=[])
                app.workspace()
                path = Path(tmp) / 'revisada.xlsx'
                generate(path, account, 'abc', 1, MODEL, profile)
                app.attach([path])
                drain_ui(app)
                self.assertEqual(app.state_data['plantilla_editada']['archivo'], path.name)
                self.assertEqual(app.state_data['plantilla'], 'generada.xlsx')
                self.assertEqual(app.state_data['archivo_activo'], source['archivo'])
                self.assertEqual(app.state_data['perfil_confirmado'], profile)
                self.assertEqual(app.state_data['fuentes'], [source])
                self.assertEqual(app.state_data['model'], MODEL)
                invalid = Path(tmp) / 'otro.xlsx'
                generate(invalid, account, 'other', 1, MODEL, profile)
                app.attach([invalid])
                drain_ui(app)
                self.assertEqual(app.state_data['plantilla_editada']['archivo'], path.name)
                self.assertEqual(app.state_data['fuentes'], [source])
                answer = {'respuesta': 'Seguimos con la plantilla.', 'escenario_json': '{}',
                          'modelo_json': '{"nodes":[]}', 'alternativas': ['Ruta directa']}
                with patch.object(app.client, 'ask', return_value=answer):
                    app.send(question_override='Continúa con el flujo actual', purpose='consulta')
                    drain_ui(app)
                self.assertEqual(app.state_data['model'], MODEL)
                self.assertNotIn('escenario_propuesto', app.state_data)
                self.assertNotIn('ultimo_error_remoto', app.state_data)
                self.assertNotIn('alternativas', app.state_data)
            finally:
                app.destroy()
