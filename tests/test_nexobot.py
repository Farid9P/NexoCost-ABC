import copy
import gc
import json
import os
import tempfile
import unittest
import urllib.error
from threading import Event
from time import monotonic, sleep
from pathlib import Path
from unittest.mock import patch
import openpyxl
from app.nexobot.accounts import Accounts,read_state,save_state
from app.nexobot.model import calculate,validate_model
from app.nexobot.templates import generate,load_and_calculate
from app.nexobot.sources import inspect_excel
from app.nexobot.client import Client


MODEL={'name':'Centros','nodes':[{'id':'R','name':'Energía','type':'EC'},{'id':'C','name':'Planta','type':'CA'},{'id':'A','name':'Preparar','type':'AC'},{'id':'X','name':'Producto X','type':'OC'},{'id':'Y','name':'Producto Y','type':'OC'}], 'edges':[{'source':'R','target':'C','method':'direct','unit':''},{'source':'C','target':'A','method':'direct','unit':''},{'source':'A','target':'X','method':'quantity','unit':'horas'},{'source':'A','target':'Y','method':'quantity','unit':'horas'}]}

def drain_ui(app,timeout=8):
    deadline=monotonic()+timeout
    while app.busy and monotonic()<deadline:
        app.update()
        sleep(.01)
    if app.busy:
        raise AssertionError('La solicitud de Tk no terminó.')


class TestNexoBot(unittest.TestCase):
    def tearDown(self):
        # Tk debe liberar variables y ventanas de las pruebas en el hilo que las creó.
        gc.collect()

    def test_accounts_and_isolation(self):
        with tempfile.TemporaryDirectory() as tmp:
            a=Accounts(tmp);one=a.register('Ana','clave1234','Empresa A','Servicios');two=a.register('Luis','clave5678','Empresa B','Comercial')
            self.assertNotEqual(a.workspace(one),a.workspace(two))
            save_state(a.workspace(one),{'fase':'listo'})
            self.assertEqual(read_state(a.workspace(two))['fase'],'fuentes')
            self.assertEqual(a.login(' ANA ','clave1234')['id'],one['id'])
            with self.assertRaises(ValueError):a.login('Ana','incorrecta')
            with self.assertRaises(ValueError):a.register('ana','clave1234','Otra','Servicios')
            self.assertNotIn(b'clave1234',a.path.read_bytes())

    def test_chat_is_session_only_and_old_snapshots_are_cleaned(self):
        from app.nexobot.accounts import purge_old_conversations, read_preparation
        from app.nexobot.projects import save_version

        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            messages = [{'role': 'Usuario', 'text': 'Pregunta de prueba'},
                        {'role': 'NexoBot', 'text': 'Respuesta de prueba'}]
            state = {'fase': 'listo', 'project': 'costeo', 'version': 1, 'mensajes': messages,
                     'operacion_remota': {'question_override': 'Pregunta anterior'}, 'context_start': 1}
            save_state(folder, state)
            save_version(folder, state)
            snapshot = folder / 'costeo' / '1' / 'preparacion.json'
            self.assertNotIn('mensajes', json.loads((folder / 'preparacion.json').read_text(encoding='utf-8')))
            self.assertNotIn('Pregunta anterior', snapshot.read_text(encoding='utf-8'))
            self.assertEqual(state['mensajes'], messages)
            self.assertEqual(read_state(folder)['mensajes'], [])

            snapshot.write_text(json.dumps(state), encoding='utf-8')
            legacy = folder / 'frenosa' / 'migrado' / 'conversacion_nexobot.json'
            legacy.parent.mkdir(parents=True)
            legacy.write_text(json.dumps(messages), encoding='utf-8')
            purge_old_conversations(folder)
            self.assertFalse(legacy.exists())
            self.assertEqual(read_preparation(snapshot)['mensajes'], [])
            self.assertNotIn('Respuesta de prueba', snapshot.read_text(encoding='utf-8'))
            self.assertEqual(read_preparation(snapshot)['project'], 'costeo')

    def test_centers_and_conservation(self):
        result=calculate(MODEL,{'R':120},{('A','X'):1,('A','Y'):3},{'X':2,'Y':3})
        self.assertEqual([float(r['Costo total']) for r in result['objetos']],[30,90])
        self.assertEqual([float(r['Costo unitario']) for r in result['objetos']],[15,30])

    def test_invalid_models_and_inputs(self):
        bad=copy.deepcopy(MODEL);bad['edges'].append({'source':'A','target':'C','method':'quantity','unit':'horas'})
        with self.assertRaises(ValueError):validate_model(bad)
        with self.assertRaises(ValueError):calculate(MODEL,{'R':120},{('A','X'):0,('A','Y'):0},{'X':2,'Y':3})
        with self.assertRaises(ValueError):calculate(MODEL,{'R':None},{('A','X'):1,('A','Y'):3},{'X':2,'Y':3})
        with self.assertRaises(ValueError):calculate(MODEL,{'R':'NaN'},{('A','X'):1,('A','Y'):3},{'X':2,'Y':3})

    def test_template_roundtrip_and_wrong_company(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'input.xlsx';account={'id':'abc','empresa':'Prueba'}
            generate(p,account,'p1',1,MODEL)
            with self.assertRaises(ValueError):load_and_calculate(p,account,'p1',1,MODEL)
            w=openpyxl.load_workbook(p);w['Periodo']['A2']='2026-12';w['Periodo']['B2']='PEN';w['Recursos']['C2']=120
            w['Inductores']['E4']=1;w['Inductores']['E5']=3
            w['Objetos']['C2']=2;w['Objetos']['C3']=3;w.save(p);w.close()
            result=load_and_calculate(p,account,'p1',1,MODEL)
            self.assertEqual(result['estado_resultados'][0]['Margen bruto'],'Incompleto')
            self.assertEqual(float(result['objetos'][0]['Costo total']),30)
            with self.assertRaises(ValueError):load_and_calculate(p,{'id':'otro'},'p1',1,MODEL)

    def test_sources_cases(self):
        folder = Path('data/Otras fuentas de otras empresas')
        for name in ('Fuente_Comercial_Luzy_2019.xlsx', 'Fuente_PLUXTEC_Junio_2019.xlsx',
                     'Fuente_Polleria_Emmanuel_2024.xlsx', 'Fuente_ROMASA_2020_2021.xlsx'):
            result=inspect_excel(folder / name)
            self.assertTrue(result['sha256']);self.assertTrue(result['hojas'])
            self.assertTrue(result['hojas'][0]['muestra'][0][0]['celda'])

    def test_budget_never_blocks_network(self):
        with tempfile.TemporaryDirectory() as tmp:
            client=Client(tmp);client.config['budget']=0
            with patch('app.nexobot.client.get_key',return_value='test'),patch('urllib.request.urlopen',side_effect=TimeoutError) as network:
                with self.assertRaisesRegex(ValueError,'conectar'):client.ask('Pregunta',{})
                network.assert_called_once()

    def test_api_response_and_failed_auth(self):
        with tempfile.TemporaryDirectory() as tmp:
            client=Client(tmp)
            from io import BytesIO
            payload={'status':'completed','usage':{'input_tokens':100,'output_tokens':50},'output':[{'content':[{'type':'output_text','text':json.dumps({'respuesta':'Revise las bases de reparto.','modelo_json':'','pendientes':['Horas por actividad']})}]}]}
            with patch('app.nexobot.client.get_key',return_value='no-es-una-clave-real'),patch('urllib.request.urlopen',return_value=BytesIO(json.dumps(payload).encode())):
                reply=client.ask('Qué falta',{})
                self.assertEqual(reply['pendientes'],['Horas por actividad'])
            before=client.usage()
            with patch('app.nexobot.client.get_key',return_value='no-es-una-clave-real'),patch('urllib.request.urlopen',side_effect=urllib.error.HTTPError('test',401,'invalid',{},None)):
                with self.assertRaisesRegex(ValueError,'401'):client.ask('Pregunta',{})
            self.assertAlmostEqual(client.usage(),before)

    def test_inventory_and_operating_result(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'input.xlsx';account={'id':'abc','empresa':'Prueba'};generate(p,account,'p1',1,MODEL)
            w=openpyxl.load_workbook(p);w['Periodo']['A2']='2026-12';w['Periodo']['B2']='PEN';w['Recursos']['C2']=120
            w['Inductores']['E4']=1;w['Inductores']['E5']=3
            for row,quantity,sold,sales in [(2,2,1,50),(3,3,3,150)]:
                w['Objetos'].cell(row,3,quantity);w['Objetos'].cell(row,4,sales);w['Objetos'].cell(row,6,sold);w['Objetos'].cell(row,7,0);w['Objetos'].cell(row,8,0)
            for row in (2,3,4):w['Gastos'].cell(row,2,5)
            w.save(p);w.close()
            r=load_and_calculate(p,account,'p1',1,MODEL)
            self.assertEqual(float(r['estado_resultados'][0]['Costo de ventas']),15)
            self.assertEqual(float(r['resumen'][0]['Importe']),85)
            self.assertEqual(float(r['resumen'][1]['Importe']),80)

    def test_duplicate_resource_is_blocked(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'input.xlsx';a={'id':'a','empresa':'Prueba'};generate(p,a,'p',1,MODEL)
            w=openpyxl.load_workbook(p);w['Periodo']['A2']='2026';w['Recursos'].append(['R','Duplicado',10]);w.save(p);w.close()
            with self.assertRaisesRegex(ValueError,'duplicados'):load_and_calculate(p,a,'p',1,MODEL)

    def test_source_mapping_reads_real_cell_and_requires_confirmation(self):
        from app.nexobot.mappings import resolve
        import shutil
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);source=root/'fuente.xlsx';book=openpyxl.Workbook();book.active.title='Datos'
            book.active.append(['Concepto','Importe']);book.active.append(['Energía',120]);book.save(source);book.close()
            metadata=inspect_excel(source);(root/'fuentes').mkdir();shutil.copyfile(source,root/'fuentes'/(metadata['sha256']+'.xlsx'))
            proposal={'tabla':'Recursos','elemento':'R','campo':'importe_reportado','archivo':'fuente.xlsx','hoja':'Datos','celda':'B2','valor':'999999'}
            rows=resolve([proposal],root,[metadata],MODEL)
            self.assertEqual(rows[0]['valor'],'120')
            output=root/'plantilla.xlsx';account={'id':'a','empresa':'Prueba'}
            with self.assertRaisesRegex(ValueError,'sin confirmar'):generate(output,account,'p',1,MODEL,mappings=rows)
            generate(output,account,'p',1,MODEL,mappings=[{**r,'estado':'confirmada'} for r in rows])
            wb=openpyxl.load_workbook(output)
            try:
                self.assertEqual(wb['Recursos']['C2'].value,120)
                self.assertIsNone(wb['Periodo']['B2'].value)
                self.assertEqual(wb['Procedencia']['G2'].value,'B2')
            finally:wb.close()
            with self.assertRaisesRegex(ValueError,'alternativas'):resolve([proposal,proposal],root,[metadata],MODEL)
            with self.assertRaisesRegex(ValueError,'número fuente'):resolve([{**proposal,'celda':'A2'}],root,[metadata],MODEL)

    def test_history_isolates_same_period_and_never_reuses_version(self):
        from app.nexobot.projects import save_run,history,load_run,next_version,save_version
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);source=root/'source.xlsx';source.write_bytes(b'original')
            result={'periodo':'2026-12','objetos':[]}
            save_run(root/'a','project',1,MODEL,source,result)
            save_run(root/'b','project',1,MODEL,source,{**result,'empresa':'b'})
            self.assertEqual(len(history(root/'a','project',1)),1)
            self.assertNotIn('empresa',load_run(root/'a','project',1,1)[2])
            save_version(root/'a',{'project':'project','version':4})
            self.assertEqual(next_version(root/'a','project',1),5)

    def test_network_failure_preserves_budget_and_context(self):
        with tempfile.TemporaryDirectory() as tmp:
            client=Client(tmp)
            with patch('app.nexobot.client.get_key',return_value='test'),patch('urllib.request.urlopen',side_effect=TimeoutError):
                with self.assertRaisesRegex(ValueError,'datos se conservan'):client.ask('Pregunta',{})
            self.assertEqual(client.usage(),0)
            self.assertIn('por confirmar',client.usage_text())

    def test_usage_cached_tokens_warning_and_month(self):
        from app.nexobot.storage import connection
        from datetime import datetime
        from io import BytesIO
        with tempfile.TemporaryDirectory() as tmp:
            client=Client(tmp)
            with connection(client.path) as c:
                c.execute('INSERT INTO consumo VALUES (?,?,?)',(datetime.now().strftime('%Y-%m'),4,'completado'))
                c.execute('INSERT INTO consumo VALUES (?,?,?)',('2000-01',100,'completado'))
            self.assertIn('80 %',client.usage_text());self.assertEqual(client.usage(),4)
            client.config['budget']=1
            payload={'status':'completed','usage':{'input_tokens':1000,'output_tokens':100,'input_tokens_details':{'cached_tokens':800}},'output':[{'content':[{'type':'output_text','text':'{"respuesta":"OK"}'}]}]}
            with patch('app.nexobot.client.get_key',return_value='test'),patch('urllib.request.urlopen',return_value=BytesIO(json.dumps(payload).encode())):
                self.assertEqual(client.ask('Pregunta',{},web=True)['respuesta'],'OK')
            self.assertAlmostEqual(client.usage(),4.00027)
            self.assertIn('superó',client.usage_text())

    def test_scenario_calculates_without_changing_original(self):
        from app.nexobot.scenarios import run
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);path=root/'input.xlsx';account={'id':'a','empresa':'Prueba'}
            generate(path,account,'p',1,MODEL)
            wb=openpyxl.load_workbook(path);wb['Periodo']['A2']='2026-12';wb['Periodo']['B2']='PEN'
            wb['Recursos']['C2']=120;wb['Inductores']['E4']=1;wb['Inductores']['E5']=3;wb['Objetos']['C2']=2;wb['Objetos']['C3']=3
            wb.save(path);wb.close();original=path.read_bytes()
            proposal={'supuestos':'Hipótesis: reducir 10 % el recurso manteniendo producción y repartos.',
                      'cambios':[{'tabla':'Recursos','elemento':'R','campo':'importe_reportado','variacion_porcentual':-10}]}
            result=run(path,root,account,'p',1,MODEL,proposal)
            self.assertEqual(float(result['comparacion'][0]['Costo escenario']),27)
            self.assertEqual(float(result['comparacion'][0]['Variación del costo']),-3)
            self.assertEqual(path.read_bytes(),original)
            self.assertEqual(result['resultado']['estado_resultados'][0]['Margen bruto'],'Incompleto')

    def test_compatible_chat_uses_active_consolidated_results(self):
        from app.ui.nexobot_panel import active_context
        from types import SimpleNamespace
        app=SimpleNamespace(analisis={'titulo':'Anual 2010','meses':[(2010,1),(2010,2)]},
                            resultados_actuales={(2010,1):{'dato':'No serializar claves de tuplas'}},
                            analisis_payload={'hoja':[{'codigo_producto':'X','costo_total_ot':100}],
                                              'estado':[{'margen_operativo':20,'rentabilidad_operativa':.2}]})
        context=active_context(app)
        json.dumps(context)
        self.assertEqual(context['hoja_costos'][0]['costo_total_ot'],100)
        self.assertEqual(context['estado_resultados'][0]['margen_bruto'],20)
        self.assertNotIn('margen_operativo',context['estado_resultados'][0])

    def test_login_ui(self):
        from app.ui.nexobot_app import NexoApp
        with tempfile.TemporaryDirectory() as tmp:
            app=NexoApp(tmp)
            try:
                app.accounts.register('Usuario','clave1234','Empresa','Industria alimentaria')
                app.fields['Usuario'].insert(0,'Usuario')
                app.fields['Contraseña'].insert(0,'clave1234')
                self.assertEqual(app.fields['Contraseña'].cget('show'),'•')
                app.fields['Contraseña'].master.toggle.invoke()
                self.assertEqual(app.fields['Contraseña'].cget('show'),'')
                with patch('app.ui.nexobot_app.messagebox.showerror',side_effect=AssertionError):
                    app.authenticate(False)
                classic=app.classic
                self.assertEqual(app.state(),'withdrawn')
                app.open_guide()
                guide=app.guide
                app.update()
                self.assertEqual(len(app.tabs.tabs()),2)
                self.assertGreater(app.tabs.winfo_width(),guide.winfo_width()*.5)
                message=app.chat.bubbles[-1]
                message.tag_add('sel','1.0','1.7')
                app.chat.copy_selection(message)
                self.assertEqual(app.clipboard_get(),'Empresa')
                self.assertEqual(str(message.cget('state')),'disabled')
                app.tk.call(guide.protocol('WM_DELETE_WINDOW'))
                self.assertEqual(guide.state(),'withdrawn')
                self.assertNotEqual(classic.state(),'withdrawn')
                app.open_guide()
                self.assertIs(app.classic,classic)
                self.assertIs(app.guide,guide)
                app.settings()
                import tkinter as tk
                from tkinter import ttk
                window=next(w for w in guide.winfo_children() if isinstance(w,tk.Toplevel))
                form=window.winfo_children()[0]
                entries=[w for w in form.winfo_children() if isinstance(w,ttk.Entry)]
                self.assertEqual(entries[0].get(),'gpt-5-mini')
                self.assertFalse(any('Clave' in str(w.cget('text')) for w in form.winfo_children() if isinstance(w,ttk.Label)))
                entries[1].delete(0,'end');entries[1].insert(0,'5')
                next(w for w in form.winfo_children() if isinstance(w,ttk.Button) and w.cget('text')=='Guardar').invoke()
                self.assertEqual(Client(app.accounts.root).config['budget'],5)
                app.logout();self.assertIsNone(app.account)
            finally:app.destroy()

    def test_period_selection_resets_on_logout_and_app_close(self):
        from tkinter import Toplevel, ttk
        from app import analisis_periodos as ap
        from app.ui.nexobot_app import NexoApp

        master = Path(__file__).resolve().parents[1] / 'data' / 'frenosa_datos_entrada_abc.xlsx'

        def login(app):
            app.fields['Usuario'].insert(0, 'Usuario')
            app.fields['Contraseña'].insert(0, 'clave1234')
            with patch('app.ui.nexobot_app.messagebox.showerror', side_effect=AssertionError):
                app.authenticate(False)
            return app.classic

        def restore_from_history(window):
            window.historial_button.invoke()
            history = next(widget for widget in window.winfo_children()
                           if isinstance(widget, Toplevel) and widget.title() == 'Historial de importaciones')
            body = history.winfo_children()[0]
            controls = [widget for frame in body.winfo_children() if isinstance(frame, ttk.Frame)
                        for widget in frame.winfo_children()]
            grid = next(widget for widget in controls if isinstance(widget, ttk.Treeview))
            grid.selection_set(grid.get_children())
            next(widget for widget in controls if isinstance(widget, ttk.Button)
                 and widget.cget('text') == 'Cargar en esta sesión').invoke()

        with tempfile.TemporaryDirectory() as tmp:
            app = NexoApp(tmp)
            try:
                app.accounts.register('Usuario', 'clave1234', 'Empresa', 'Industria')
                window = login(app)
                with patch('app.ui.flujo_periodos.messagebox.showinfo'), patch('app.ui.flujo_periodos.messagebox.showwarning'):
                    window.set_excel_paths([str(master)])
                    window.validate_excel()
                    window.import_excel()
                self.assertEqual(len(window.meses_cargados), 1)
                window.quitar_archivos()
                self.assertEqual(window.meses_cargados, [])
                self.assertEqual(len(ap.periodos_procesados(window.db_path)), 1)
                restore_from_history(window)
                self.assertEqual(len(window.meses_cargados), 1)
                app.logout()
                window = login(app)
                self.assertFalse(window.meses_cargados)
                self.assertEqual(str(window.period_combo.cget('state')), 'disabled')
                restore_from_history(window)
                self.assertTrue(window.meses_cargados)
            finally:
                app.close_session()

            reopened = NexoApp(tmp)
            try:
                window = login(reopened)
                self.assertFalse(window.meses_cargados)
                self.assertFalse(window.nexi_imports)
                self.assertEqual(window.excel_path.get(), '')
                self.assertEqual(len(ap.periodos_procesados(window.db_path)), 1)
            finally:
                reopened.destroy()

    def test_end_to_end_template_simulation_and_version(self):
        from app.ui.nexobot_app import NexoApp
        from types import SimpleNamespace
        from app.nexobot.projects import versions
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);app=NexoApp(root/'accounts');app.withdraw()
            try:
                account=app.accounts.register('Usuario','clave1234','Empresa','Servicios')
                app.account=account;app.folder=app.accounts.workspace(account);app.state_data=read_state(app.folder)
                app.state_data.update({'datos_confirmados':True,'fase':'modelo','model':copy.deepcopy(MODEL),'perfil_confirmado':{'empresa':'Empresa','sistema_actual':'Tradicional','moneda':'PEN','periodos':['2026-12'],'objetos':['Producto X','Producto Y'],'pendientes':[],'evidencias':[]}})
                app.workspace()
                with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=True):
                    app.confirm_model()
                    drain_ui(app)
                path=root/'fuente.xlsx'
                with patch('app.ui.nexobot_app.filedialog.asksaveasfilename',return_value=str(path)):
                    app.template();drain_ui(app)
                self.assertTrue(path.with_suffix('.png').exists());self.assertEqual(app.state_data['fase'],'listo')
                w=openpyxl.load_workbook(path);w['Recursos']['C2']=120;w['Inductores']['E4']=1;w['Inductores']['E5']=3;w['Objetos']['C2']=2;w['Objetos']['C3']=3;w.save(path);w.close()
                with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=True):
                    app.calculate(path);drain_ui(app)
                self.assertEqual(float(app.state_data['resultado']['objetos'][0]['Costo total']),30)
                app.results.select(1);app.update()
                self.assertEqual(app.module_picker.get(),'Datos · Recursos')
                # Simular el recurso mediante el mismo controlador que utiliza la tabla.
                tree=SimpleNamespace(identify=lambda *args:'cell',identify_row=lambda y:'2',identify_column=lambda x:'#3')
                with patch('app.ui.nexobot_app.simpledialog.askstring',return_value='240'):
                    app.edit_input(SimpleNamespace(x=1,y=1),tree,'Recursos',['id','nombre','importe_reportado','cantidad','costo_unitario'],('importe_reportado',))
                self.assertEqual(float(app.state_data['resultado']['objetos'][0]['Costo total']),60)
                self.assertEqual(app.module_picker.get(),'Datos · Recursos')
                app.restore_inputs();self.assertEqual(float(app.state_data['resultado']['objetos'][0]['Costo total']),30)
                self.assertEqual(len(versions(app.folder)),1)
                for name in ('fuente_a','fuente_b'):
                    other=root/(name+'.xlsx')
                    book=openpyxl.Workbook()
                    book.active.append(['campo', 'vacio'])
                    book.active.append([name, None])
                    book.save(other)
                    book.close()
                    app.attach([other])
                    drain_ui(app)
                    self.assertEqual([source['archivo'] for source in app.state_data['fuentes']],[other.name])
                    self.assertNotIn('resultado',app.state_data)
                    self.assertNotIn('model',app.state_data)
                from app.nexobot.conversation import compact_context
                serialized=json.dumps(compact_context(account,app.state_data,'consulta'))
                self.assertIn('fuente_b',serialized)
                self.assertNotIn('fuente_a',serialized)
                current=app.state_data['proceso']
                with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=True):
                    app.new_project()
                self.assertNotEqual(app.state_data['proceso'],current)
                self.assertFalse(app.state_data['fuentes'])
                self.assertEqual(len(app.state_data['mensajes']),1)
                self.assertEqual(len(versions(app.folder)),1)
            finally:app.destroy()

    def test_cancelled_request_cannot_publish_to_new_chat(self):
        from app.nexobot.requests import Requests
        first_started, old_can_finish, old_finished=Event(),Event(),Event()
        calls=[]
        requests=Requests()
        def old(request, publish):
            publish('obsoleto')
            first_started.set()
            old_can_finish.wait(2)
            old_finished.set()
            return 'obsoleto'
        requests.start(old, calls.append)
        self.assertTrue(first_started.wait(2))
        self.assertTrue(requests.cancel())
        requests.start(lambda _request,publish:'vigente',calls.append)
        old_can_finish.set()
        self.assertTrue(old_finished.wait(2))
        deadline=monotonic()+2
        while requests.current and monotonic()<deadline:
            requests.drain(calls.append,lambda callback,value,error,_time:callback(error or value))
            sleep(.01)
        self.assertEqual(calls,['vigente'])

    def test_streaming_json_and_usage(self):
        from io import BytesIO
        reply={'respuesta':'Uno.\nDos','modelo_json':'','perfil_json':'','datos_json':'',
               'escenario_json':'','pendientes':[],'alternativas':[]}
        raw=json.dumps(reply)
        cut=raw.index('\\n')+1
        completed={'status':'completed','usage':{'input_tokens':15,'output_tokens':10},
                   'output':[{'type':'message','content':[{'type':'output_text','text':raw}]}]}
        events=[{'type':'response.output_text.delta','delta':part} for part in (raw[:cut],raw[cut:])]
        events.append({'type':'response.completed','response':completed})
        stream=BytesIO(''.join('data: '+json.dumps(event)+'\n\n' for event in events).encode())
        with tempfile.TemporaryDirectory() as tmp:
            client=Client(tmp)
            previews=[]
            with patch('app.nexobot.client.get_key',return_value='simulada'),patch('urllib.request.urlopen',return_value=stream) as network:
                actual=client.ask('pregunta',{},purpose='consulta',on_partial=previews.append)
            self.assertEqual(previews,['Uno.','Uno.\nDos'])
            self.assertEqual(actual,reply)
            self.assertTrue(json.loads(network.call_args.args[0].data)['stream'])
            self.assertGreater(client.usage(),0)
            metrics=(Path(tmp)/'rendimiento_nexobot.jsonl').read_text()
            self.assertIn('primer_fragmento',metrics)
            self.assertNotIn('pregunta',metrics)

    def test_local_choices_and_sector_suggestions(self):
        from app.nexobot.conversation import affirmative, selected_option
        from app.nexobot.sectors import general_sector, suggestions
        options=[{'label':'Costeo directo'},{'label':'Costeo por procesos'},{'label':'Costeo por centros'}]
        self.assertEqual([selected_option(q,options) for q in
                          ['1','Opción 2.','Elijo la tercera opción','Prefiero el costeo por procesos']],
                         [0,1,2,1])
        self.assertEqual(selected_option('Opción 2.',[]),-1)
        self.assertTrue(affirmative('Sí, confirmo'))
        self.assertFalse(affirmative('No acepto'))
        self.assertIn('Industria alimentaria',suggestions('ALIMÉN'))
        self.assertEqual(suggestions('MANU')[0],'Manufactura')
        self.assertEqual(general_sector('Industria alimentaria'),'Manufactura')

    def test_vertical_profile_and_repeated_object_headers(self):
        from app.nexobot.source_profile import ProfileReader
        reader=ProfileReader('perfil.xlsx')
        reader.start('Datos de la empresa')
        for number,row in enumerate([('Campo','Valor'),('Razón social','Taller Norte'),
                ('Actividad principal','Fabricación'),('Sistema de costeo','ABC por productos'),
                ('Divisa','Soles'),('Periodo de costeo','Febrero de 2025')],1):
            reader.add_row(number,row)
        reader.start('Objetos de Costo')
        for number,row in enumerate([('Objeto de costo','Tipo de objeto'),('A','Producto'),
                (None,None),('Objeto de costo','Tipo de objeto'),('B','Producto'),
                ('Total general',2)],1):
            reader.add_row(number,row)
        profile=reader.profile()
        self.assertEqual((profile['empresa'],profile['moneda'],profile['periodos']),
                         ('Taller Norte','PEN',['2025-02']))
        self.assertEqual(profile['objetos'],['A','B'])
        self.assertTrue(any('B2 (Razón social)' in evidence for evidence in profile['evidencias']))
        reader.start('Empresa')
        reader.add_row(1,('Empresa','Moneda'))
        reader.add_row(2,('Otra empresa','USD'))
        conflicts=reader.profile()['conflictos']
        self.assertEqual(len(conflicts),2)
        self.assertTrue(any('Otra empresa' in item for item in conflicts))

    def test_numbered_api_options_are_clean_and_unique(self):
        from app.nexobot.conversation import clean_options, selected_option
        options=clean_options(['1) Directa','2. 2) Modelo 1','Modelo 1','3) Con centros'])
        self.assertEqual([(option['numero'],option['label']) for option in options],
                         [(1,'Directa'),(2,'Modelo 1'),(3,'Con centros')])
        self.assertEqual(selected_option('opción 2',options),1)

    def test_pluxtec_profile_to_template_preserves_state_on_remote_error(self):
        from io import BytesIO
        from app.nexobot.guided import ROUTES, audit_template
        from app.nexobot.conversation import compact_context
        from app.ui.nexobot_app import NexoApp
        from app.ui.nexobot_estimates import EstimateReview
        bundled=next(Path('data').rglob('Fuente_PLUXTEC_Junio_2019.xlsx'))
        path=Path(os.environ.get('NEXOCOST_PLUXTEC_FIXTURE',bundled))
        second=next(Path('data').rglob('Fuente_Comercial_Luzy_2019.xlsx'))
        with tempfile.TemporaryDirectory() as tmp:
            app=NexoApp(Path(tmp)/'accounts');app.withdraw()
            try:
                app.account=app.accounts.register('Ana','clave1234','PLUXTEC SRL','Servicios de marketing digital y diseño web')
                app.folder=app.accounts.workspace(app.account)
                app.state_data=read_state(app.folder)
                app.workspace()
                with patch.object(app.client,'ask',side_effect=AssertionError('El flujo local no requiere la API')) as api:
                    app.attach((path,))
                    drain_ui(app)
                    profile=app.state_data['perfil_propuesto']
                    self.assertEqual((profile['empresa'],profile['rubro'],profile['moneda'],profile['periodos']),
                                     ('PLUXTEC SRL','Marketing digital y diseño web','PEN',['2019-06']))
                    self.assertEqual((profile['sistema_actual'],len(profile['objetos'])),
                                     ('Costeo por órdenes de servicio',14))
                    self.assertTrue(any('Empresa!D2 (Moneda)' in item for item in profile['evidencias']))
                    app.confirm_sources(confirmed=True)
                    self.assertEqual(app.state_data['ruta_recomendada'],tuple(ROUTES)[2])
                    self.assertEqual([o['numero'] for o in app.state_data['alternativas']],[1,2,3])
                    app.question.insert('1.0','opción 2')
                    app.send()
                    api.assert_not_called()
                model=app.state_data['model']
                self.assertEqual(model['name'],tuple(ROUTES)[1])
                self.assertEqual(app.state_data['fase'],'modelo_validacion')
                self.assertTrue(app.diagram.find_all())
                self.assertEqual(sum(node['type']=='OC' for node in model['nodes']),14)
                self.assertEqual(sum(edge['unit']=='horas' for edge in model['edges']),28)
                view=app.diagram_view
                app.update()
                self.assertTrue(view.summary)
                self.assertLess(len(view.edge_items),len(model['edges']))
                view.toggle()
                self.assertEqual(len(view.edge_items),len(model['edges']))
                self.assertEqual({(a,b) for _,a,b,_ in view.edge_items},
                                 {(edge['source'],edge['target']) for edge in model['edges']})
                view.scale(1.25)
                self.assertGreater(view.zoom,1)
                view.fit()
                self.assertGreater(view.zoom,0)
                self.assertLessEqual(view.zoom*view.height(),view.canvas.winfo_height()+1)
                first=model['edges'][0]['source']
                view.select(first)
                selected=[item for item,a,b,_ in view.edge_items if first in (a,b)]
                other=[item for item,a,b,_ in view.edge_items if first not in (a,b)]
                self.assertNotEqual(view.canvas.itemcget(selected[0],'fill'),view.canvas.itemcget(other[0],'fill'))
                view.clear_selection()
                self.assertIsNone(view.selected)
                view.enlarge()
                app.update()
                self.assertTrue(view.popup.winfo_exists())
                view.popup.destroy()
                snapshot=copy.deepcopy({key:app.state_data[key] for key in
                    ('archivo_activo','perfil_confirmado','ruta_seleccionada','model','fase')})
                events=[{'type':'response.output_text.delta','delta':'{"respuesta":"parcial'},
                        {'type':'response.incomplete','response':{'status':'incomplete',
                         'incomplete_details':{'reason':'max_output_tokens'},
                         'usage':{'input_tokens':30,'output_tokens':4000,'output_tokens_details':{'reasoning_tokens':3900}}}}]
                stream=BytesIO(''.join('data: '+json.dumps(event)+'\n\n' for event in events).encode())
                with patch('app.nexobot.client.get_key',return_value='falsa'),patch('urllib.request.urlopen',return_value=stream):
                    app.interpret_sources()
                    drain_ui(app)
                last=app.state_data['mensajes'][-1]['text']
                self.assertIn('límite de salida',last)
                self.assertIn('reintentar',last)
                self.assertEqual({key:app.state_data[key] for key in snapshot},snapshot)
                self.assertIn('max_output_tokens',(app.accounts.root/'rendimiento_nexobot.jsonl').read_text(encoding='utf-8'))
                with patch.object(app.client,'ask',side_effect=AssertionError('La consulta de error es local')) as api:
                    app.question.insert('1.0','¿Cuál era el error?')
                    app.send()
                    api.assert_not_called()
                    self.assertIn('límite de salida',app.state_data['mensajes'][-1]['text'])
                malformed={'respuesta':'Posible perfil','perfil_json':{'empresa':'Otra','sistema_actual':'ABC',
                           'moneda':'USD','periodos':[],'objetos':[],'pendientes':[],'evidencias':'Empresa!A2'}}
                with patch.object(app.client,'ask',return_value=malformed) as api:
                    app.question.insert('1.0','reintentar')
                    app.send()
                    drain_ui(app)
                    self.assertEqual(api.call_args.kwargs['purpose'],'perfil')
                self.assertEqual({key:app.state_data[key] for key in snapshot},snapshot)
                self.assertNotIn('La interpretación necesita una lista de evidencias',app.state_data['mensajes'][-1]['text'])
                final=Path(tmp)/'validacion.xlsx'
                with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=True), \
                     patch('app.ui.nexobot_app.filedialog.asksaveasfilename',return_value=str(final)) as save:
                    app.confirm_model(confirmed=True)
                    drain_ui(app,timeout=18)
                    self.assertEqual(app.state_data['fase'],'plantilla_revision')
                    self.assertFalse(final.exists())
                    plan=app.state_data['plan_plantilla']
                    self.assertTrue(plan['groups'])
                    app.question.insert('1.0','opción 2')
                    app.send()
                    app.update()
                    review=next(window for window in app.guide.winfo_children() if isinstance(window,EstimateReview))
                    self.assertTrue(review.editing)
                    item=next(iter(review.row_map))
                    review.tree.selection_set(item)
                    row,_=review.row_map[item]
                    with patch('app.ui.nexobot_estimates.simpledialog.askstring',return_value=row['valor']) as edit:
                        review.change_value()
                        edit.assert_called_once()
                    with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=False):
                        review.approve()
                    self.assertFalse(final.exists())
                    self.assertFalse(app.state_data.get('estimaciones_plantilla'))
                    review.approve()
                    drain_ui(app,timeout=18)
                    self.assertEqual(save.call_args.kwargs['initialfile'],'Plantilla_Final_PLUXTEC_SRL_Junio_2019.xlsx')
                self.assertEqual(app.state_data['fase'],'listo')
                book=openpyxl.load_workbook(final,read_only=True)
                try:
                    self.assertEqual([book['Periodo'][key].value for key in ('A2','B2')],['2019-06','PEN'])
                    order=next(r for r in book['Objetos'].values if r[1]=='OS01')
                    self.assertEqual(order[2:4],(1,1210))
                    sources=list(book['Procedencia'].values)[1:]
                    self.assertTrue(any('Horas_Centros_OS' in row[-2] for row in sources))
                    self.assertFalse(any('ER_Entradas' in row[-2] for row in sources))
                    assumptions=list(book['Supuestos ABC'].values)
                    self.assertEqual(len(assumptions)-1,len(app.state_data['estimaciones_plantilla']))
                    self.assertTrue(all(row[4] and row[6] and row[7] for row in assumptions[1:]))
                    self.assertIn('Actividades',book.sheetnames)
                    self.assertEqual(book['Recursos']['D2'].fill.fgColor.rgb[-6:],'EDF0F3')
                    fill_colors={cell.fill.fgColor.rgb[-6:] for cell in (
                        row[4] for row in book['Inductores'].iter_rows(min_row=2) if row[4].value is not None)}
                    self.assertTrue({'DDF3E4','FFF0B3'}<=fill_colors)
                    if profile['datos_fuente'].get('reparto'):
                        telephone=next(r for r in book['Recursos'].values if r[1]=='Teléfono')
                        self.assertEqual(telephone[2],20)
                finally:
                    book.close()
                _,missing,_,_=audit_template(final,app.account,app.state_data['project'],app.state_data['version'])
                if profile['datos_fuente'].get('reparto'):
                    self.assertFalse(missing)
                else:
                    self.assertTrue(all(sheet in ('Recursos','Inductores') for sheet,_,_ in missing))
                app.attach((second,))
                drain_ui(app)
                self.assertNotIn('model',app.state_data)
                self.assertNotIn('operacion_remota',app.state_data)
                new_profile=app.state_data['perfil_propuesto']
                self.assertEqual(new_profile['empresa'],'Comercial Luzy SRL')
                self.assertNotIn('PLUXTEC',json.dumps(compact_context(app.account,app.state_data,'perfil')['fuentes']))
                with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=False) as decision:
                    app.confirm_sources(confirmed=True)
                    self.assertEqual(decision.call_args.args[0],'Empresa del Excel')
                self.assertFalse(app.state_data.get('datos_confirmados'))
            finally:
                app.destroy()

    def test_template_distinguishes_alternatives_and_validates_allocations(self):
        from decimal import Decimal
        from app.nexobot.template_plan import entry_report, filename, fraction, split_alternatives, validate_distributions
        profile={'moneda':'PEN','periodos':['2025']}
        rows=[{'tabla':'Recursos','elemento':'R','campo':'importe_reportado','valor':'120'},
              {'tabla':'Objetos','elemento':'X','campo':'cantidad','valor':'2'},
              *[{'tabla':'Objetos','elemento':'X','campo':field,'valor':value}
                for field,value in (('cantidad_vendida','1'),('inventario_inicial_cantidad','0'),('inventario_inicial_valor','0'))]]
        report=entry_report(MODEL,profile,rows)
        self.assertEqual(report['status'][('Recursos','R','cantidad')],'opcional')
        self.assertEqual(report['status'][('Recursos','R','costo_unitario')],'opcional')
        self.assertEqual(report['status'][('Objetos','X','costo_ventas_reportado')],'opcional')
        self.assertEqual(report['status'][('Objetos','Y','cantidad')],'pendiente')
        partial=rows+[{'tabla':'Recursos','elemento':'R','campo':'cantidad','valor':'9'},
                      {'tabla':'Objetos','elemento':'Y','campo':'cantidad_vendida','valor':'8'}]
        _,references=split_alternatives(partial)
        self.assertEqual({row['valor'] for row in references},{'8','9'})
        self.assertEqual(filename('Frenosa:', '2026-01'),'Plantilla_Final_FRENOSA_Enero_2026.xlsx')
        self.assertEqual(filename('ROMASA', '2025'),'Plantilla_Final_ROMASA_2025.xlsx')
        values=fraction(list(map(Decimal,(1,1,1,0))))
        self.assertEqual(sum(values), Decimal(1))
        self.assertEqual(values[-1], Decimal(0))
        model=copy.deepcopy(MODEL)
        for edge in model['edges'][-2:]:
            edge.update(method='percentage',unit='')
        split=[{'tabla':'Inductores','elemento':f'A → {target}','campo':'valor','valor':value}
               for target,value in (('X','0.6'),('Y','0.4'))]
        validate_distributions(model,split)
        split[-1]['valor']='0.3'
        with self.assertRaisesRegex(ValueError,'100 %'):
            validate_distributions(model,split)


if __name__=='__main__':unittest.main()
