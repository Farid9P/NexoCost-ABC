import copy
import json
import tempfile
import unittest
import urllib.error
from pathlib import Path
from unittest.mock import patch
import openpyxl
from app.nexobot.accounts import Accounts,read_state,save_state
from app.nexobot.model import calculate,validate_model
from app.nexobot.templates import generate,load_and_calculate
from app.nexobot.sources import inspect_excel
from app.nexobot.client import Client


MODEL={'name':'Centros','nodes':[{'id':'R','name':'Energía','type':'EC'},{'id':'C','name':'Planta','type':'CA'},{'id':'A','name':'Preparar','type':'AC'},{'id':'X','name':'Producto X','type':'OC'},{'id':'Y','name':'Producto Y','type':'OC'}], 'edges':[{'source':'R','target':'C','method':'direct','unit':''},{'source':'C','target':'A','method':'direct','unit':''},{'source':'A','target':'X','method':'quantity','unit':'horas'},{'source':'A','target':'Y','method':'quantity','unit':'horas'}]}


class TestNexoBot(unittest.TestCase):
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
        paths=list(Path('data/Otras fuentas de otras empresas').glob('*.xlsx'))
        self.assertEqual(len(paths),4)
        for path in paths:
            result=inspect_excel(path)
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
            app=NexoApp(tmp);app.withdraw()
            try:
                app.account=app.accounts.register('Usuario','clave1234','Empresa','Servicios')
                app.folder=app.accounts.workspace(app.account);app.state_data=read_state(app.folder)
                app.workspace();app.draw(MODEL);app.update()
                self.assertEqual(len(app.tabs.tabs()),2)
                app.deiconify();app.update()
                self.assertGreater(app.tabs.winfo_width(),app.winfo_width()*.5)
                self.assertLess(app.tabs.winfo_width(),app.winfo_width()*.8)
                app.settings()
                import tkinter as tk
                from tkinter import ttk
                window=next(w for w in app.winfo_children() if isinstance(w,tk.Toplevel))
                entries=[w for w in window.winfo_children() if isinstance(w,ttk.Entry)]
                self.assertEqual(len(entries),1)
                self.assertFalse(any('Clave' in str(w.cget('text')) for w in window.winfo_children() if isinstance(w,ttk.Label)))
                entries[0].delete(0,'end');entries[0].insert(0,'5')
                next(w for w in window.winfo_children() if isinstance(w,ttk.Button) and w.cget('text')=='Guardar').invoke()
                self.assertEqual(Client(app.accounts.root).config['budget'],5)
                app.logout();self.assertIsNone(app.account)
            finally:app.destroy()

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
                with patch('app.ui.nexobot_app.messagebox.askyesno',return_value=True):app.confirm_model()
                path=root/'fuente.xlsx'
                with patch('app.ui.nexobot_app.filedialog.asksaveasfilename',return_value=str(path)):app.template()
                self.assertTrue(path.with_suffix('.png').exists());self.assertEqual(app.state_data['fase'],'listo')
                w=openpyxl.load_workbook(path);w['Recursos']['C2']=120;w['Inductores']['E4']=1;w['Inductores']['E5']=3;w['Objetos']['C2']=2;w['Objetos']['C3']=3;w.save(path);w.close()
                with patch('app.ui.nexobot_app.filedialog.askopenfilename',return_value=str(path)):app.calculate()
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
                app.new_version();self.assertEqual(app.state_data['version'],2);self.assertNotIn('entrada_actual',app.state_data)
            finally:app.destroy()


if __name__=='__main__':unittest.main()
