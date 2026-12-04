"""Acceso local y preparación guiada de proyectos ABC."""
import json
from hashlib import sha256
from io import BytesIO
from time import perf_counter
import uuid
import tkinter as tk
from pathlib import Path
from tkinter import ttk, filedialog, messagebox, simpledialog
import openpyxl
from ..nexobot.accounts import Accounts, read_preparation, read_state, save_state, migrate_legacy, purge_old_conversations
from ..nexobot.client import Client
from ..nexobot.model import validate_model
from ..nexobot.source_profile import READING_VERSION
from ..nexobot.sources import cached_interpretation, inspect_workbook, remember_interpretation
from ..nexobot.requests import Requests, measure
from ..nexobot.conversation import affirmative, clean_options, compact_context, fresh_state, normalized, selected_option
from ..nexobot.templates import generate, load_and_calculate
from ..nexobot import guided
from .nexobot_chat import ChatView, timestamp
from .nexocost_login import build_login


try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    BaseWindow=TkinterDnD.Tk
except ImportError:
    BaseWindow=tk.Tk
    DND_FILES=None


class NexoApp(BaseWindow):
    def __init__(self,root=None):
        super().__init__()
        self.title('Sistema ABC · NexoBot');self.geometry('1180x800');self.minsize(900,650)
        self.configure(bg='#F0FDFA')
        style=ttk.Style(self);style.theme_use('clam')
        style.configure('TFrame',background='#F0FDFA')
        style.configure('TLabel',background='#F0FDFA',foreground='#123B46',font=('Segoe UI',10))
        style.configure('TButton',padding=(10,7),background='#CCFBF1',foreground='#134E4A')
        style.map('TButton',background=[('active','#99F6E4')])
        style.configure('TNotebook',background='#E0F2F1')
        style.configure('TNotebook.Tab',padding=(10,7))
        style.layout('Modules.TNotebook.Tab',[])
        style.configure('Treeview',rowheight=29,font=('Segoe UI',10))
        self.accounts=Accounts(root)
        self.client=Client(self.accounts.root)
        self.account=None
        self.classic=None
        self.guide=None
        self.requests=Requests()
        self.remote_callback=None
        self.protocol('WM_DELETE_WINDOW',self.close_session)
        self.poll_timer=self.after(50,self.poll)
        self.login_screen()

    def destroy(self):
        self.stop_audio()
        self.requests.cancel()
        if self.poll_timer is not None:
            self.after_cancel(self.poll_timer)
            self.poll_timer=None
        super().destroy()

    def clear(self):
        for child in self.winfo_children():
            if child is not self.classic:
                child.destroy()

    @property
    def busy(self):
        return self.requests.current is not None

    def close_session(self):
        if self.account:self.persist()
        self.destroy()

    def login_screen(self):
        self.clear();self.account=None
        self.title('NEXO-COST · Sistema ABC de Costeo')
        self.fields=build_login(self,self.authenticate)

    def authenticate(self,register):
        try:
            name=self.fields['Usuario'].get();password=self.fields['Contraseña'].get()
            self.account=(self.accounts.register(name,password,self.fields['Empresa'].get(),self.fields['Rubro'].get()) if register else self.accounts.login(name,password))
            self.folder = self.accounts.workspace(self.account)
            purge_old_conversations(self.folder)
            self.state_data = read_state(self.folder)
            self.legacy()
            self.clear()
        except Exception as exc:messagebox.showerror('Acceso',str(exc),parent=(self.guide or self))

    def persist(self):save_state(self.folder,self.state_data)

    def workspace(self):
        self.requests.cancel()
        if self.guide is None:
            self.guide=tk.Toplevel(self.classic or self)
            self.guide.title('NEXO-COST · Preparar costeo con Nexi')
            self.guide.geometry('1180x790')
            self.guide.minsize(900,650)
            self.guide.protocol('WM_DELETE_WINDOW',self.close_guide)
        for child in self.guide.winfo_children():
            child.destroy()
        self.state_data.setdefault('proceso',uuid.uuid4().hex)
        header=ttk.Frame(self.guide,padding=12);header.pack(fill='x')
        ttk.Label(header,text=f'Bienvenido, {self.account["nombre"]} · {self.account["empresa"]}',font=('Segoe UI',14,'bold')).pack(side='left')
        ttk.Button(header,text='Cerrar sesión',command=self.logout).pack(side='right')
        ttk.Button(header,text='Configuración IA',command=self.settings).pack(side='right',padx=8)
        ttk.Button(header,text='Pantalla clásica',command=self.legacy).pack(side='right')
        ttk.Button(header,text='Nuevo costeo',command=self.new_project).pack(side='right',padx=8)
        body=ttk.PanedWindow(self.guide,orient='horizontal');body.pack(fill='both',expand=True,padx=12,pady=8)
        def initial_split(event):
            if event.width>500 and len(body.panes())>1 and not getattr(body,'split_ready',False):
                body.sashpos(0,int(event.width*.64))
                body.split_ready=True
        body.bind('<Configure>',initial_split)
        workspace=ttk.Frame(body,width=740);workspace.pack_propagate(False);body.add(workspace,weight=3)
        self.tabs=ttk.Notebook(workspace);self.tabs.pack(fill='both',expand=True)
        sidebar=ttk.Frame(body,padding=10,width=370);sidebar.pack_propagate(False);body.add(sidebar,weight=2)
        prep=ttk.Frame(self.tabs,padding=12);self.tabs.add(prep,text='Llenar y validar datos de la empresa')
        controls=ttk.Frame(prep);controls.pack(fill='x')
        actions=[('Descargar ficha',self.intake),('Confirmar datos',self.confirm_sources),('Corregir perfil',self.edit_profile),
                 ('Adjuntar imagen',self.image),('Confirmar modelo',self.confirm_model),
                 ('Guardar plantilla final',self.template),('Continuar',self.continue_project)]
        for i,(text,fn) in enumerate(actions):
            ttk.Button(controls,text=text,command=lambda f=fn:self.guard(f)).grid(row=i//3,column=i%3,padx=3,pady=3,sticky='ew')
        for column in range(3):
            controls.columnconfigure(column,weight=1)
        selection=ttk.Frame(prep);selection.pack(fill='x',pady=(8,0))
        ttk.Label(selection,text='Modelo de costeo').pack(side='left',padx=(0,8))
        self.route=ttk.Combobox(selection,values=tuple(guided.ROUTES),state='readonly')
        self.route.pack(side='left',fill='x',expand=True)
        self.route.set(self.state_data.get('ruta_seleccionada') or self.state_data.get('ruta_recomendada',''))
        ttk.Button(selection,text='Preparar',command=lambda:self.guard(self.model_one)).pack(side='left',padx=(6,0))
        if DND_FILES:
            prep.drop_target_register(DND_FILES)
            prep.dnd_bind('<<Drop>>',lambda e:self.guard(lambda:self.attach(self.tk.splitlist(e.data)),replace=True))
        from .nexobot_diagram import DiagramView
        self.diagram_view=DiagramView(prep)
        self.diagram_view.pack(fill='both',expand=True,pady=8)
        self.diagram=self.diagram_view.canvas
        self.chat=ChatView(sidebar,self.send,lambda:self.guard(self.attach,replace=True),
                           self.state_data.get('voz',False),self.save_voice,self.stop_analysis,
                           transcribe=self.client.transcribe,
                           on_dictation_done=lambda: self.status.configure(text=self.client.usage_text()))
        if DND_FILES:
            self.chat.canvas.drop_target_register(DND_FILES)
            self.chat.canvas.dnd_bind('<<Drop>>',lambda e:self.guard(lambda:self.attach(self.tk.splitlist(e.data)),replace=True))
        self.chat.pack(fill='both',expand=True)
        self.question=self.chat.entry
        for m in self.state_data['mensajes']:
            self.append(m['role'],m['text'],False,m.get('hora'))
        if not self.state_data['mensajes']:
            self.welcome()
        tools=ttk.Frame(sidebar);tools.pack(fill='x',pady=4)
        ttk.Button(tools,text='Interpretar Excel',command=lambda:self.guard(self.interpret_sources)).pack(side='left')
        ttk.Button(tools,text='Buscar empresa',command=lambda:self.send(web=True)).pack(side='left')
        ttk.Button(tools,text='Revisar relaciones',command=lambda:self.guard(self.edit_relations)).pack(side='left')
        ttk.Button(tools,text='Revisar escenario',command=lambda:self.guard(self.scenario)).pack(side='left')
        self.status=ttk.Label(sidebar,text=self.client.usage_text(),wraplength=340);self.status.pack(anchor='w')
        self.work=ttk.Frame(self.tabs,padding=12);self.tabs.add(self.work,text='Resultados del proyecto')
        toolbar=ttk.Frame(self.work);toolbar.pack(fill='x')
        for index,(text,fn) in enumerate([('Cargar plantilla y calcular',self.choose_template),('Modelo 1 compatible',self.legacy),('Migrar base anterior',self.migrate),('Nueva versión del modelo',self.new_version),('Exportar Excel',lambda:self.export('xlsx')),('Exportar Word',lambda:self.export('docx')),('Abrir proyecto o versión',self.open_version),('Historial de periodos',self.open_history),('Restablecer entradas',self.restore_inputs)]):
            ttk.Button(toolbar,text=text,command=lambda f=fn:self.guard(f)).grid(row=index//3,column=index%3,padx=3,pady=4,sticky='ew')
        for col in range(3):toolbar.columnconfigure(col,weight=1)
        navigation=ttk.Frame(self.work);navigation.pack(fill='x',pady=(10,0))
        ttk.Label(navigation,text='Ir al módulo:').pack(side='left',padx=(0,8))
        self.module_picker=ttk.Combobox(navigation,state='readonly',width=36);self.module_picker.pack(side='left',fill='x',expand=True)
        self.results=ttk.Notebook(self.work,style='Modules.TNotebook');self.results.pack(fill='both',expand=True,pady=8)
        self.module_picker.bind('<<ComboboxSelected>>',lambda e:self.results.select(self.module_picker.current()))
        self.results.bind('<<NotebookTabChanged>>',lambda e:self.sync_modules())
        if self.state_data.get('model'):self.draw(self.state_data['model'])
        if self.state_data.get('fase')=='listo':self.tabs.select(self.work)
        if self.state_data.get('resultado'):self.show_results(self.state_data['resultado'])

    def welcome(self):
        rubro, examples=guided.sector(self.account['tipo'])
        self.append('NexoBot',f'{self.account["empresa"]} · Rubro según el registro: {self.account["tipo"]}.\n\n'
                    f'Revisaré {examples} para recomendar una ruta de costeo ({rubro}).\n\n'
                    'Descargue y adjunte la ficha de empresa, o adjunte un Excel que ya contenga esa información.')

    def guard(self,fn,replace=False):
        if self.busy and not replace:return messagebox.showinfo('NexoBot','Espere a que termine el análisis.',parent=self.guide)
        try:fn()
        except Exception as exc:
            self.state_data['ultimo_error']=str(exc);self.persist()
            self.append('Aplicación',str(exc)+' Puede pedir a NexoBot que explique este error.')
            messagebox.showerror('Revisar datos',str(exc),parent=self.guide)

    def save_voice(self,value):
        self.state_data['voz']=value
        self.persist()

    def append(self,role,text,save=True,hour=None):
        label=self.account['nombre'] if role=='Usuario' else role
        hour=hour or (timestamp() if save else None)
        self.chat.append(role,text,label,hour,announce=save)
        if save:
            self.state_data['mensajes'].append({'role':role,'text':text,'hora':hour})
            self.persist()

    def background(self,fn,callback,stage='Analizando'):
        self.chat.working(stage)
        self.requests.start(fn,callback)

    def poll(self):
        self.poll_timer=None
        try:
            self.requests.drain(self.publish_progress,self.finish_request)
        finally:
            self.poll_timer=self.after(50 if self.busy else 120,self.poll)

    def publish_progress(self,value):
        if isinstance(value,dict):
            self.chat.working(value['etapa'])
        else:
            self.chat.preview(value)

    def finish_request(self,callback,value,error,started):
        self.chat.working()
        presented=perf_counter()
        remote=callback is self.remote_callback
        if remote:
            self.remote_callback=None
        try:
            if error:
                raise ValueError(error)
            callback(value)
            if remote:
                self.state_data.pop('operacion_remota',None)
                self.state_data.pop('ultimo_error_remoto',None)
                self.persist()
        except Exception as exc:
            hint='\n\nEl perfil, el archivo y el modelo se conservan. Escriba «reintentar» para repetir solo esta consulta.' if remote else ''
            if remote:
                self.state_data['ultimo_error_remoto']=str(exc)
            self.append('NexoBot',str(exc)+hint)
        finally:
            measure(self.accounts.root,'presentacion',presented)
            measure(self.accounts.root,'solicitud',started)

    def stop_analysis(self,announce=True):
        if self.requests.cancel():
            if self.remote_callback:
                self.remote_callback=None
                self.state_data.pop('operacion_remota',None)
            self.chat.working()
            if announce:
                self.append('NexoBot','Análisis detenido por el usuario')

    def intake(self):
        path=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile='Ficha_empresa_ABC.xlsx',parent=(self.guide or self))
        if path:
            guided.write_intake(path,self.account)
            self.append('NexoBot','La ficha está lista. Complete los datos del periodo y las listas correspondientes a su actividad.\n\nAdjunte la ficha completada y le indicaré qué datos están listos y cuáles faltan.')

    def attach(self,paths=None,*,calculate=False):
        paths=paths or filedialog.askopenfilenames(filetypes=[('Excel','*.xlsx')],parent=self.guide)
        if not paths:return
        self.stop_analysis(announce=False)
        previous=self.state_data
        contract=previous.get('contrato_pendiente')
        if previous['fase']=='listo':
            contract={key:previous[key] for key in ('project','version','model','plantilla') if key in previous}
        paths=tuple(Path(path) for path in paths)
        root, folder, account=self.accounts.root,self.folder,self.account

        def done(payload):
            kind, value = payload
            if kind=='final':
                review,data=value
                directory=folder/contract['project']/str(contract['version'])/'plantillas'
                directory.mkdir(parents=True,exist_ok=True)
                digest=sha256(data).hexdigest()
                target=directory/(digest+'.xlsx')
                if not target.exists():
                    temp=directory/(uuid.uuid4().hex+'.tmp')
                    try:
                        temp.write_bytes(data)
                        temp.replace(target)
                    finally:
                        temp.unlink(missing_ok=True)
                self.state_data.update(contract)
                self.state_data.pop('contrato_pendiente',None)
                self.state_data['fase']='listo'
                self.state_data['plantilla_editada']={'archivo':paths[0].name,'sha256':digest}
                self.persist()
                self.review_template(paths[0],review,data,calculate=calculate)
                return
            if kind!='clásico' and previous.get('fuentes') and (
                    value[0]['sha256']==previous['fuentes'][-1]['sha256']):
                self.append('NexoBot','Este Excel es la fuente del costeo abierto. Se conservan el periodo, el modelo y los supuestos.')
                return
            self.state_data=fresh_state(previous,same_costing=True)
            self.state_data['mensajes']=previous['mensajes']
            self.state_data['context_start']=len(previous['mensajes'])
            self.chat.clear_draft()
            self.route.set('')
            self.diagram_view.set_model(None)
            for page in self.results.tabs():
                self.results.nametowidget(page).destroy()
            self.sync_modules()
            self.tabs.select(0)
            self.state_data['archivo_activo']=paths[-1].name
            self.persist()
            if kind=='clásico':
                self.append('NexoBot','Identifiqué un Excel maestro del Modelo 1 compatible.\n\nEn la pantalla clásica, pulse Validar estructura. Después podrá importar a SQLite y ejecutar el costeo.')
                self.legacy()
                self.classic.show_home_screen()
                self.classic.set_excel_paths([str(path) for path in paths])
                return
            if len(paths)>1:
                self.append('NexoBot',f'El archivo activo para la guía es {paths[-1].name}, el último de la selección.')
            source,profile=value
            self.state_data['fuentes']=[source]
            new_company=(profile or source.get('perfil_local') or {}).get('empresa')
            old_company=(previous.get('perfil_confirmado') or {}).get('empresa')
            same_company=(not new_company and not old_company or
                          bool(new_company and old_company and normalized(new_company)==normalized(old_company)))
            if same_company and contract and contract.get('project'):
                from ..nexobot.projects import next_version
                self.state_data['project']=contract['project']
                self.state_data['version']=next_version(folder,contract['project'],contract.get('version',1))
            elif same_company and previous.get('project'):
                self.state_data['project']=previous['project']
                self.state_data['version']=previous.get('version',1)
            self.state_data['perfil_propuesto']=profile or guided.summarize_sources([source],account)
            source.pop('perfil_local',None)
            self.persist()
            self.show_profile(self.state_data['perfil_propuesto'])

        def inspect(request,_publish):
            started=perf_counter()
            path=paths[-1]
            if path.suffix.lower()!='.xlsx':
                raise ValueError('Adjunte un archivo .xlsx.')
            data=path.read_bytes()
            request.check()
            book=openpyxl.load_workbook(BytesIO(data),read_only=True,data_only=False)
            try:
                kind=guided.classify_sheets(book.sheetnames)
                if kind=='final':
                    if len(paths)!=1:raise ValueError('Adjunte una sola plantilla final por consulta.')
                    if not contract or not {'project','version','model'} <= contract.keys():
                        raise ValueError('Genere o abra el proyecto de esta plantilla antes de adjuntarla.')
                    measure(root,'excel',started,bytes=len(data))
                    validation=perf_counter()
                    from ..nexobot.source_profile import period_identifier
                    profile=self.template_profile()
                    from ..nexobot.aggregate import aggregate_estimates
                    from ..nexobot.template_plan import split_alternatives
                    confirmed,_=split_alternatives((*previous.get('entradas_confirmadas',[]),
                                                    *previous.get('estimaciones_plantilla',[])))
                    review=guided.audit_template(None,account,contract['project'],contract['version'],
                                                 book=book,check=request.check,model=contract['model'],
                                                 period=period_identifier(profile),currency=profile.get('moneda'),
                                                 confirmed=confirmed,
                                                 proposed=tuple(aggregate_estimates(profile,contract['model'],confirmed)))
                    measure(root,'validacion',validation)
                    return kind,(review,data)
                if kind=='clásico':
                    for previous_path in paths[:-1]:
                        request.check()
                        if guided.workbook_kind(previous_path)!='clásico':
                            raise ValueError('Adjunte los Excel maestros clásicos en un grupo separado.')
                    measure(root,'excel',started,bytes=len(data))
                    return kind,None
                digest=sha256(data).hexdigest()
                values_book=openpyxl.load_workbook(BytesIO(data),read_only=True,data_only=True)
                try:
                    source=inspect_workbook(values_book,path.name,digest,request.check,
                                            suggestions=cached_interpretation(folder,digest))
                finally:
                    values_book.close()
                profile=guided.read_intake(None,book=book) if kind=='ficha' else None
                request.check()
                directory=folder/'fuentes'
                directory.mkdir(exist_ok=True)
                target=directory/(digest+'.xlsx')
                if not target.exists():
                    temp=directory/(uuid.uuid4().hex+'.tmp')
                    try:
                        temp.write_bytes(data)
                        request.check()
                        temp.replace(target)
                    finally:
                        temp.unlink(missing_ok=True)
                measure(root,'excel',started,bytes=len(data))
                return kind,(source,profile)
            finally:
                book.close()
        self.append('Usuario','Adjunté '+', '.join(Path(p).name for p in paths))
        self.append('NexoBot','Identificaré si el Excel es una fuente nueva o una plantilla final del costeo actual.')
        self.background(inspect,done,'Identificando el archivo y revisando sus datos')

    def show_profile(self,profile):
        from ..nexobot.contracts import profile_text
        completed=profile.get('completos') or profile.get('evidencias') or []
        pending=profile.get('pendientes',[])
        message=(f'Registro de la cuenta: {self.account["empresa"]} · {self.account["tipo"]}\n'
                 f'Actividad o rubro del Excel: {profile.get("rubro") or "Sin dato confirmado"}\n'
                 +profile_text(profile)+'\n\nDatos informados\n'
                 +('\n'.join('• '+item for item in completed) or 'Por precisar'))
        diagnostics=profile.get('diagnostico_lectura',[])
        if diagnostics:
            message+='\n\nRevisión de estructura\n'+'\n'.join('• '+item for item in diagnostics[:6])
            message+='\nUse la interpretación adicional o indique la hoja que necesita revisar.'
        if profile.get('conflictos'):
            message+='\n\nDatos contradictorios\n'+'\n'.join('• '+item for item in profile['conflictos'])
        company=profile.get('empresa')
        if company and self.company_differs(company):
            message+='\n\nLa empresa del Excel difiere de la cuenta. Confirme esa diferencia o corrija el perfil antes de continuar.'
        if pending:
            message+='\n\nPuede completar la ficha o confirmar el perfil con esos pendientes. Al cargar la plantilla final, revisaré qué estimaciones tienen una base verificable.'
        self.state_data['confirmacion']='datos'
        if profile.get('sugerencias_ia'):
            message+='\n\nSugerencias por verificar: '+str(profile['sugerencias_ia'])
        self.append('NexoBot',message+'\n\nEscriba «confirmo» o pulse Confirmar datos si la ficha refleja su empresa. Entonces le mostraré las rutas y sus pros y contras.')

    def company_differs(self,company):
        return normalized(company).replace(' ','')!=normalized(self.account['empresa']).replace(' ','')

    def edit_profile(self):
        from ..nexobot.source_profile import money_code, period_key
        original=self.state_data.get('perfil_propuesto')
        if not original or self.state_data['fase']=='listo':
            raise ValueError('Adjunte una fuente para revisar su perfil antes de volver a preparar el modelo.')
        window=tk.Toplevel(self.guide)
        window.title('Corregir perfil del Excel')
        form=ttk.Frame(window,padding=16)
        form.pack(fill='both',expand=True)
        entries={}
        fields={'empresa':'Empresa','rubro':'Actividad o rubro','sistema_actual':'Sistema de referencia',
                'moneda':'Moneda','periodos':'Periodo o periodos (separados por comas)'}
        for key,title in fields.items():
            ttk.Label(form,text=title).pack(anchor='w')
            entry=ttk.Entry(form,width=55)
            entry.pack(fill='x',pady=(0,8))
            value=original.get(key,'')
            entry.insert(0,', '.join(value) if isinstance(value,list) else value)
            entries[key]=entry
        def save():
            if self.state_data.get('perfil_propuesto') is not original or self.busy:
                window.destroy()
                return
            values={key:field.get().strip() for key,field in entries.items()}
            raw=values['periodos']
            values['periodos']=list(dict.fromkeys(period_key(part) for part in raw.split(','))) if raw else []
            if '' in values['periodos']:
                messagebox.showerror('Periodo','Indique periodos válidos, por ejemplo 2019-06.',parent=window)
                return
            if values['moneda']:
                values['moneda']=money_code(values['moneda'])
                if not values['moneda']:
                    messagebox.showerror('Moneda','Indique un código de moneda válido, por ejemplo PEN.',parent=window)
                    return
            corrected=dict(original,**values)
            changes={key:value for key,value in values.items() if value!=original.get(key)}
            corrected['correcciones_usuario']={**original.get('correcciones_usuario',{}),**changes}
            corrected['conflictos']=[item for item in original.get('conflictos',[])
                                    if not any(item.startswith(title+':') and values[key] for key,title in fields.items())]
            corrected['pendientes']=[title for key,title in fields.items() if not values[key]]
            if not corrected['objetos']:
                corrected['pendientes'].append('Objetos de costo')
            self.state_data['perfil_propuesto']=corrected
            self.state_data['datos_confirmados']=False
            self.state_data['fase']='fuentes'
            for key in ('perfil_confirmado','model','ruta_seleccionada','ruta_recomendada','alternativas',
                        'entradas_propuestas','entradas_confirmadas'):
                self.state_data.pop(key,None)
            self.route.set('')
            self.diagram_view.set_model(None)
            window.destroy()
            self.show_profile(corrected)
        ttk.Button(form,text='Guardar correcciones',command=save).pack(anchor='e')

    def interpret_sources(self):
        if not self.state_data['fuentes']:
            raise ValueError('Adjunte una ficha o fuente de Excel primero.')
        source=self.state_data['fuentes'][-1]
        if source.get('interpretacion_aplicada'):
            self.append('NexoBot','La interpretación guardada para este Excel ya está aplicada. Si queda una hoja ambigua, indique su nombre para revisar solo esa parte.')
            return
        self.send(question_override='Interprete las hojas del Excel activo. Identifique rubro, periodo, moneda, objetos y pendientes, distinguiendo los datos verificados de la información que falta por confirmar.',
                  purpose='perfil')

    def confirm_sources(self,confirmed=False):
        if not self.state_data['fuentes']:raise ValueError('Adjunte las fuentes primero.')
        if not self.state_data.get('perfil_propuesto'):raise ValueError('Pida a NexoBot analizar los archivos antes de confirmar.')
        profile=self.state_data['perfil_propuesto']
        if profile.get('conflictos'):
            self.edit_profile()
            return
        company=profile.get('empresa')
        if company and self.company_differs(company):
            confirmed=messagebox.askyesno('Empresa del Excel',
                f'El Excel identifica a {company} y la cuenta está registrada como {self.account["empresa"]}. '
                '¿Confirma usar los datos del Excel en este costeo?',parent=self.guide)
            if not confirmed:
                return
        if confirmed or messagebox.askyesno('Confirmar datos','¿Confirma el perfil y los pendientes mostrados por Nexi?',parent=self.guide):
            self.state_data['perfil_confirmado']={**profile,'estado':'confirmado'}
            self.state_data['datos_confirmados']=True;self.state_data['fase']='modelo'
            self.state_data.pop('confirmacion',None)
            if self.choose_cost_period(self.state_data['perfil_confirmado'],self.recommend_model):
                self.state_data['fase']='periodo'
                self.persist()
            else:
                self.recommend_model()

    def recommend_model(self):
        profile=self.template_profile()
        route,message=guided.recommend(profile,self.account['tipo'])
        self.state_data['fase']='modelo'
        self.state_data['ruta_recomendada']=route
        self.route.set(route)
        aliases=(('directa','asignacion directa'),('modelo 1','por actividades','por procesos'),
                 ('con centros','por centros','modelo con centros'))
        self.state_data['alternativas']=[{'numero':number,'label':label,'ruta':label,'aliases':names}
                                         for number,(label,names) in enumerate(zip(guided.ROUTES,aliases),1)]
        self.persist()
        from ..nexobot.source_model import grouped, scope, sum_field
        from ..nexobot.source_metrics import transport_metrics
        resources=scope(profile,'recursos')
        summary=[]
        if resources:
            total,_=sum_field(resources,'importe')
            counts=f'{len(grouped(resources,"recurso"))} recursos distintos en {len(resources)} registros'
            summary.append(counts+(f' · importe fuente {profile.get("moneda","")} {total:,.2f}' if total is not None else ''))
        metrics=transport_metrics(profile)
        if metrics:
            totals=[]
            for unit in ('viajes','kilómetros','horas'):
                if all(unit in values for values in metrics.values()):
                    totals.append(f'{sum(values[unit][0] for values in metrics.values()):,} {unit}')
            summary.append('Operación medida en el periodo: '+', '.join(totals))
        self.append('NexoBot',('\n'.join(summary)+'\n\n' if summary else '')+message)

    def choose_cost_period(self,profile,continue_work):
        from ..nexobot.source_metrics import compatible_total_period
        from ..nexobot.source_profile import costing_periods, full_year_periods, period_label

        periods=costing_periods(profile)
        selected=self.template_profile().get('periodos_seleccionados',[])
        if len(periods)<=1 or selected and all(period in periods for period in selected):
            return False

        months=[period for period in periods if len(period)==7]
        years=full_year_periods(profile)
        modes=[]
        if months:
            modes.append('Un mes')
        if len(months)>1:
            modes.append('Intervalo de meses')
        if years:
            modes.append('Año completo')
        all_compatible=compatible_total_period(profile,periods)
        if all_compatible:
            modes.append('Todo el periodo disponible')

        window=tk.Toplevel(self.guide)
        window.title('Periodo del modelo')
        frame=ttk.Frame(window,padding=14)
        frame.pack(fill='both',expand=True)
        ttk.Label(frame,text='Elija la cobertura de datos para la plantilla.').pack(anchor='w')
        mode=ttk.Combobox(frame,values=modes,state='readonly',width=36)
        mode.pack(fill='x',pady=(8,0))
        labels=[period_label(period) for period in months]
        first=ttk.Combobox(frame,values=labels,state='disabled',width=36)
        last=ttk.Combobox(frame,values=labels,state='disabled',width=36)
        year=ttk.Combobox(frame,values=list(years),state='disabled',width=36)
        if not all_compatible:
            ttk.Label(frame,text='Los datos disponibles no permiten calcular un total para todos los años.',
                      wraplength=330).pack(anchor='w',pady=8)

        def update(_event=None):
            choice=mode.get()
            fields=((first,choice in ('Un mes','Intervalo de meses')),
                    (last,choice=='Intervalo de meses'),(year,choice=='Año completo'))
            for widget,available in fields:
                widget.pack_forget()
                widget.configure(state='readonly' if available else 'disabled')
                if available:
                    widget.pack(fill='x',pady=(6,0),before=button)

        def accept():
            if self.state_data.get('perfil_confirmado') is not profile or self.busy:
                window.destroy()
                return
            choice=mode.get()
            start,end=first.current(),last.current()
            if choice=='Un mes' and start>=0:
                selection=[months[start]]
            elif choice=='Intervalo de meses' and start>=0 and end>=start:
                selection=months[start:end+1]
            elif choice=='Año completo' and year.get() in years:
                selection=years[year.get()]
            elif choice=='Todo el periodo disponible' and all_compatible:
                selection=periods
            else:
                messagebox.showerror('Periodo del modelo',
                                     'Seleccione el periodo. En un intervalo, el mes final debe ser igual o posterior al inicial.',
                                     parent=window)
                return
            self.state_data['periodos_seleccionados']=selection
            self.state_data.pop('periodo_seleccionado',None)
            window.destroy()
            self.guard(continue_work)

        mode.bind('<<ComboboxSelected>>',update)
        button=ttk.Button(frame,text='Usar periodo',command=accept)
        button.pack(anchor='e',pady=(10,0))
        return True

    def model_one(self):
        if not self.state_data.get('datos_confirmados'):raise ValueError('Confirme primero los datos.')
        if self.choose_cost_period(self.state_data['perfil_confirmado'],self.model_one):
            return
        if not self.route.get() and self.state_data['fase']=='periodo':
            self.recommend_model()
            return
        route=self.route.get()
        if route not in guided.ROUTES:
            raise ValueError('Elija una ruta de costeo antes de preparar el diagrama.')
        if self.state_data['fase']=='listo':self.new_version()
        profile=self.state_data['perfil_confirmado']
        self.state_data['ruta_seleccionada']=route
        profile=self.template_profile()
        source=self.state_data.get('fuentes',[None])[-1] if self.state_data.get('fuentes') else None
        if source and profile.get('version_lectura',0)<READING_VERSION and profile.get('datos_fuente'):
            saved=self.folder/'fuentes'/(source['sha256']+'.xlsx')
            if saved.is_file():
                data=saved.read_bytes()
                if sha256(data).hexdigest()==source['sha256']:
                    book=openpyxl.load_workbook(BytesIO(data),read_only=True,data_only=True)
                    try:
                        refreshed=inspect_workbook(book,source['archivo'],source['sha256'],
                                                  suggestions=cached_interpretation(self.folder,source['sha256']))['perfil_local']
                    finally:
                        book.close()
                    profile={**refreshed,**{k:profile[k] for k in (
                        'empresa','sistema_actual','moneda','periodos','periodos_seleccionados','objetos','rubro','estado')
                        if k in profile}}
                    self.state_data['perfil_confirmado']={k:v for k,v in profile.items() if k!='periodos_seleccionados'}
        self.state_data.pop('alternativas',None)
        self.state_data.pop('confirmacion',None)
        self.state_data.pop('entradas_propuestas',None)
        self.state_data.pop('entradas_confirmadas',None)
        self.state_data.pop('model',None)
        self.state_data['fase']='modelo_seleccionado'
        self.diagram_view.set_model(None)
        rows,pending=[],[]
        if profile.get('datos_fuente'):
            from ..nexobot.source_model import build_from_source
            model,rows,pending=build_from_source(profile,route,guided.ROUTES[route],self.state_data['fuentes'][-1]['sha256'])
        elif profile.get('elementos'):
            try:
                model=guided.model_from_profile(profile,route)
            except ValueError as exc:
                model=None
                pending=[str(exc)]
        else:
            model=None
            pending=['Recursos y objetos de costo'+(' y sus actividades o centros' if len(guided.ROUTES[route])>2 else '')]
        self.state_data['pendientes_modelo']=pending
        if model is None:
            self.append('NexoBot',f'Modelo seleccionado: {route}. Para preparar el diagrama hacen falta: '
                        +'; '.join(pending)+'.\n\nComplete esos datos en la ficha o pida una interpretación adicional del Excel.')
            return
        self.state_data['model']=model
        self.state_data['fase']='modelo_validacion'
        self.state_data['entradas_propuestas']=rows
        self.state_data['confirmacion']='modelo'
        self.draw(model)
        required=' → '.join(guided.ROUTES[route])
        counts={kind:sum(node['type']==kind for node in model['nodes']) for kind in guided.ROUTES[route]}
        available=', '.join(f'{count} {kind}' for kind,count in counts.items())
        details='; '.join(pending) or 'No se detectaron entradas obligatorias pendientes en la propuesta.'
        message=(f'Modelo seleccionado: {route}.\n\n'
                 f'La ruta {required} distribuye los costos compartidos por los elementos del diagrama. '
                 'Los costos directos identificados pueden ir directamente al objeto.\n\n'
                 f'Disponible: {available} y {len(rows)} campos reutilizables del Excel.\n'
                 f'Por completar o revisar: {details}.')
        if profile.get('datos_fuente',{}).get('horas_oc'):
            message+='\nLas horas verificadas se trasladan como inductores. Revise las bases de costos compartidos y los repartos de centros de apoyo.'
        proposed=sum(edge.get('estado')=='propuesta' for edge in model['edges'])
        if proposed:
            message+=f'\n{proposed} relaciones son propuestas de asignación. Puede revisarlas y modificarlas antes de confirmar.'
        notes=[item for item in profile.get('notas_fuente',[]) if 'inconsistencia' in normalized(item['encabezado'])]
        for item in notes:
            message+=f'\n{item["valor"]} ({item["hoja"]}!{item["celda"]}).'
        if profile.get('datos_fuente',{}).get('gastos_referencia') and profile.get('datos_fuente',{}).get('detalle_alternativo'):
            message+='\nLa propuesta usa los recursos mensuales. El detalle administrativo y los gastos de referencia quedan para conciliación.'
        guidance=('Abra Revisar relaciones para completar el diagrama preliminar.' if model.get('borrador') else
                  'Abra Revisar relaciones o pulse Confirmar modelo para aprobar los vínculos mostrados.')
        self.append('NexoBot',message+'\n\n'+guidance)

    def image(self):
        path=filedialog.askopenfilename(filetypes=[('Imagen','*.png *.jpg *.jpeg *.webp')],parent=(self.guide or self))
        if path:
            import shutil
            target=self.folder/(uuid.uuid4().hex+Path(path).suffix.lower());shutil.copyfile(path,target)
            self.state_data['imagen']=str(target);self.persist()
            self.append('Usuario','Adjunté '+Path(path).name)
            if self.state_data.get('datos_confirmados') and self.state_data['fase']!='listo':
                self.send(question_override='Identifique el tipo de modelo en la imagen, compárelo con el perfil confirmado y proponga las rutas que realmente se observan. Termine indicando qué debe confirmar el usuario.',purpose='modelo')
            else:
                self.append('NexoBot','Puedo interpretar la imagen junto con los datos de la empresa.\n\nEscriba qué desea revisar o confirme primero los datos para elegir una ruta de costeo.')

    def send(self,web=False,question_override=None,purpose=None):
        if self.busy:return
        question=question_override or self.chat.draft().strip() or ('Busque información pública de esta empresa y cite las fuentes.' if web else '')
        if not question:return
        if not question_override:
            self.chat.clear_draft();self.append('Usuario',question)
        if not question_override and not web:
            resolved=self.handle_local_choice(question)
            if resolved is True:
                return
            if isinstance(resolved,str):
                question=resolved
            elif self.answer_known(question):
                return
        from ..nexobot.local_answers import answer
        local=None if question_override or web else answer(question,self.state_data.get('resultado'))
        if local:
            self.append('NexoBot',local)
            return
        words=normalized(question)
        if not web and not purpose and self.state_data.get('model') and self.state_data['fase'] in (
                'plantilla_preparando','plantilla_revision','plantilla','listo') and any(
                word in words for word in ('estima','estimacion','supuestos','completa la plantilla','datos faltantes')):
            phase=self.state_data['fase']
            if phase=='plantilla_revision':
                self.review_estimates()
            elif phase=='plantilla_preparando':
                self.prepare_template()
            elif phase=='plantilla':
                self.append('NexoBot','Los datos revisados están listos. Pulse Guardar plantilla final para exportarlos.')
            else:
                self.append('NexoBot','Adjunte la plantilla editada para validar sus datos con el modelo y el Excel fuente conservados.')
            return
        if not purpose:
            if web:
                purpose='web'
            elif self.state_data['fuentes'] and any(term in words for term in
                    ('analiza el excel','analice el excel','analiza las fuentes','interpreta','rubro','que datos faltan')):
                purpose='perfil'
            elif self.state_data.get('datos_confirmados') and self.state_data['fase']!='listo' and any(
                    term in words for term in ('prepara el modelo','propone un modelo','proponga','define el modelo')):
                purpose='modelo'
            else:
                purpose='consulta'
        image=self.state_data.get('imagen')
        account,folder,root,client=self.account,self.folder,self.accounts.root,self.client
        state=self.state_data.copy()
        state['mensajes']=list(state['mensajes'])
        state['fuentes']=state['fuentes'][-1:]
        if not question_override:
            state['mensajes']=state['mensajes'][:-1]
        scenario_requested=purpose=='consulta' and bool(state.get('resultado')) and any(
            token.startswith(('simul','escenario')) for token in words.split())
        model_editable=state['fase'] in ('modelo','modelo_seleccionado','modelo_validacion')

        def query(request,publish):
            started=perf_counter()
            context=compact_context(account,state,purpose,question)
            from ..nexobot.app_context import HELP
            context['ayuda_aplicacion']=HELP
            measure(root,'contexto',started)
            context['simulacion_solicitada']=scenario_requested
            result=client.ask(question,context,[image] if image else [],web,
                              request_state=request,on_partial=publish,purpose=purpose)
            request.check()
            revised=source_update=None
            if purpose=='perfil' and result.get('perfil_json') and state.get('perfil_propuesto'):
                from ..nexobot.contracts import merge_profile_advice
                revised,valid=merge_profile_advice(state['perfil_propuesto'],result['perfil_json'])
                if not valid:
                    raise ValueError('La interpretación adicional de OpenAI no tuvo el formato requerido. Se conservan las evidencias leídas del Excel.')
            if purpose=='perfil' and result.get('tablas_fuente') and state['fuentes'] and not state.get('datos_confirmados'):
                from ..nexobot.contracts import source_suggestions
                source=state['fuentes'][-1]
                interpretations=source_suggestions(result['tablas_fuente'],source)
                if interpretations:
                    raw=(folder/'fuentes'/(source['sha256']+'.xlsx')).read_bytes()
                    if sha256(raw).hexdigest()!=source['sha256']:
                        raise ValueError('El Excel fuente cambió. Adjunte el archivo de nuevo.')
                    prior=source.get('interpretacion_aplicada',{})
                    combined=dict(prior)
                    for title,interpretation in interpretations.items():
                        previous=prior.get(title,{})
                        combined[title]={**interpretation,'columnas':{
                            **previous.get('columnas',{}),**interpretation['columnas']}}
                    with BytesIO(raw) as stream:
                        book=openpyxl.load_workbook(stream,read_only=True,data_only=True)
                        try:
                            source_update=inspect_workbook(book,source['archivo'],source['sha256'],request.check,
                                                          suggestions=combined)
                        finally:
                            book.close()
                    interpreted=source_update.pop('perfil_local')
                    base=state.get('perfil_propuesto',{})
                    revised={**interpreted,**{k:base[k] for k in ('empresa','rubro','sistema_actual','moneda')
                                               if base.get(k) and base[k]!='desconocido'},
                             'sugerencias_ia':(revised or {}).get('sugerencias_ia',{})}
            model=json.loads(result['modelo_json']) if result.get('modelo_json') and purpose=='modelo' and state.get('datos_confirmados') and model_editable else None
            if model:
                validate_model(model)
            mapping_model=model or state.get('model')
            rows=None
            if result.get('datos_json') and mapping_model and model_editable:
                from ..nexobot.mappings import resolve
                rows=resolve(json.loads(result['datos_json']),folder,state['fuentes'],mapping_model)
            proposal=None
            if scenario_requested and result.get('escenario_json'):
                from ..nexobot.scenarios import validate
                proposal=validate(json.loads(result['escenario_json']))
            return result,model,rows,revised,proposal,source_update

        def done(payload):
            answer,model,rows,revised,proposal,source_update=payload
            reply=answer['respuesta'].strip()
            pending='\n'.join('• Pendiente: '+p for p in answer.get('pendientes',[]) if isinstance(p,str))
            if pending:
                body,sep,next_step=reply.rpartition('\n\n')
                reply='\n\n'.join(filter(None,(body if sep else '',pending,next_step)))
            import re
            options=clean_options(answer.get('alternativas') or [])
            in_workflow=(self.state_data.get('model') or self.state_data.get('ruta_seleccionada') or
                         any(option.get('ruta') for option in self.state_data.get('alternativas',[])))
            if options and not in_workflow and purpose!='perfil':
                self.state_data['alternativas']=options
                labels={normalized(option['label']) for option in options}
                reply='\n'.join(line for line in reply.splitlines() if not (
                    re.match(r'^\s*(?:\d+[.)]|[•*-])\s*',line) and
                    normalized(re.sub(r'^\s*(?:(?:\d+[.)]|[•*-])\s*)+','',line)) in labels
                )).strip()
                reply+='\n\n'+'\n'.join(f'{option["numero"]}. {option["label"]}' for option in options)
                reply+='\n\nResponda con el número o nombre de la opción.'
            elif not in_workflow and purpose!='perfil':
                self.state_data.pop('alternativas',None)
            self.append('NexoBot',reply)
            if proposal:
                self.state_data['escenario_propuesto']=proposal
                self.append('Aplicación','Hay un escenario propuesto. Revise sus supuestos y confirme con Revisar escenario propuesto. Su impacto todavía no se ha calculado.')
            if source_update and source_update['interpretacion_aplicada']:
                remember_interpretation(folder,source_update['sha256'],source_update['interpretacion_aplicada'])
                self.state_data['fuentes']=[source_update]
            if revised:
                self.state_data['perfil_propuesto']=revised
                if not self.state_data.get('datos_confirmados'):
                    self.show_profile(revised)
            if model and self.state_data.get('datos_confirmados') and model_editable:
                self.state_data.pop('entradas_propuestas',None);self.state_data.pop('entradas_confirmadas',None)
                self.state_data['model']=model;self.state_data['fase']='modelo_validacion';self.draw(model)
                self.state_data['confirmacion']='modelo'
                self.append('NexoBot','Revise el diagrama. Escriba «confirmo» o pulse Confirmar modelo cuando la ruta coincida con su proceso.')
            if rows is not None and self.state_data.get('model') and self.state_data['fase']!='listo':
                from ..nexobot.mappings import describe
                occupied={(row['tabla'],row['elemento'],row['campo']) for row in self.state_data.get('entradas_propuestas',[])}
                added=[row for row in rows if (row['tabla'],row['elemento'],row['campo']) not in occupied]
                self.state_data.setdefault('entradas_propuestas',[]).extend(added)
                self.state_data.pop('entradas_confirmadas',None)
                self.append('Aplicación','Datos leídos de las celdas fuente para revisar antes de confirmar el modelo:\n'+describe(rows))
            self.state_data.pop('imagen',None);self.persist()
            self.status.configure(text=self.client.usage_text())
        stage='Buscando información pública' if web else 'Analizando el modelo adjunto' if image else 'Analizando la consulta'
        self.state_data['operacion_remota']={'question_override':question,'purpose':purpose,'web':web}
        self.remote_callback=done
        self.background(query,done,stage)

    def answer_known(self,question):
        words=normalized(question)
        if words in ('cual era el error','cual es el error','cual fue el error','que error hubo','que paso con la consulta'):
            error=self.state_data.get('ultimo_error_remoto')
            if error:
                self.append('NexoBot',error+'\n\nEscriba «reintentar» para repetir esa consulta. También puede continuar con el modelo local.')
                return True
        if words in ('reintentar','reintentar consulta','reintentar la consulta'):
            operation=self.state_data.get('operacion_remota')
            if operation and operation.get('operacion')=='relaciones':
                self.consult_relations()
            elif operation:
                self.send(**operation)
            else:
                self.append('NexoBot','No hay una consulta remota pendiente de reintentar.')
            return True
        if words in ('que datos faltan','que me falta','datos pendientes','que falta completar'):
            pending=self.state_data.get('pendientes_validacion')
            if pending is None:
                pending=self.state_data.get('perfil_propuesto',{}).get('pendientes')
            if pending is not None:
                details='\n'.join(f'• {item}' for item in pending)
                self.append('NexoBot',('Datos pendientes:\n'+details if details else 'La revisión local no identificó campos pendientes.')+
                            '\n\nRevise los datos del Excel activo antes de continuar.')
                return True
        if words in ('que excel esta activo','que archivo esta activo','cual es el excel activo'):
            active=self.state_data.get('archivo_activo')
            edited=self.state_data.get('plantilla_editada',{}).get('archivo')
            text=f'El Excel fuente es {active}.' if active else 'Adjunte un Excel para iniciar la revisión.'
            self.append('NexoBot',text+(f' La plantilla editada es {edited}.' if edited else ''))
            return True
        return False

    def handle_local_choice(self,question):
        confirmation=self.state_data.get('confirmacion')
        decision=affirmative(question)
        if confirmation and decision is not None:
            if decision:
                action=self.confirm_sources if confirmation=='datos' else self.confirm_model
                self.guard(lambda:action(confirmed=True))
            else:
                self.state_data.pop('confirmacion',None)
                self.append('NexoBot','La confirmación queda pendiente. Revise los datos o el modelo y confirme cuando esté listo.')
            return True
        if decision is not None:
            self.append('NexoBot','No hay una confirmación pendiente. Elija la acción que desea continuar en el flujo.')
            return True
        options=self.state_data.get('alternativas',[])
        index=selected_option(question,options)
        if index == -1:
            hint=f'Elija una opción entre 1 y {len(options)}.' if options else 'No hay opciones pendientes. Consulte el modelo o adjunte el Excel.'
            self.append('NexoBot',hint)
            return True
        if index is None:
            return False
        option=options[index]
        if 'plantilla' in option:
            action=option['plantilla']
            if action=='manual':
                self.guard(lambda:self.finish_estimates(()))
            else:
                self.guard(lambda:self.review_estimates(editing=action=='editar'))
            return True
        self.state_data.pop('alternativas',None)
        self.persist()
        if 'ruta' in option:
            self.route.set(option['ruta'])
            self.guard(self.model_one)
            return True
        self.append('NexoBot',f'Ha elegido la opción {index + 1} · {option["label"]}.')
        return f'El usuario eligió «{option["label"]}» de la lista vigente. Continúe con esa opción.'

    def draw(self,model):
        self.diagram_view.set_model(model)

    def apply_relation_review(self,model,edges):
        from ..nexobot.relations import update_model
        if self.state_data.get('model') is not model or self.state_data['fase']!='modelo_validacion':
            raise ValueError('El modelo cambió. Abra la revisión vigente.')
        updated,warning=update_model(model,edges)
        keys=lambda graph:{(f'{edge["source"]} → {edge["target"]}',edge['method'],edge.get('unit',''))
                           for edge in graph['edges']}
        unchanged={key for key,_,_ in keys(model)&keys(updated)}
        self.state_data['entradas_propuestas']=[
            row for row in self.state_data.get('entradas_propuestas',[])
            if row['tabla']!='Inductores' or row['elemento'] in unchanged]
        self.state_data['model']=updated
        self.draw(updated)
        self.persist()
        return warning

    def edit_relations(self):
        from .nexobot_relations import review_relations
        model=self.state_data.get('model')
        if not model or self.state_data['fase']!='modelo_validacion':
            raise ValueError('Prepare un modelo para revisar sus relaciones antes de confirmarlo.')
        def save(edges):
            warning=self.apply_relation_review(model,edges)
            self.append('NexoBot',f'Revisión guardada. {warning}' if warning else
                        'Revisión guardada. Puede confirmar el modelo.')
        review_relations(self.guide or self,model,save,lambda:self.guard(self.consult_relations))

    def consult_relations(self):
        from ..nexobot.relations import ROUTE_PAIRS, add_relation
        model=self.state_data.get('model')
        if not model or self.state_data['fase']!='modelo_validacion':
            raise ValueError('Solo se pueden proponer relaciones durante la revisión del modelo.')
        outgoing={edge['source'] for edge in model['edges']}
        incoming={edge['target'] for edge in model['edges']}
        layers=guided.ROUTES.get(model['name'])
        route_pairs=set(zip(layers,layers[1:])) if layers else ROUTE_PAIRS
        valid={(a['id'],b['id']) for a in model['nodes'] for b in model['nodes']
               if (a['type'],b['type']) in route_pairs and (
                   a['id'] not in outgoing or b['id'] not in incoming)}
        if not valid:
            self.append('NexoBot','Todas las capas tienen relaciones. Revise las propuestas existentes o confirme el modelo.')
            return
        context={'rubro':self.template_profile().get('rubro',''),'ruta':model['name'],
                 'nodos':model['nodes'],'pares_permitidos':sorted(valid)}
        def run(request,publish):
            return self.client.ask('Proponga solo los vínculos faltantes con una justificación.',context,
                                   purpose='relaciones',request_state=request,on_partial=publish)
        def done(answer):
            rows=answer.get('relaciones')
            if not isinstance(rows,list) or len(rows)>80:
                raise ValueError('La propuesta de relaciones no tiene el formato esperado.')
            effects=[dict(edge) for edge in model['edges']]
            names={node['id']:node['name'] for node in model['nodes']}
            for row in rows:
                if not isinstance(row,dict):
                    raise ValueError('La propuesta de relaciones no tiene el formato esperado.')
                source,target=row.get('origen'),row.get('destino')
                note=row.get('justificacion')
                if not all(isinstance(item,str) and item.strip() for item in (source,target,note)) or (source,target) not in valid:
                    raise ValueError('La consulta incluyó un vínculo sin base o ajeno al modelo.')
                evidence=f'Interpretación semántica de {names[source]} y {names[target]}. {note[:400]}'
                add_relation(model,effects,source,target,status='propuesta',evidence=evidence)
            if rows:
                self.apply_relation_review(model,effects)
            self.append('NexoBot',answer['respuesta']+'\n\nRevise los vínculos en el diagrama antes de confirmar.')
        self.state_data['operacion_remota']={'operacion':'relaciones'}
        self.remote_callback=done
        self.background(run,done,'Interpretando los vínculos pendientes')

    def confirm_model(self,confirmed=False):
        if not self.state_data.get('datos_confirmados'):raise ValueError('Confirme primero la interpretación de los datos.')
        model=self.state_data.get('model')
        if model and model.get('borrador'):
            self.edit_relations()
            return
        validate_model(model or {})
        if any('por definir' in n['name'].lower() for n in model['nodes']):raise ValueError('Indique los nombres reales de los elementos antes de confirmar.')
        if confirmed or messagebox.askyesno('Confirmar modelo','¿Confirma la descripción, los vínculos y la base de costos de la propuesta?',parent=(self.guide or self)):
            self.state_data.setdefault('project',uuid.uuid4().hex)
            self.state_data.setdefault('version',1)
            self.prepare_template()

    def template_profile(self):
        from ..nexobot.source_profile import costing_periods
        profile=self.state_data.get('perfil_confirmado') or {}
        selected=self.state_data.get('periodos_seleccionados')
        previous=self.state_data.get('periodo_seleccionado')
        if not selected and previous in profile.get('periodos',[]):
            selected=[previous]
        available=costing_periods(profile)
        if not selected and len(available)==1:
            selected=available
        return {**profile,'periodos_seleccionados':selected} if selected else profile

    def prepare_template(self):
        from ..nexobot.template_plan import propose
        model=self.state_data['model']
        profile=self.template_profile()
        mappings=self.state_data.get('entradas_propuestas',[])
        sources=self.state_data.get('fuentes',[])
        cached=sources[-1] if sources else None
        folder=self.folder
        self.state_data['fase']='plantilla_preparando'
        for field in ('confirmacion','alternativas','plan_plantilla','estimaciones_plantilla'):
            self.state_data.pop(field,None)
        self.persist()

        def worker(request,publish):
            context=profile
            if cached and profile.get('version_lectura',0)<READING_VERSION:
                candidate=folder/'fuentes'/(cached['sha256']+'.xlsx')
                if candidate.exists():
                    data=candidate.read_bytes()
                    if sha256(data).hexdigest()==cached['sha256']:
                        book=openpyxl.load_workbook(BytesIO(data),read_only=True,data_only=True)
                        try:
                            upgraded=inspect_workbook(book,cached['archivo'],cached['sha256'],request.check,
                                                       suggestions=cached_interpretation(folder,cached['sha256']))['perfil_local']
                            context={**context,'datos_fuente':upgraded['datos_fuente'],'archivo_fuente':cached['archivo'],
                                     'cobertura_periodos':upgraded['cobertura_periodos'],'notas_fuente':upgraded['notas_fuente']}
                        finally:
                            book.close()
            def report(stage):
                request.check()
                publish({'etapa':stage})
            confirmed=[{**row,'estado':'confirmada'} for row in mappings]
            return propose(context,model,confirmed,report)

        self.background(worker,self.prepared_template,'Revisando información disponible')

    def prepared_template(self,plan):
        from ..nexobot.template_plan import entry_report, selected_estimates
        self.state_data['plan_plantilla']=plan
        self.state_data['entradas_confirmadas']=plan['mappings']
        proposed=selected_estimates(plan)
        initial=entry_report(self.state_data['model'],self.template_profile(),plan['mappings'])
        projected=entry_report(self.state_data['model'],self.template_profile(),plan['mappings'],proposed)
        counts=initial['counts']
        unresolved=sum(map(len,projected['missing'].values()))
        lines=[f'Plantilla revisada: {counts["original"]} datos originales y {counts["calculado"]} derivados.',
               f'Estimaciones propuestas: {len(proposed)}. Datos indispensables sin base suficiente: {unresolved}.']
        if proposed:
            initial_bases=len(initial['missing'].get('Inductores · valor',[]))
            lines.append(f'Hay {initial_bases} bases que aún requieren revisión; {sum(r["tabla"]=="Inductores" for r in proposed)} tienen una propuesta respaldada.')
            self.state_data['fase']='plantilla_revision'
            choices=(('revisar','Revisar y aprobar las estimaciones propuestas'),
                     ('editar','Modificar las estimaciones'),('manual','Completar los datos manualmente'))
            self.state_data['alternativas']=[{'numero':i,'label':label,'plantilla':action}
                                             for i,(action,label) in enumerate(choices,1)]
            lines.extend(('',*(f'{i}. {label}.' for i,(_,label) in enumerate(choices,1)),
                          '', 'Responda con una opción o pulse Guardar plantilla final para revisar.'))
        else:
            self.state_data['fase']='plantilla'
            lines.extend(('', 'Pulse Guardar plantilla final. El archivo señalará los campos indispensables que aún requieren datos.' if unresolved
                          else 'Pulse Guardar plantilla final.'))
        self.append('NexoBot','\n'.join(lines))

    def review_estimates(self,editing=False):
        from .nexobot_estimates import EstimateReview
        from ..nexobot.template_plan import selected_estimates, validate_distributions, validate_estimates
        plan=self.state_data.get('plan_plantilla')
        if not plan or self.state_data['fase']!='plantilla_revision':
            raise ValueError('No hay estimaciones pendientes de revisión.')
        def approve():
            estimates=selected_estimates(plan)
            try:
                validate_estimates(estimates)
                validate_distributions(self.state_data['model'],(*plan['mappings'],*estimates))
            except ValueError as exc:
                messagebox.showerror('Validar estimaciones',str(exc),parent=window)
                return
            from ..nexobot.aggregate import GLOBAL_EXPLANATION, GLOBAL_UNIT
            prompt=f'¿Aprueba incorporar las {len(estimates)} estimaciones revisadas al Excel?'
            if any(row['criterio']==GLOBAL_UNIT for row in estimates):
                prompt=GLOBAL_EXPLANATION+'\n\n'+prompt
            if messagebox.askyesno('Aprobar estimaciones',prompt,parent=window):
                window.destroy()
                self.guard(lambda:self.finish_estimates(estimates))
        def manual():
            window.destroy()
            self.guard(lambda:self.finish_estimates(()))
        def consult():
            window.destroy()
            self.guard(lambda:self.consult_estimates(plan))
        window=EstimateReview(self.guide,plan,approve,manual,consult,editing=editing)

    def consult_estimates(self,plan):
        from ..nexobot.template_plan import selected_estimates
        groups=[]
        for group in plan['groups']:
            if len(group['options'])>1:
                groups.append({'grupo':group['id'],'origen':group['label'],'bases':[
                    {'numero':i,'criterio':option['criterio'],'evidencia':option['rows'][0]['origen'][:240],
                     'incertidumbre':option['rows'][0]['incertidumbre']}
                    for i,option in enumerate(group['options'],1)
                ]})
        if not groups:
            self.append('NexoBot','Cada estimación preparada tiene una sola base verificable. Puede revisarla y ajustarla antes de aprobar.')
            self.review_estimates()
            return
        profile=self.template_profile()
        client=self.client
        context={'rubro':profile.get('rubro',''),'periodos':profile.get('periodos',[]),
                 'modelo':self.state_data['model']['name'],'grupos':groups}
        def run(request,publish):
            return client.ask('Revisa las bases alternativas documentadas en bloque.',context,
                              purpose='estimaciones',request_state=request,on_partial=publish)
        def done(answer):
            choices=answer.get('criterios')
            available={group['grupo']:len(group['bases']) for group in groups}
            if not isinstance(choices,list):
                raise ValueError('La respuesta sobre las bases está incompleta. La revisión local sigue disponible.')
            validated={}
            for choice in choices:
                group=choice.get('grupo') if isinstance(choice,dict) else None
                base=choice.get('base') if isinstance(choice,dict) else None
                if not isinstance(group,str) or group not in available or group in validated or type(base) is not int or not 1<=base<=available[group]:
                    raise ValueError('La respuesta incluye una base ajena a las propuestas. La revisión local sigue disponible.')
                validated[group]=base-1
            for group in plan['groups']:
                if group['id'] in validated:
                    group['selected']=validated[group['id']]
            self.append('NexoBot',answer['respuesta']+f'\n\nLas {len(selected_estimates(plan))} estimaciones siguen pendientes de aprobación. Revise el conjunto.')
            self.review_estimates()
        self.background(run,done,'Consultando las bases alternativas')

    def finish_estimates(self,estimates):
        self.state_data['estimaciones_plantilla']=[{**row,'estado':'confirmada'} for row in estimates]
        self.state_data['fase']='plantilla'
        self.state_data.pop('alternativas',None)
        self.persist()
        self.template()

    def template(self):
        from ..nexobot.template_plan import entry_report, filename
        if self.state_data['fase']=='plantilla_preparando':
            self.prepare_template()
            return
        if self.state_data['fase']=='plantilla_revision':
            self.review_estimates()
            return
        if self.state_data['fase'] not in ('plantilla','listo'):raise ValueError('Confirme el modelo antes de generar la plantilla.')
        profile=self.template_profile()
        from ..nexobot.source_profile import period_identifier
        period=period_identifier(profile)
        company=profile.get('empresa') or self.account['empresa']
        path=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile=filename(company,period),
                                          filetypes=[('Libro Excel','*.xlsx')],parent=(self.guide or self))
        if not path:return
        model,project,version=(self.state_data[key] for key in ('model','project','version'))
        mappings=self.state_data.get('entradas_confirmadas',[])
        estimates=self.state_data.get('estimaciones_plantilla',[])
        account=self.account
        def prepare(request,publish):
            from tempfile import TemporaryDirectory
            from ..nexobot.diagram import export_png
            with TemporaryDirectory() as temp:
                excel=Path(temp)/'plantilla.xlsx'
                png=excel.with_suffix('.png')
                report=entry_report(model,profile,mappings,estimates)
                publish({'etapa':'Validando la plantilla final'})
                generate(excel,account,project,version,model,profile,mappings,estimates=estimates)
                request.check()
                export_png(model,str(png))
                return excel.read_bytes(),png.read_bytes(),report
        def save(payload):
            from ..nexobot.source_profile import period_label
            excel,png,report=payload
            Path(path).write_bytes(excel)
            Path(path).with_suffix('.png').write_bytes(png)
            self.state_data['plantilla']=path
            self.state_data.pop('plantilla_editada',None)
            self.state_data['fase']='listo'
            self.persist()
            from ..nexobot.projects import save_version
            save_version(self.folder,self.state_data)
            counts=report['counts']
            pending=report['missing']
            status='Pendiente de completar' if pending else 'Completa para el costeo ABC'
            lines=[f'Plantilla guardada: {Path(path).name}',f'Empresa: {company}',
                   f'Periodo: {period_label(period) if period else "Pendiente"}',f'Modelo: {model["name"]}',
                   f'Originales reutilizados: {counts["original"]} · Calculados: {counts["calculado"]} · Estimaciones aprobadas: {counts["estimado"]}',
                   f'Estado: {status}.']
            if pending:
                lines.extend(f'• {label}: {len(items)}' for label,items in pending.items())
                lines.append('\nRevise los campos rojos. Las fuentes y los supuestos están dentro del Excel.')
            self.append('NexoBot','\n'.join(lines))
        self.background(prepare,save,'Preparando la plantilla y el diagrama')

    def continue_project(self):
        if self.state_data['fase']!='listo':raise ValueError('Guarde primero la plantilla confirmada.')
        self.tabs.select(self.work)
        self.legacy()
        if path:=self.state_data.get('plantilla'):
            self.classic.show_home_screen()
            self.classic.set_excel_paths((path,))

    def choose_template(self):
        self.guard(self.calculate,replace=True)

    def calculate(self,path=None):
        if self.state_data['fase']!='listo' and not self.state_data.get('contrato_pendiente'):
            raise ValueError('Complete la preparación del modelo.')
        path=path or filedialog.askopenfilename(filetypes=[('Plantilla Excel','*.xlsx')],parent=(self.guide or self))
        if path:
            self.attach((path,),calculate=True)

    def review_template(self,path,review,data,*,calculate=False):
        completed,missing,optional,estimates=review
        self.state_data['pendientes_validacion']=[f'{label} ({sheet}!{cell})' for sheet,cell,label in (*missing,*optional)]
        def summarize(title,items):
            entries=[f'• {label} ({sheet}!{cell})' for sheet,cell,label in items[:15]]
            if len(items)>15:entries.append(f'… y {len(items)-15} celdas más.')
            return f'{title} ({len(items)})\n'+('\n'.join(entries) or 'Ninguno')
        summary='\n\n'.join((summarize('Datos informados',completed),
                            summarize('Datos requeridos pendientes',missing),
                            summarize('Datos contables opcionales pendientes',optional)))
        if missing:
            if not estimates:
                self.append('NexoBot',summary+'\n\nComplete los datos requeridos y adjunte el Excel de nuevo. Necesito una base para estimar los pendientes.')
                return
            from ..nexobot.aggregate import GLOBAL_EXPLANATION, GLOBAL_UNIT
            pending=[entry for entry in estimates if not (
                isinstance(entry[3],dict) and entry[3]['criterio']==GLOBAL_UNIT and
                entry[3]['referencia'].get('estado')=='confirmada')]
            if pending:
                details='\n'.join(f'{sheet}!{cell}: {value} · {basis["criterio"] if isinstance(basis,dict) else basis}'
                                  for sheet,cell,value,basis in pending)
                prompt=details+'\n\n¿Confirma aplicar estos valores a una copia de la plantilla?'
                if any(isinstance(entry[3],dict) and entry[3]['criterio']==GLOBAL_UNIT for entry in pending):
                    prompt=GLOBAL_EXPLANATION+'\n\n'+prompt
                self.append('NexoBot',summary+'\n\nRevise los valores propuestos.')
                if not messagebox.askyesno('Confirmar supuestos ABC',prompt,parent=(self.guide or self)):
                    self.append('NexoBot','Complete las celdas pendientes y vuelva a adjuntar el Excel.')
                    return
                accepted=[{**basis['referencia'],'estado':'confirmada'}
                          for _,_,_,basis in pending if isinstance(basis,dict) and basis['criterio']==GLOBAL_UNIT]
                if accepted:
                    from ..nexobot.projects import save_version
                    self.state_data.setdefault('estimaciones_plantilla',[]).extend(accepted)
                    save_version(self.folder,self.state_data)
            else:
                self.append('NexoBot','La unidad de análisis global ya está aprobada. Puede restaurarla en una copia.')
            self.state_data['supuestos_confirmados']=estimates
            self.persist()
            covered={(sheet,cell) for sheet,cell,_,_ in estimates}
            if not calculate or any((sheet,cell) not in covered for sheet,cell,_ in missing):
                save_as=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile='Plantilla_ABC_revisada.xlsx',parent=(self.guide or self))
                if save_as and Path(save_as).resolve()==Path(path).resolve():
                    raise ValueError('Elija otro nombre para conservar la plantilla adjunta.')
                if save_as:
                    def fill(request,_publish):
                        output=BytesIO()
                        request.check()
                        guided.apply_estimates(BytesIO(data),output,estimates)
                        return output.getvalue()
                    def save(filled):
                        Path(save_as).write_bytes(filled)
                        text='Guardé una copia con los datos y supuestos confirmados.'
                        if any((sheet,cell) not in covered for sheet,cell,_ in missing):
                            text+=' Complete los datos requeridos restantes y adjunte esa copia.'
                        self.append('NexoBot',text)
                    self.background(fill,save,'Preparando una copia con los supuestos')
                return
        else:
            estimates=[]
            if not calculate:
                self.append('NexoBot',summary+'\n\nLa plantilla pasó la revisión de campos requeridos. Use Validar y calcular cuando desee ejecutar el costeo.')
                return
            self.append('NexoBot',summary+'\n\nConfirme el cálculo con los datos informados.' if optional
                        else summary+'\n\nProcesaré el costeo y abriré los resultados.')
            if optional and not messagebox.askyesno('Confirmar cálculo ABC',
                    '¿Desea calcular el costeo ABC con los datos disponibles y mostrar como pendientes los datos contables faltantes?',parent=(self.guide or self)):
                return
        self.process_template(data,estimates)

    def process_template(self,data,estimates):
        from tempfile import TemporaryDirectory
        project,version,model=(self.state_data[key] for key in ('project','version','model'))
        account,root=self.account,self.accounts.root
        def calculate_workbook(request,_publish):
            started=perf_counter()
            with TemporaryDirectory() as temp:
                candidate=Path(temp)/'entradas.xlsx'
                if estimates:
                    guided.apply_estimates(BytesIO(data),candidate,estimates)
                else:
                    candidate.write_bytes(data)
                request.check()
                result=load_and_calculate(candidate,account,project,version,model)
                measure(root,'calculo',started)
                return result,candidate.read_bytes()
        self.background(calculate_workbook,self.save_calculation,'Procesando las asignaciones ABC')

    def save_calculation(self,payload):
        result,data=payload
        import shutil
        working=self.folder/self.state_data['project']/str(self.state_data['version'])
        working.mkdir(parents=True,exist_ok=True)
        original=working/'entrada_inicial.xlsx'
        current=working/'entrada_actual.xlsx'
        original.write_bytes(data)
        shutil.copyfile(original,current)
        self.state_data['entrada_actual']=str(current)
        self.state_data.pop('escenario_calculado',None)
        self.state_data['resultado']=result;self.persist()
        from ..nexobot.projects import save_run
        save_run(self.folder,self.state_data['project'],self.state_data['version'],self.state_data['model'],original,result)
        from ..nexobot.projects import save_version
        save_version(self.folder,self.state_data)
        self.show_results(result)
        self.tabs.select(self.work)
        self.append('NexoBot',f'Costeo calculado para {result["periodo"]}.\n\nAbra el dashboard para ver el resumen, o seleccione el módulo de objetos para revisar el costo unitario.')

    def show_results(self,result):
        previous=self.results.tab(self.results.select(),'text') if self.results.select() else None
        for tab in self.results.tabs():self.results.nametowidget(tab).destroy()
        groups={}
        types={n['id']:n['type'] for n in self.state_data.get('model',{}).get('nodes',[])}
        for row in result.get('asignaciones',[]):
            key=f"{types.get(row['Origen'],'EC')} → {types.get(row['Destino'],'OC')}"
            groups.setdefault(key,[]).append(row)
        from ..nexobot.aggregate import present_objects
        groups['objetos']=present_objects(result)
        groups.update({key:result.get(key,[]) for key in ('estado_resultados','gastos','resumen')})
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        from ..nexobot.dashboard import figure
        dashboard=ttk.Frame(self.results);self.results.add(dashboard,text='Dashboard')
        ttk.Button(dashboard,text='Guardar gráfico',command=lambda:self.guard(lambda:self.export('png'))).pack(anchor='e')
        canvas=FigureCanvasTkAgg(figure(result),master=dashboard);canvas.draw();canvas.get_tk_widget().pack(fill='both',expand=True)
        dashboard.chart=canvas
        self.input_tables()
        for key,rows in groups.items():
            if not rows:continue
            frame=ttk.Frame(self.results);self.results.add(frame,text=key.replace('_',' ').title())
            self.result_table(frame,rows)
        for tab in self.results.tabs():
            if self.results.tab(tab,'text')==previous:self.results.select(tab);break
        self.sync_modules()

    def sync_modules(self):
        tabs=self.results.tabs()
        self.module_picker.configure(values=[self.results.tab(tab,'text') for tab in tabs])
        selected=self.results.select()
        if selected:self.module_picker.current(self.results.index(selected))
        else:self.module_picker.set('')

    def result_table(self,parent,rows):
        frame=ttk.Frame(parent);frame.pack(fill='both',expand=True)
        hidden={'id','Origen','Destino','Formula'}
        columns=['Ver detalles']+[c for c in rows[0] if c not in hidden]
        tree=ttk.Treeview(frame,columns=columns,show='headings')
        tree.grid(row=0,column=0,sticky='nsew')
        sy=ttk.Scrollbar(frame,command=tree.yview);sy.grid(row=0,column=1,sticky='ns')
        sx=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview);sx.grid(row=1,column=0,sticky='ew')
        tree.configure(yscrollcommand=sy.set,xscrollcommand=sx.set)
        frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
        for c in columns:tree.heading(c,text=c);tree.column(c,width=120 if c=='Ver detalles' else 180,stretch=False)
        for i,row in enumerate(rows):
            values=[]
            for c in columns:
                v=row.get(c,'')
                if c=='Ver detalles':v='👁'
                else:
                    try:v=f'{float(v):,.6f}'.rstrip('0').rstrip('.')
                    except (ValueError,TypeError):pass
                values.append(v)
            tree.insert('','end',iid=str(i),values=values)
        def detail(event):
            if tree.identify('region',event.x,event.y)!='cell' or tree.identify_column(event.x)!='#1':return
            item=tree.identify_row(event.y)
            if not item:return
            row=rows[int(item)];window=tk.Toplevel(self.guide or self);window.title('Detalle del registro');window.geometry('700x480')
            text=tk.Text(window,wrap='word',font=('Segoe UI',11),padx=16,pady=12);text.pack(fill='both',expand=True)
            text.insert('1.0','\n\n'.join(f'{k}: {v}' for k,v in row.items()));text.configure(state='disabled')
            ttk.Button(window,text='Cerrar',command=window.destroy).pack(pady=8)
        tree.bind('<ButtonRelease-1>',detail)
        return tree

    def input_tables(self):
        import openpyxl
        path=self.state_data.get('entrada_actual')
        if not path or not Path(path).exists():return
        wb=openpyxl.load_workbook(path)
        try:
            for name,editable in [('Recursos',('importe_reportado','cantidad','costo_unitario')),('Inductores',('valor',)),('Objetos',('cantidad','ventas_netas','costo_ventas_reportado','cantidad_vendida','inventario_inicial_cantidad','inventario_inicial_valor')),('Gastos',('importe',))]:
                frame=ttk.Frame(self.results);self.results.add(frame,text='Datos · '+name)
                ttk.Label(frame,text='Doble clic en un valor para simular. La aplicación recalcula al guardar.').pack(anchor='w')
                rows=list(wb[name].values);headers=rows[0]
                labels={'id':'Código','nombre':'Elemento','importe_reportado':'Importe reportado','cantidad':'Cantidad','costo_unitario':'Costo unitario',
                        'origen':'Desde','destino':'Hacia','metodo':'Método','unidad':'Unidad del inductor','valor':'Base de reparto',
                        'ventas_netas':'Ventas netas','costo_ventas_reportado':'Costo de ventas reportado','cantidad_vendida':'Cantidad vendida',
                        'inventario_inicial_cantidad':'Inventario inicial: cantidad','inventario_inicial_valor':'Inventario inicial: valor','concepto':'Concepto','importe':'Importe'}
                display=['Ver detalles']+[h for h in headers if h!='id']
                table=ttk.Frame(frame);table.pack(fill='both',expand=True)
                tree=ttk.Treeview(table,columns=['Ver detalles',*headers],displaycolumns=display,show='headings')
                tree.grid(row=0,column=0,sticky='nsew')
                sy=ttk.Scrollbar(table,command=tree.yview);sy.grid(row=0,column=1,sticky='ns')
                sx=ttk.Scrollbar(table,orient='horizontal',command=tree.xview);sx.grid(row=1,column=0,sticky='ew')
                tree.configure(yscrollcommand=sy.set,xscrollcommand=sx.set)
                table.rowconfigure(0,weight=1);table.columnconfigure(0,weight=1)
                for col in ['Ver detalles',*headers]:tree.heading(col,text=labels.get(col,col));tree.column(col,width=180,stretch=False)
                names={n['id']:n['name'] for n in self.state_data['model']['nodes']}
                for rownum,row in enumerate(rows[1:],2):
                    values=['' if v is None else v for v in row]
                    if name=='Inductores':
                        values[:2]=[names.get(v,v) for v in values[:2]]
                        values[2]={'direct':'Directo','percentage':'Porcentaje','quantity':'Cantidad'}.get(values[2],values[2])
                    tree.insert('','end',iid=str(rownum),values=['👁',*values])
                def details(event,t=tree,n=name,h=headers,data=rows):
                    if t.identify_column(event.x)!='#1':return
                    item=t.identify_row(event.y)
                    if not item:return
                    window=tk.Toplevel(self.guide or self);window.title('Datos · '+n);window.geometry('650x440')
                    text=tk.Text(window,wrap='word',font=('Segoe UI',11),padx=12,pady=12);text.pack(fill='both',expand=True)
                    text.insert('1.0','\n\n'.join(f'{labels.get(k,k)}: {v if v is not None else "Pendiente"}' for k,v in zip(h,data[int(item)-1])))
                    text.configure(state='disabled')
                tree.bind('<ButtonRelease-1>',details)
                tree.bind('<Double-1>',lambda e,t=tree,n=name,h=headers,ed=editable,d=display:self.guard(lambda:self.edit_input(e,t,n,h,ed,d)))
        finally:wb.close()

    def edit_input(self,event,tree,sheet,headers,editable,display=None):
        import openpyxl
        if tree.identify('region',event.x,event.y)!='cell':return
        item=tree.identify_row(event.y);col=int(tree.identify_column(event.x)[1:])-1
        if display:
            if display[col] not in headers:return
            col=headers.index(display[col])
        if headers[col] not in editable:return
        value=simpledialog.askstring('Simulación',f'Nuevo valor de {headers[col]}:',parent=(self.guide or self))
        if value is None:return
        from ..nexobot.model import number
        value=number(value,headers[col]) if value.strip() else None
        path=Path(self.state_data['entrada_actual']);candidate=path.with_name('simulacion_pendiente.xlsx')
        wb=openpyxl.load_workbook(path)
        try:wb[sheet].cell(int(item),col+1).value=float(value) if value is not None else None;wb.save(candidate)
        finally:wb.close()
        result=load_and_calculate(candidate,self.account,self.state_data['project'],self.state_data['version'],self.state_data['model'])
        candidate.replace(path);self.state_data.pop('escenario_calculado',None);self.state_data['resultado']=result;self.persist();self.show_results(result)
        from ..nexobot.projects import save_run,save_version
        save_run(self.folder,self.state_data['project'],self.state_data['version'],self.state_data['model'],path,result)
        save_version(self.folder,self.state_data)

    def restore_inputs(self):
        import shutil
        current=self.state_data.get('entrada_actual')
        if not current:raise ValueError('No hay entradas importadas.')
        path=Path(current);original=path.with_name('entrada_inicial.xlsx')
        result=load_and_calculate(original,self.account,self.state_data['project'],self.state_data['version'],self.state_data['model'])
        shutil.copyfile(original,path);self.state_data.pop('escenario_calculado',None);self.state_data['resultado']=result;self.persist();self.show_results(result)
        from ..nexobot.projects import save_run,save_version
        save_run(self.folder,self.state_data['project'],self.state_data['version'],self.state_data['model'],path,result)
        save_version(self.folder,self.state_data)

    def open_version(self):
        from ..nexobot.projects import versions
        choices=versions(self.folder)
        if not choices:raise ValueError('Todavía no hay versiones guardadas.')
        window=tk.Toplevel(self.guide or self);window.title('Proyectos y versiones')
        box=ttk.Combobox(window,values=[label for label,p in choices],state='readonly',width=80);box.pack(padx=20,pady=20);box.current(0)
        def choose():
            self.state_data=read_preparation(choices[box.current()][1]);self.persist();window.destroy();self.workspace()
        ttk.Button(window,text='Abrir',command=choose).pack(pady=12)

    def open_history(self):
        from ..nexobot.projects import history,load_run
        if not self.state_data.get('project'):raise ValueError('No hay proyecto confirmado.')
        records=history(self.folder,self.state_data['project'],self.state_data['version'])
        if not records:raise ValueError('Todavía no hay ejecuciones guardadas.')
        window=tk.Toplevel(self.guide or self);window.title('Periodos y ejecuciones')
        box=ttk.Combobox(window,values=[f'{r["periodo"]} · {r["fecha"]} · ejecución {r["id"]}' for r in records],state='readonly',width=80);box.pack(padx=20,pady=20);box.current(0)
        def choose():
            model,data,result=load_run(self.folder,self.state_data['project'],self.state_data['version'],records[box.current()]['id'])
            if model!=self.state_data['model']:raise ValueError('La ejecución usa un modelo distinto.')
            directory=self.folder/self.state_data['project']/str(self.state_data['version'])
            for name in ('entrada_actual.xlsx','entrada_inicial.xlsx'):(directory/name).write_bytes(data)
            self.state_data['entrada_actual']=str(directory/'entrada_actual.xlsx');self.state_data['resultado']=result
            self.state_data.pop('escenario_calculado',None)
            from ..nexobot.projects import save_version
            self.persist();save_version(self.folder,self.state_data);window.destroy();self.show_results(result)
        ttk.Button(window,text='Abrir ejecución',command=lambda:self.guard(choose)).pack(pady=12)

    def new_project(self):
        self.stop_audio()
        if not messagebox.askyesno('Nuevo costeo','¿Iniciar un nuevo costeo independiente? Los proyectos guardados seguirán disponibles.',parent=(self.guide or self)):return
        self.stop_analysis(announce=False)
        self.state_data=fresh_state(self.state_data)
        self.persist();self.workspace()

    def export(self,extension):
        result=self.state_data.get('resultado')
        if not result:raise ValueError('Ejecute primero los cálculos.')
        path=filedialog.asksaveasfilename(defaultextension='.'+extension,parent=(self.guide or self))
        if not path:return
        from ..nexobot.exports import export_excel,export_word
        if extension=='xlsx':export_excel(path,result)
        elif extension=='png':
            from ..nexobot.dashboard import export_png
            export_png(path,result)
        else:export_word(path,result,self.account['empresa'])

    def scenario(self):
        proposal=self.state_data.get('escenario_propuesto')
        path=self.state_data.get('entrada_actual')
        if not proposal or not path:raise ValueError('Importe una plantilla y solicite a NexoBot un escenario antes de simular.')
        lines=[proposal['supuestos'],*[' · '.join(str(c[k]) for k in ('tabla','elemento','campo','variacion_porcentual'))+' %' for c in proposal['cambios']]]
        if not messagebox.askyesno('Confirmar supuestos del escenario','\n\n'.join(lines)+'\n\n¿Calcular este escenario en una copia independiente?',parent=(self.guide or self)):return
        account,folder,root=self.account,self.folder,self.accounts.root
        project,version,model=(self.state_data[key] for key in ('project','version','model'))
        def calculate(request,_publish):
            from tempfile import TemporaryDirectory
            from ..nexobot.scenarios import run
            started=perf_counter()
            with TemporaryDirectory() as temp:
                result=run(path,temp,account,project,version,model,proposal)
                request.check()
                scenario=next((Path(temp)/project/str(version)/'escenarios').iterdir())
                data=(scenario/'entradas.xlsx').read_bytes()
            measure(root,'calculo',started)
            return result,data
        def save(payload):
            result,data=payload
            destination=folder/project/str(version)/'escenarios'/uuid.uuid4().hex
            destination.mkdir(parents=True)
            (destination/'entradas.xlsx').write_bytes(data)
            (destination/'resultado.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
            self.state_data['escenario_calculado']=result;self.persist()
            frame=ttk.Frame(self.results);self.results.add(frame,text='Escenario calculado')
            ttk.Label(frame,text=proposal['supuestos'],wraplength=650).pack(anchor='w',padx=8,pady=8)
            self.result_table(frame,result['comparacion']);self.tabs.select(self.work);self.results.select(frame)
            self.append('Aplicación','Escenario calculado en una copia.\n'+'\n'.join(f'{r["Objeto"]}: costo base {r["Costo base"]}; escenario {r["Costo escenario"]}; variación {r["Variación del costo"]}.' for r in result['comparacion']))
        self.background(calculate,save,'Calculando el escenario')

    def settings(self):
        window=tk.Toplevel(self.guide or self)
        window.title('Configuración IA')
        window.geometry('550x430')
        self.client.reload()
        form=ttk.Frame(window,padding=18)
        form.pack(fill='both',expand=True)
        form.columnconfigure(1,weight=1)
        entries={}
        for row,(key,label) in enumerate((
            ('model','Modelo de OpenAI'),('budget','Presupuesto mensual (US$)'),
            ('input_price','Entrada (US$ / millón de tokens)'),('cached_input_price','Entrada en caché (US$ / millón)'),
            ('output_price','Salida (US$ / millón de tokens)'),
        )):
            ttk.Label(form,text=label).grid(row=row,column=0,sticky='w',pady=4)
            entry=ttk.Entry(form)
            entry.insert(0,str(self.client.config[key]))
            entry.grid(row=row,column=1,sticky='ew',padx=(12,0),pady=4)
            entries[key]=entry
        ttk.Label(form,text='Elija un modelo que admita Responses, salidas estructuradas e imágenes. Si lo cambia, actualice sus tarifas de referencia.',
                  wraplength=495).grid(row=5,column=0,columnspan=2,sticky='w',pady=10)
        ttk.Label(form,text=self.client.usage_text(),wraplength=495).grid(row=6,column=0,columnspan=2,sticky='w',pady=(0,8))
        ttk.Label(form,text='Estimación local para avisos. No limita las consultas ni representa la factura de OpenAI.',
                  wraplength=495).grid(row=7,column=0,columnspan=2,sticky='w')
        def save():
            try:
                import math
                import re
                config=dict(self.client.config)
                model=entries['model'].get().strip()
                if not re.fullmatch(r'[a-zA-Z0-9_.:-]{1,150}',model) or model.startswith('sk-'):
                    raise ValueError('Escriba un identificador válido de modelo.')
                config['model']=model
                for key in ('budget','input_price','cached_input_price','output_price'):
                    amount=float(entries[key].get())
                    if not math.isfinite(amount) or amount<0 or (key=='budget' and amount==0):
                        raise ValueError('El presupuesto debe ser positivo y las tarifas no pueden ser negativas.')
                    config[key]=amount
                path=self.accounts.root/'nexobot.json'
                temp=path.with_suffix('.tmp')
                temp.write_text(json.dumps(config),encoding='utf-8')
                temp.replace(path)
                self.client.reload()
                self.status.configure(text=self.client.usage_text())
                window.destroy()
            except Exception as exc:messagebox.showerror('Configuración',str(exc),parent=window)
        ttk.Button(form,text='Guardar',command=save).grid(row=8,column=1,sticky='e',pady=12)

    def new_version(self):
        from ..nexobot.projects import next_version
        if self.state_data.get('project'):
            self.state_data['version']=next_version(self.folder,self.state_data['project'],self.state_data.get('version',1))
        else:self.state_data['version']=1
        self.state_data['fase']='modelo'
        for key in ('resultado','entrada_actual','plantilla','plantilla_editada','entradas_confirmadas',
                    'supuestos_confirmados','pendientes_validacion','plan_plantilla','estimaciones_plantilla',
                    'escenario_propuesto','escenario_calculado'):
            self.state_data.pop(key,None)
        for tab in self.results.tabs():self.results.nametowidget(tab).destroy()
        self.persist();self.tabs.select(0)

    def legacy(self):
        from .main_window import CostosABCSession
        from .nexobot_panel import install
        if self.classic is None:
            directory=self.folder/'frenosa'
            migrated=directory/'migrado'/'modelo1.sqlite'
            db=migrated if migrated.exists() else directory/'modelo1.sqlite'
            classic=CostosABCSession(self,db,nexi_account=self.account['id'])
            classic.nombre_registrado=self.account['nombre']
            classic.title(f'Sistema ABC · {self.account["empresa"]}')
            classic.protocol('WM_DELETE_WINDOW',self.close_session)
            install(classic,guide=self.open_guide,account_root=self.accounts.root,client=self.client)
            ttk.Button(classic.header_frame,text='Cerrar sesión',command=self.logout).grid(row=2,column=3,sticky='e',padx=8,pady=(0,6))
            self.classic=classic
        self.classic.deiconify()
        self.classic.lift()
        self.withdraw()
        if self.guide:
            self.close_guide()

    def open_guide(self,attach=False):
        if self.guide is None:
            self.workspace()
        self.guide.deiconify()
        self.guide.lift()
        if attach:
            self.guard(self.attach,replace=True)

    def stop_audio(self):
        chat=getattr(self,'chat',None)
        if chat is not None and chat.winfo_exists():
            chat.stop_audio()
            chat.cancel_dictation()

    def close_guide(self):
        self.stop_audio()
        self.stop_analysis(announce=False)
        self.persist()
        if self.guide is not None:
            for child in self.guide.winfo_children():
                if isinstance(child,tk.Toplevel):
                    child.destroy()
            self.guide.withdraw()
        if self.classic:
            self.classic.deiconify()
            self.classic.lift()

    def destroy_guide(self):
        self.stop_analysis(announce=False)
        if self.guide is not None:
            self.guide.destroy()
            self.guide=None

    def migrate(self):
        if not messagebox.askyesno('Asignación de datos','¿Confirma que los datos Frenosa anteriores pertenecen a esta cuenta?',parent=(self.guide or self)):return
        path=filedialog.askopenfilename(filetypes=[('Base SQLite','*.sqlite')],parent=(self.guide or self))
        if path:
            directory=self.folder/'frenosa'
            target=directory/'modelo1.sqlite'
            if self.classic or target.exists():
                target=directory/'migrado'/'modelo1.sqlite'
            migrate_legacy(path,target)
            self.destroy_guide()
            if self.classic:
                self.classic.destroy()
                self.classic=None
            messagebox.showinfo('Migración','Base copiada y respaldo creado.',parent=(self.guide or self))
            self.legacy()

    def logout(self):
        self.destroy_guide()
        self.persist()
        if self.classic:
            self.classic.destroy()
            self.classic=None
        self.state_data = {}
        self.login_screen()
        self.deiconify()


def run():
    app=NexoApp();app.mainloop()
