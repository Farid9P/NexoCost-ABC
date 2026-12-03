"""Acceso local y preparación guiada de proyectos ABC."""
import json
import queue
import threading
import uuid
import tkinter as tk
from pathlib import Path
from tkinter import ttk, filedialog, messagebox, simpledialog
from ..nexobot.accounts import Accounts, read_state, save_state, migrate_legacy
from ..nexobot.client import Client
from ..nexobot.model import default_model, validate_model
from ..nexobot.sources import inspect_excel
from ..nexobot.templates import generate, load_and_calculate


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
        self.accounts=Accounts(root);self.account=None;self.legacy_process=None;self.events=queue.Queue();self.busy=False
        self.protocol('WM_DELETE_WINDOW',self.close_session)
        self.after(100,self.poll)
        self.login_screen()

    def destroy(self):
        for ident in self.tk.call('after','info'):
            try:self.after_cancel(ident)
            except tk.TclError:pass
        super().destroy()

    def clear(self):
        for child in self.winfo_children():child.destroy()

    def close_session(self):
        if self.legacy_process and self.legacy_process.poll() is None:
            messagebox.showinfo('Cerrar aplicación','Cierre primero la ventana del Modelo 1 compatible.',parent=self);return
        if self.account:self.persist()
        self.destroy()

    def login_screen(self):
        self.clear();self.account=None
        frame=ttk.Frame(self,padding=40);frame.pack(expand=True)
        ttk.Label(frame,text='Bienvenido al Sistema ABC',font=('Segoe UI',22,'bold')).pack(pady=15)
        self.fields={}
        for label,secret in [('Usuario',False),('Contraseña',True),('Empresa (registro)',False)]:
            ttk.Label(frame,text=label).pack(anchor='w');entry=ttk.Entry(frame,width=45,show='•' if secret else '')
            entry.pack(pady=(0,10));self.fields[label]=entry
        self.kind=ttk.Combobox(frame,values=['Manufacturera','Comercializadora','Servicios','Otra'],state='readonly',width=42)
        self.kind.set('Manufacturera');self.kind.pack(pady=10)
        ttk.Button(frame,text='Iniciar sesión',command=lambda:self.authenticate(False)).pack(fill='x',pady=5)
        ttk.Button(frame,text='Registrarse',command=lambda:self.authenticate(True)).pack(fill='x',pady=5)

    def authenticate(self,register):
        try:
            name=self.fields['Usuario'].get();password=self.fields['Contraseña'].get()
            self.account=(self.accounts.register(name,password,self.fields['Empresa (registro)'].get(),self.kind.get()) if register else self.accounts.login(name,password))
            self.folder=self.accounts.workspace(self.account);self.state_data=read_state(self.folder)
            self.workspace()
        except Exception as exc:messagebox.showerror('Acceso',str(exc),parent=self)

    def persist(self):save_state(self.folder,self.state_data)

    def workspace(self):
        self.clear()
        header=ttk.Frame(self,padding=12);header.pack(fill='x')
        ttk.Label(header,text=f'Bienvenido, {self.account["nombre"]} · {self.account["empresa"]}',font=('Segoe UI',14,'bold')).pack(side='left')
        ttk.Button(header,text='Cerrar sesión',command=self.logout).pack(side='right')
        ttk.Button(header,text='Configuración IA',command=self.settings).pack(side='right',padx=8)
        body=ttk.PanedWindow(self,orient='horizontal');body.pack(fill='both',expand=True,padx=12,pady=8)
        def initial_split(event):
            if event.width>500 and not getattr(body,'split_ready',False):
                body.split_ready=True
                self.after_idle(lambda:body.sashpos(0,int(event.width*.64)) if body.winfo_exists() else None)
        body.bind('<Configure>',initial_split)
        workspace=ttk.Frame(body,width=740);workspace.pack_propagate(False);body.add(workspace,weight=3)
        self.tabs=ttk.Notebook(workspace);self.tabs.pack(fill='both',expand=True)
        sidebar=ttk.Frame(body,padding=10,width=370);sidebar.pack_propagate(False);body.add(sidebar,weight=2)
        ttk.Label(sidebar,text='NexoBot',font=('Segoe UI',16,'bold')).pack(anchor='w')
        prep=ttk.Frame(self.tabs,padding=12);self.tabs.add(prep,text='Llenar y validar datos de la empresa')
        controls=ttk.Frame(prep);controls.pack(fill='x')
        actions=[('Adjuntar Excel',self.attach),('Confirmar datos',self.confirm_sources),('Modelo 1',self.model_one),('Adjuntar imagen',self.image),('Confirmar modelo',self.confirm_model),('Guardar plantilla',self.template),('Continuar',self.continue_project)]
        for i,(text,fn) in enumerate(actions):ttk.Button(controls,text=text,command=lambda f=fn:self.guard(f)).grid(row=i//4,column=i%4,padx=4,pady=4,sticky='ew')
        if DND_FILES:
            prep.drop_target_register(DND_FILES)
            prep.dnd_bind('<<Drop>>',lambda e:self.guard(lambda:self.attach(self.tk.splitlist(e.data))))
        graph=ttk.Frame(prep);graph.pack(fill='both',expand=True,pady=8)
        self.diagram=tk.Canvas(graph,height=280,bg='#F0FDFA',highlightthickness=0)
        self.diagram.grid(row=0,column=0,sticky='nsew')
        sx=ttk.Scrollbar(graph,orient='horizontal',command=self.diagram.xview);sx.grid(row=1,column=0,sticky='ew')
        sy=ttk.Scrollbar(graph,command=self.diagram.yview);sy.grid(row=0,column=1,sticky='ns')
        self.diagram.configure(xscrollcommand=sx.set,yscrollcommand=sy.set)
        graph.rowconfigure(0,weight=1);graph.columnconfigure(0,weight=1)
        self.chat=tk.Text(sidebar,wrap='word',width=36,height=17,bg='#F8FAFC',fg='#0F172A',font=('Segoe UI',11),state='disabled')
        self.chat.pack(fill='both',expand=True)
        for m in self.state_data['mensajes']:self.append(m['role'],m['text'],False)
        if not self.state_data['mensajes']:self.append('NexoBot','Le ayudaré a revisar sus fuentes, definir el modelo ABC y preparar la plantilla. Adjunte los Excel de su empresa. Los datos faltantes se señalarán para completar.')
        line=ttk.Frame(sidebar);line.pack(fill='x',pady=8)
        self.question=ttk.Entry(line);self.question.pack(side='left',fill='x',expand=True);self.question.bind('<Return>',lambda e:self.send())
        ttk.Button(line,text='Enviar',command=self.send).pack(side='left',padx=6)
        ttk.Button(sidebar,text='Buscar empresa en internet',command=lambda:self.send(web=True)).pack(anchor='w',pady=4)
        ttk.Button(sidebar,text='Revisar escenario propuesto',command=lambda:self.guard(self.scenario)).pack(anchor='w',pady=4)
        ttk.Label(sidebar,wraplength=330,text='Puede preguntar: ¿Qué datos faltan? · ¿Qué significa este inductor? · ¿Cómo interpreto los resultados?').pack(anchor='w')
        self.status=ttk.Label(sidebar,text=Client(self.accounts.root).usage_text(),wraplength=340);self.status.pack(anchor='w')
        self.work=ttk.Frame(self.tabs,padding=12);self.tabs.add(self.work,text='Pantalla inicial')
        toolbar=ttk.Frame(self.work);toolbar.pack(fill='x')
        for index,(text,fn) in enumerate([('Cargar plantilla y calcular',self.calculate),('Modelo 1 compatible',self.legacy),('Migrar base anterior',self.migrate),('Nueva versión del modelo',self.new_version),('Exportar Excel',lambda:self.export('xlsx')),('Exportar Word',lambda:self.export('docx')),('Abrir proyecto o versión',self.open_version),('Nuevo proyecto',self.new_project),('Historial de periodos',self.open_history),('Restablecer entradas',self.restore_inputs)]):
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

    def guard(self,fn):
        if self.busy:return messagebox.showinfo('NexoBot','Espere a que termine el análisis.',parent=self)
        try:fn()
        except Exception as exc:
            self.state_data['ultimo_error']=str(exc);self.persist()
            self.append('Aplicación',str(exc)+' Puede pedir a NexoBot que explique este error.')
            messagebox.showerror('Revisar datos',str(exc),parent=self)

    def append(self,role,text,save=True):
        label=self.account['nombre'] if role=='Usuario' else role
        self.chat.configure(state='normal');self.chat.insert('end',f'{label}: {text}\n\n');self.chat.see('end');self.chat.configure(state='disabled')
        if save:self.state_data['mensajes'].append({'role':role,'text':text});self.persist()

    def background(self,fn,callback):
        self.busy=True;self.status.configure(text='NexoBot está trabajando…')
        def run():
            try:self.events.put((callback,fn(),None))
            except Exception as exc:self.events.put((callback,None,str(exc)))
        threading.Thread(target=run,daemon=True).start()

    def poll(self):
        try:
            callback,value,error=self.events.get_nowait();self.busy=False
            self.status.configure(text=Client(self.accounts.root).usage_text())
            if error:self.append('NexoBot',error)
            else:
                try:callback(value)
                except Exception as exc:self.append('NexoBot',str(exc))
        except queue.Empty:pass
        self.after(100,self.poll)

    def attach(self,paths=None):
        paths=paths or filedialog.askopenfilenames(filetypes=[('Excel','*.xlsx')],parent=self)
        if not paths:return
        def done(sources):
            old_hashes={s['sha256'] for s in self.state_data['fuentes']}
            if all(s['sha256'] in old_hashes for s in sources) and self.state_data.get('perfil_propuesto'):
                from ..nexobot.contracts import profile_text
                self.append('NexoBot','Estos archivos no cambiaron. Reutilizo el análisis guardado:\n'+profile_text(self.state_data['perfil_propuesto']))
                return
            if self.state_data['fase']=='listo':self.new_version()
            names={s['archivo'] for s in sources}
            existing={s['sha256']:s for s in self.state_data['fuentes'] if s['archivo'] not in names}
            existing.update({s['sha256']:s for s in sources});self.state_data['fuentes']=list(existing.values())
            self.state_data.pop('entradas_propuestas',None);self.state_data.pop('entradas_confirmadas',None)
            self.state_data['fase']='fuentes';self.state_data['datos_confirmados']=False;self.state_data.pop('interpretacion',None);self.state_data.pop('perfil_propuesto',None);self.persist()
            self.append('NexoBot','Archivos leídos: '+', '.join(s['archivo'] for s in sources)+'. Revisaré periodos, objetos, duplicidades y pendientes.')
            self.send(question_override='Analice las fuentes adjuntas y prepare el perfil de la empresa con periodos, objetos, sistema actual, evidencias y datos pendientes. No proponga todavía un modelo.')
        def inspect():
            import shutil
            directory=self.folder/'fuentes';directory.mkdir(exist_ok=True)
            sources=[]
            for p in paths:
                source=inspect_excel(p)
                target=directory/(source['sha256']+'.xlsx')
                if not target.exists():shutil.copyfile(p,target)
                sources.append(source)
            return sources
        self.background(inspect,done)

    def confirm_sources(self):
        if not self.state_data['fuentes']:raise ValueError('Adjunte las fuentes primero.')
        if not self.state_data.get('perfil_propuesto'):raise ValueError('Pida a NexoBot analizar los archivos antes de confirmar.')
        if messagebox.askyesno('Confirmar datos','¿Confirma la interpretación y los pendientes mostrados por NexoBot?',parent=self):
            self.state_data['perfil_confirmado']={**self.state_data['perfil_propuesto'],'estado':'confirmado'};self.state_data['datos_confirmados']=True;self.state_data['fase']='modelo';self.persist();self.append('NexoBot','Datos confirmados. Elija Modelo 1 o describa el modelo deseado, con una imagen si lo necesita.')

    def model_one(self):
        if self.state_data['fase']=='fuentes':raise ValueError('Confirme primero los datos.')
        if self.state_data['fase']=='listo':self.new_version()
        self.state_data['model']=default_model();self.state_data['fase']='modelo';self.persist();self.draw(self.state_data['model'])
        self.append('NexoBot','Se propone EC → AC → OC. Describa los recursos, actividades y objetos reales para reemplazar los elementos por definir antes de confirmar.')
        self.send(question_override='Prepare el Modelo 1 EC → AC → OC a partir del perfil confirmado y los elementos de las fuentes. Identifique propuestas y pendientes; no invente cifras. Devuelva el modelo para que yo lo revise.')

    def image(self):
        path=filedialog.askopenfilename(filetypes=[('Imagen','*.png *.jpg *.jpeg *.webp')],parent=self)
        if path:
            import shutil
            target=self.folder/(uuid.uuid4().hex+Path(path).suffix.lower());shutil.copyfile(path,target)
            self.state_data['imagen']=str(target);self.persist();self.append('NexoBot','Imagen adjunta. Describa qué desea interpretar y pulse Enviar.')

    def send(self,web=False,question_override=None):
        if self.busy:return
        question=question_override or self.question.get().strip() or ('Busque información pública de esta empresa y cite las fuentes.' if web else 'Analice las fuentes adjuntas: periodos, objetos, sistema actual, duplicidades y pendientes.')
        self.question.delete(0,'end');self.append('Usuario',question)
        context={'empresa':self.account['empresa'],'tipo':self.account['tipo'],'fase':self.state_data['fase'],'perfil_confirmado':self.state_data.get('perfil_confirmado'),'fuentes':self.state_data['fuentes'],'modelo':self.state_data.get('model'),'entradas_propuestas':self.state_data.get('entradas_propuestas'),'resultado':self.state_data.get('resultado'),'error_validacion':self.state_data.get('ultimo_error'),'historial':self.state_data['mensajes'][-8:]}
        from ..nexobot.local_answers import answer
        context['nombre_registrado']=self.account['nombre']
        context['escenario_calculado']=self.state_data.get('escenario_calculado')
        local=answer(question,self.state_data.get('resultado'))
        if local:
            self.append('NexoBot',local);return
        image=self.state_data.get('imagen')
        def done(answer):
            self.append('NexoBot',answer['respuesta']+'\n'+'\n'.join('Pendiente: '+p for p in answer['pendientes']))
            self.state_data['interpretacion']=answer
            if answer.get('escenario_json'):
                from ..nexobot.scenarios import validate
                proposal=validate(json.loads(answer['escenario_json']))
                self.state_data['escenario_propuesto']=proposal
                self.append('Aplicación','Hay un escenario propuesto. Revise sus supuestos y confirme con Revisar escenario propuesto. Su impacto todavía no se ha calculado.')
            if answer.get('perfil_json') and self.state_data['fase']!='listo':
                from ..nexobot.contracts import parse_profile,profile_text
                profile=parse_profile(answer['perfil_json'])
                previous=self.state_data.get('perfil_propuesto')
                self.state_data['perfil_propuesto']=profile
                if previous!=profile:
                    self.state_data['datos_confirmados']=False
                    self.state_data['fase']='fuentes'
                self.append('NexoBot',profile_text(self.state_data['perfil_propuesto'])+'\nRevise estos datos antes de pulsar Confirmar datos.')
            if answer['modelo_json'] and self.state_data['fase']!='listo':
                model=json.loads(answer['modelo_json']);validate_model(model)
                self.state_data.pop('entradas_propuestas',None);self.state_data.pop('entradas_confirmadas',None)
                self.state_data['model']=model;self.state_data['fase']='modelo';self.draw(model)
            if answer.get('datos_json') and self.state_data.get('model') and self.state_data['fase']!='listo':
                from ..nexobot.mappings import resolve,describe
                rows=resolve(json.loads(answer['datos_json']),self.folder,self.state_data['fuentes'],self.state_data['model'])
                self.state_data['entradas_propuestas']=rows;self.state_data.pop('entradas_confirmadas',None);self.state_data['fase']='modelo'
                self.append('Aplicación','Datos leídos de las celdas fuente para revisar antes de confirmar el modelo:\n'+describe(rows))
            self.state_data.pop('imagen',None);self.persist()
            client=Client(self.accounts.root)
            self.status.configure(text=client.usage_text())
        self.background(lambda:Client(self.accounts.root).ask(question,context,[image] if image else [],web),done)

    def draw(self,model):
        from ..nexobot.diagram import positions
        self.diagram.delete('all');points=positions(model)
        for e in model['edges']:
            a,b=points[e['source']],points[e['target']];self.diagram.create_line(a[0]+85,a[1],b[0]-85,b[1],arrow='last',fill='#0F766E',width=2)
        for node in model['nodes']:
            x,y=points[node['id']];self.diagram.create_rectangle(x-85,y-35,x+85,y+35,fill='#CCFBF1',outline='#0F766E')
            self.diagram.create_text(x,y,text=node['type']+' · '+node['name'],width=160,font=('Segoe UI',10))
        self.diagram.configure(scrollregion=self.diagram.bbox('all'))

    def confirm_model(self):
        if not self.state_data.get('datos_confirmados'):raise ValueError('Confirme primero la interpretación de los datos.')
        model=self.state_data.get('model');validate_model(model or {})
        if any('por definir' in n['name'].lower() for n in model['nodes']):raise ValueError('Indique los nombres reales de los elementos antes de confirmar.')
        if messagebox.askyesno('Confirmar modelo','¿Confirma la descripción y las rutas del gráfico?',parent=self):
            if self.state_data.get('entradas_propuestas'):
                from ..nexobot.mappings import describe
                if not messagebox.askyesno('Confirmar datos de la plantilla','Revise que cada dato corresponde al periodo, moneda y elemento correctos:\n\n'+describe(self.state_data['entradas_propuestas']),parent=self):return
                self.state_data['entradas_confirmadas']=[{**r,'estado':'confirmada'} for r in self.state_data['entradas_propuestas']]
            self.state_data['fase']='plantilla';self.state_data.setdefault('project',uuid.uuid4().hex);self.state_data.setdefault('version',1);self.persist()

    def template(self):
        if self.state_data['fase'] not in ('plantilla','listo'):raise ValueError('Confirme el modelo antes de generar la plantilla.')
        path=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile='Plantilla_ABC.xlsx',parent=self)
        if not path:return
        from ..nexobot.diagram import export_png
        export_png(self.state_data['model'],str(Path(path).with_suffix('.png')))
        generate(path,self.account,self.state_data['project'],self.state_data['version'],self.state_data['model'],self.state_data.get('perfil_confirmado'),self.state_data.get('entradas_confirmadas',[]))
        self.state_data['plantilla']=path;self.state_data['fase']='listo';self.persist();
        from ..nexobot.projects import save_version
        save_version(self.folder,self.state_data)
        self.append('NexoBot','Plantilla guardada. Complete las celdas pendientes con datos reales y pulse Continuar.')

    def continue_project(self):
        if self.state_data['fase']!='listo':raise ValueError('Guarde primero la plantilla confirmada.')
        self.tabs.select(self.work)

    def calculate(self):
        if self.state_data['fase']!='listo':raise ValueError('Complete la preparación del modelo.')
        path=filedialog.askopenfilename(filetypes=[('Plantilla Excel','*.xlsx')],parent=self)
        if not path:return
        result=load_and_calculate(path,self.account,self.state_data['project'],self.state_data['version'],self.state_data['model'])
        import shutil
        working=self.folder/self.state_data['project']/str(self.state_data['version'])
        working.mkdir(parents=True,exist_ok=True)
        shutil.copyfile(path,working/'entrada_inicial.xlsx')
        shutil.copyfile(path,working/'entrada_actual.xlsx')
        self.state_data['entrada_actual']=str(working/'entrada_actual.xlsx')
        self.state_data.pop('escenario_calculado',None)
        self.state_data['resultado']=result;self.persist()
        from ..nexobot.projects import save_run
        save_run(self.folder,self.state_data['project'],self.state_data['version'],self.state_data['model'],path,result)
        from ..nexobot.projects import save_version
        save_version(self.folder,self.state_data)
        self.show_results(result)

    def show_results(self,result):
        previous=self.results.tab(self.results.select(),'text') if self.results.select() else None
        for tab in self.results.tabs():self.results.nametowidget(tab).destroy()
        groups={}
        types={n['id']:n['type'] for n in self.state_data.get('model',{}).get('nodes',[])}
        for row in result.get('asignaciones',[]):
            key=f"{types.get(row['Origen'],'EC')} → {types.get(row['Destino'],'OC')}"
            groups.setdefault(key,[]).append(row)
        groups.update({key:result.get(key,[]) for key in ('objetos','estado_resultados','gastos','resumen')})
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
            row=rows[int(item)];window=tk.Toplevel(self);window.title('Detalle del registro');window.geometry('700x480')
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
                    window=tk.Toplevel(self);window.title('Datos · '+n);window.geometry('650x440')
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
        value=simpledialog.askstring('Simulación',f'Nuevo valor de {headers[col]}:',parent=self)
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
        window=tk.Toplevel(self);window.title('Proyectos y versiones')
        box=ttk.Combobox(window,values=[label for label,p in choices],state='readonly',width=80);box.pack(padx=20,pady=20);box.current(0)
        def choose():
            self.state_data=json.loads(choices[box.current()][1].read_text(encoding='utf-8'));self.persist();window.destroy();self.workspace()
        ttk.Button(window,text='Abrir',command=choose).pack(pady=12)

    def open_history(self):
        from ..nexobot.projects import history,load_run
        if not self.state_data.get('project'):raise ValueError('No hay proyecto confirmado.')
        records=history(self.folder,self.state_data['project'],self.state_data['version'])
        if not records:raise ValueError('Todavía no hay ejecuciones guardadas.')
        window=tk.Toplevel(self);window.title('Periodos y ejecuciones')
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
        if not messagebox.askyesno('Nuevo proyecto','¿Crear un proyecto independiente para esta empresa?',parent=self):return
        self.state_data={'fase':'fuentes','fuentes':[],'mensajes':[]};self.persist();self.workspace()

    def export(self,extension):
        result=self.state_data.get('resultado')
        if not result:raise ValueError('Ejecute primero los cálculos.')
        path=filedialog.asksaveasfilename(defaultextension='.'+extension,parent=self)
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
        if not messagebox.askyesno('Confirmar supuestos del escenario','\n\n'.join(lines)+'\n\n¿Calcular este escenario en una copia independiente?',parent=self):return
        from ..nexobot.scenarios import run
        result=run(path,self.folder,self.account,self.state_data['project'],self.state_data['version'],self.state_data['model'],proposal)
        self.state_data['escenario_calculado']=result;self.persist()
        frame=ttk.Frame(self.results);self.results.add(frame,text='Escenario calculado')
        ttk.Label(frame,text=proposal['supuestos'],wraplength=650).pack(anchor='w',padx=8,pady=8)
        self.result_table(frame,result['comparacion']);self.tabs.select(self.work);self.results.select(frame)
        self.append('Aplicación','Escenario calculado en una copia.\n'+'\n'.join(f'{r["Objeto"]}: costo base {r["Costo base"]}; escenario {r["Costo escenario"]}; variación {r["Variación del costo"]}.' for r in result['comparacion']))

    def settings(self):
        window=tk.Toplevel(self);window.title('Configuración IA');window.geometry('540x380')
        budget=ttk.Entry(window);budget.insert(0,str(Client(self.accounts.root).config['budget']))
        ttk.Label(window,text='Presupuesto mensual estimado en dólares').pack(pady=10);budget.pack()
        ttk.Label(window,text='Es una referencia para avisos. No bloquea consultas ni reduce la capacidad de NexoBot.',wraplength=490).pack(padx=20,pady=12)
        usage=ttk.Label(window,text='',wraplength=490);usage.pack(padx=20,pady=8)
        def refresh():
            if window.winfo_exists():
                usage.configure(text=Client(self.accounts.root).usage_text());self.after(2000,refresh)
        refresh()
        ttk.Label(window,text='Estimación local de esta instalación; no es el saldo ni la factura de OpenAI Billing.',wraplength=490).pack(padx=20,pady=8)
        def save():
            try:
                amount=float(budget.get())
                import math
                if not math.isfinite(amount) or amount<=0:raise ValueError('Use un presupuesto mayor que cero.')
                client=Client(self.accounts.root);client.config['budget']=amount
                (self.accounts.root/'nexobot.json').write_text(json.dumps(client.config),encoding='utf-8')
                self.status.configure(text=client.usage_text());window.destroy()
            except Exception as exc:messagebox.showerror('Configuración',str(exc),parent=window)
        ttk.Button(window,text='Guardar',command=save).pack(pady=15)

    def new_version(self):
        from ..nexobot.projects import next_version
        if self.state_data.get('project'):
            self.state_data['version']=next_version(self.folder,self.state_data['project'],self.state_data.get('version',1))
        else:self.state_data['version']=1
        self.state_data['fase']='modelo'
        for key in ('resultado','entrada_actual','plantilla','entradas_confirmadas','escenario_propuesto','escenario_calculado'):self.state_data.pop(key,None)
        for tab in self.results.tabs():self.results.nametowidget(tab).destroy()
        self.persist();self.tabs.select(0)

    def legacy(self):
        # Abrir el motor comprobado en proceso independiente con una base exclusiva.
        import subprocess,sys
        db=self.folder/'frenosa'/'modelo1.sqlite';db.parent.mkdir(exist_ok=True)
        if self.legacy_process and self.legacy_process.poll() is None:raise ValueError('El módulo compatible ya está abierto.')
        self.legacy_process=subprocess.Popen([sys.executable,'-m','app.main','--workspace',str(db),'--usuario',self.account['nombre'],'--empresa',self.account['empresa']],creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))

    def migrate(self):
        if not messagebox.askyesno('Asignación de datos','¿Confirma que los datos Frenosa anteriores pertenecen a esta cuenta?',parent=self):return
        path=filedialog.askopenfilename(filetypes=[('Base SQLite','*.sqlite')],parent=self)
        if path:migrate_legacy(path,self.folder/'frenosa'/'modelo1.sqlite');messagebox.showinfo('Migración','Base copiada y respaldo creado.',parent=self)

    def logout(self):
        if self.legacy_process and self.legacy_process.poll() is None:return messagebox.showinfo('Cerrar sesión','Cierre primero la ventana del Modelo 1 compatible.',parent=self)
        if self.busy:return messagebox.showinfo('NexoBot','Espere a que termine la consulta antes de cerrar sesión.',parent=self)
        self.persist();self.login_screen()


def run():
    app=NexoApp();app.mainloop()
