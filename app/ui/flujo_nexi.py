"""Entrada, selección de periodo y módulos clásicos para plantillas del grafo ABC."""
from pathlib import Path
from tkinter import messagebox
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from ..analisis_periodos import leer_periodo_excel
from ..model_availability import CostingModelStatus
from ..nexobot import classic
from ..nexobot.aggregate import present_objects
from .nexi_functions import NexiFunctionsMixin


NEXI_TYPE = 'Periodos de Nexi'
TABLES = {
    'Empresa':'Identidad','Periodo':'Periodo','Elementos de costo':'Recursos','Centros de costos':'Centros',
    'Actividades':'Actividades','Objetos de costo':'Objetos','Inductores':'Inductores',
    'Gastos':'Gastos','Inventarios':'Inventarios','Compras y movimientos':'Compras','Kardex':'Kardex','Procedencia':'Procedencia',
    'Supuestos aprobados':'Supuestos ABC','Evidencias del Excel':'Datos fuente ABC',
    'Relaciones':'Relaciones ABC','Observaciones':'Observaciones fuente',
}


class FlujoNexiMixin(NexiFunctionsMixin):
    nexi_account = None
    nexi_selection = None
    nexi_result = None
    nexi_files = ()

    def set_excel_paths(self, paths):
        if not paths:
            return
        paths=list(paths)
        labels=[]
        for path in paths:
            try:
                period=leer_periodo_excel(path)
            except Exception:
                from ..nexobot.guided import workbook_kind
                try:
                    if workbook_kind(path)=='final':
                        labels.append(f'{Path(path).name} · revise el periodo durante la validación')
                except (OSError,ValueError,BadZipFile,InvalidFileException):
                    pass
                continue
            if period.get('formato')=='nexi':
                labels.append(f'{Path(path).name} · {period["periodo_id"]} · {period["moneda"]}')
        self.nexi_files=tuple(labels)
        if not labels:
            return super().set_excel_paths(paths)
        self.archivos_excel=paths
        self.archivos_periodo={}
        self.is_excel_validated=False
        self.validated_excel_path=None
        self.excel_path.set(f'{len(paths)} archivo(s): '+', '.join(Path(path).name for path in paths))
        self.archivos_info_var.set(' | '.join(labels))
        self.status_text.set('Plantillas de Nexi seleccionadas. Valide la estructura antes de importar.')

    def validate_excel(self):
        if not self.nexi_files:
            return super().validate_excel()
        notes=[]
        valid=True
        for path in self.archivos_excel:
            try:
                template,_=classic.read(path,self.nexi_account)
                if template is None:
                    raise ValueError('Seleccione los Excel maestros tradicionales en un grupo independiente.')
                label=f'{Path(path).name} · {template.period["periodo_id"]} · estructura válida'
                if template.pending:
                    label+=f' · {len(template.pending)} campos indispensables pendientes para calcular'
                notes.append(label)
            except Exception as exc:
                valid=False
                notes.append(f'{Path(path).name} · {exc}')
        self.is_excel_validated=valid
        self.validated_excel_path=self.excel_path.get() if valid else None
        self.status_text.set('Validación de plantillas terminada.')
        (messagebox.showinfo if valid else messagebox.showerror)('Validar estructura','\n'.join(notes),parent=self)

    def import_excel(self):
        if not self.nexi_files:
            return super().import_excel()
        if not self.is_excel_validated or self.validated_excel_path!=self.excel_path.get():
            messagebox.showwarning('Importación','Valide primero la estructura de las plantillas seleccionadas.',parent=self)
            return
        selected=[]
        notes=[]
        for path in self.archivos_excel:
            try:
                ident,created,_=classic.import_template(path,self.db_path,self.nexi_account)
                selected.append(ident)
                text='Importada a SQLite' if created else 'Ya importada. Se conserva el registro existente'
                notes.append(f'{Path(path).name} · {text}')
            except Exception as exc:
                notes.append(f'{Path(path).name} · {exc}')
        self.recargar_meses_cargados()
        if selected:
            self.is_excel_imported=True
            self.tipo_analisis_var.set(NEXI_TYPE)
            self.actualizar_opciones_periodo()
        (messagebox.showinfo if selected else messagebox.showerror)('Importar a SQLite','\n'.join(notes),parent=self)

    def recargar_meses_cargados(self):
        self.nexi_imports=classic.imports(self.db_path,self.nexi_account)
        super().recargar_meses_cargados()
        if not self.nexi_imports:
            return
        self.tipo_combo.configure(values=[*self._ventanas,NEXI_TYPE],state='readonly')
        if not self._ventanas:
            self.tipo_analisis_var.set(NEXI_TYPE)
            self.actualizar_opciones_periodo()

    def actualizar_opciones_periodo(self):
        self.switch_proposal_period(None)
        self.nexi_selection=None
        self.nexi_result=None
        self.nexi_dirty=False
        self.analisis_payload=None
        self.restore_classic_widgets()
        if self.tipo_analisis_var.get()!=NEXI_TYPE:
            self.quitar_button.configure(state='normal' if self.meses_cargados else 'disabled')
            if self.meses_cargados:
                months=', '.join(f'{row["etiqueta"]} ({row["archivo"]})' for row in self.meses_cargados)
                self.meses_info_var.set(f'{len(self.meses_cargados)} mes(es): {months}')
            return super().actualizar_opciones_periodo()
        self.analisis=None
        self.analisis_payload=None
        self.calculo_ejecutado=False
        self.hide_model_selection()
        self.reset_model_selector()
        self.quitar_button.configure(state='disabled')
        self.nexi_options={
            f'{row["empresa"]} · {row["cobertura"]["periodo_id"]} · {row["cobertura"]["moneda"]} · '
            f'v{row["version"]} · importación {row["id"]}':row for row in self.nexi_imports
        }
        self.periodo_analisis_var.set('')
        self.period_combo.configure(values=list(self.nexi_options),state='readonly')
        self.meses_info_var.set(f'{len(self.nexi_options)} importación(es) de Nexi disponibles.')
        self.period_status.configure(text='Elija la empresa y cobertura importadas. Cada plantilla conserva su periodo completo.')

    def seleccionar_analisis(self):
        self.analisis_payload=None
        if self.tipo_analisis_var.get()!=NEXI_TYPE:
            super().seleccionar_analisis()
            key = ('clásico', tuple(self.analisis['meses'])) if self.analisis else None
            self.switch_proposal_period(key)
            return
        selected=self.nexi_options.get(self.periodo_analisis_var.get())
        if not selected:
            return
        self.switch_proposal_period(('nexi', selected['id']))
        self.nexi_selection=selected
        self.nexi_result=None
        self.nexi_dirty=False
        self.calculo_ejecutado=False
        self.active_period=selected['cobertura']
        model=selected['modelo']
        pending=selected['pendientes']
        self.model_statuses=[CostingModelStatus(
            'NEXI','Modelo de la plantilla',model['name'],'Pendiente' if pending else 'Disponible',
            not pending,('Complete los campos requeridos en la plantilla y vuelva a importarla: '
                         +', '.join(f'{sheet}!{cell}' for sheet,cell,_ in pending[:8])) if pending
                        else 'Usa el mismo modelo, inductores y supuestos aprobados que Nexi.',model['name'])]
        label=f'NEXI | {model["name"]}'
        self.model_combo.configure(values=[label],state='readonly')
        self.model_var.set(label)
        self.execute_button.configure(state='disabled' if pending else 'normal')
        self.show_model_selection()
        self.show_selected_model_reason()
        self.period_status.configure(text=(f'{selected["empresa"]} · {self.active_period["fecha_inicio"]} a '
                                           f'{self.active_period["fecha_fin"]} · {self.active_period["moneda"]}'
                                           +(' · Cobertura discontinua. Consulte Periodo.'
                                             if self.active_period.get('cobertura_discontinua') else '')))

    def update_model_diagram(self, model_code=None):
        if model_code!='NEXI' or not self.nexi_selection:
            if hasattr(self,'nexi_diagram'):
                self.nexi_diagram.pack_forget()
                if not self.criteria_viewer.winfo_manager():
                    self.criteria_viewer.pack(fill='both',expand=True)
            return super().update_model_diagram(model_code)
        from .nexobot_diagram import DiagramView
        if not hasattr(self,'nexi_diagram'):
            self.nexi_diagram=DiagramView(self.criteria_box)
        self.criteria_viewer.pack_forget()
        self.nexi_diagram.pack(fill='both',expand=True)
        self.nexi_diagram.set_model(self.nexi_selection['modelo'])

    def execute_calculation(self, *, restore=False):
        if not self.nexi_selection:
            return super().execute_calculation()
        from ..nexobot.dashboard import figure
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        try:
            selected=self.nexi_selection
            result=classic.calculate_import(self.db_path,selected['id'],self.nexi_account,restore=restore)
            self.nexi_result=result
            self.nexi_dirty=False
            self.calculo_ejecutado=True
            self.modelo_tab.mostrar_nexi(True)
            self.table_combo.configure(values=list(TABLES))
            self.table_var.set('Elementos de costo')
            self.load_selected_imported_table()
            kinds={node['id']:node['type'] for node in selected['modelo']['nodes']}
            resources=[row for row in result['asignaciones'] if kinds[row['Origen']] in ('EC','CA')]
            activities=[row for row in result['asignaciones'] if kinds[row['Origen']]=='AC']
            objects=present_objects(result)
            totals=[{key:value for key,value in row.items() if key in ('Objeto','Costo total')} for row in objects]
            accounting=[{'Concepto':row['Concepto'],'Importe':row['Importe'],'Tipo':'Gasto'} for row in result['gastos']]
            accounting.extend({**row,'Tipo':'Resultado'} for row in result['resumen'])
            for key,rows in (('p1',resources),('p1_pesos',resources),('p2',activities),
                             ('p2_pesos',activities),('hoja_matriz',totals),('hoja_unitaria',objects),
                             ('p2_totales',totals),('estado_matriz',result['estado_resultados']),
                             ('resumen_nexi',accounting)):
                self.populate_tree(key,rows)
            for key,rows in (('proceso1',resources),('proceso2_produccion',activities),('proceso2_soporte',[]),
                             ('hoja',objects),('estado',result['estado_resultados'])):
                self.populate_tree(key,rows)
            self.nexi_matrices(result)
            self.clear_dashboard_chart()
            self.set_dashboard_kpis({})
            self.update_dashboard_insights({})
            self.nexi_dashboard_summary(result)
            self.dashboard_header_status.configure(text='Calculado · Nexi',bg='#0F766E')
            self.dashboard_period_label.configure(text=f'{selected["empresa"]} · {result["periodo"]} · {result["moneda"]}')
            self.dashboard_message.configure(text='Costos del modelo de la plantilla importada.')
            chart=FigureCanvasTkAgg(figure(result),master=self.dashboard_chart_frame)
            chart.draw()
            chart.get_tk_widget().pack(fill='both',expand=True)
            self.dashboard_chart_canvas=chart
            self.refresh_dashboard_scrollregion()
            self.show_modules_screen()
            self.refresh_outputs()
            self.status_text.set(f'Costeo completado · {selected["empresa"]} · {result["periodo"]}')
            messagebox.showinfo('Cálculo ABC',self.status_text.get(),parent=self)
        except Exception as exc:
            messagebox.showerror('Cálculo ABC',str(exc),parent=self)

    def show_modules_screen(self):
        if not self.nexi_selection:
            return super().show_modules_screen()
        from .agente_tab import TITULO_PESTANA
        excluded={'Evolución',TITULO_PESTANA}
        excluded.update(title for _,title in self.module_tabs if 'evoluci' in title.casefold() or 'agente' in title.casefold())
        tabs=[(tab,title) for tab,title in self.module_tabs if title not in excluded]
        if not any(node['type']=='AC' for node in self.nexi_selection['modelo']['nodes']):
            tabs=[(tab,title) for tab,title in tabs if not title.startswith('Proceso 2')]
        names={'Proceso 1 EC-AC':'Asignaciones de recursos y centros','Proceso 2 AC-OC':'Asignaciones de actividades'}
        self.hide_module_tabs()
        tabs=[(tab,names.get(title,title)) for tab,title in tabs]
        for tab,title in tabs:
            self.notebook.add(tab,text=title)
        self.navegacion.configure(values=['Pantalla inicial',*(title for _,title in tabs)])
        self.back_home_button.grid()
        self.mostrar_controles_simulacion(True)
        self.notebook.hide(self.home_tab)
        self.notebook.select(tabs[0][0])
        self.sincronizar_navegacion()

    def restore_classic_widgets(self):
        if not hasattr(self,'table_combo'):
            return
        from .main_window import IMPORTED_TABLES
        self.table_combo.configure(values=IMPORTED_TABLES)
        if self.table_var.get() not in IMPORTED_TABLES:
            self.table_var.set(IMPORTED_TABLES[0])
        self.modelo_tab.mostrar_nexi(False)

    def load_selected_imported_table(self):
        if not self.nexi_selection:
            return super().load_selected_imported_table()
        self.update_indirect_cost_selector()
        label=self.table_var.get()
        sheet=TABLES.get(label,label)
        ident=self.nexi_selection['id']
        self.refresh_nexi_marks()
        if sheet=='Inventarios':
            rows=[row for row in classic.input_rows(self.db_path,ident,'Datos fuente ABC')
                  if 'inventario' in row.get('Referencia','').casefold()]
            rows+= [{'Objeto':r['nombre'],'Unidades vendidas':r['cantidad_vendida'],
                     'Inventario inicial (cantidad)':r['inventario_inicial_cantidad'],
                     'Inventario inicial (valor)':r['inventario_inicial_valor']}
                    for r in classic.input_rows(self.db_path,ident,'Objetos') if r['inventario_inicial_cantidad'] is not None]
        elif sheet=='Kardex':
            rows=self.nexi_kardex_rows()
        else:
            rows=classic.input_rows(self.db_path,ident,sheet)
            rows=[{**row,'_hoja':sheet,'_indice':i} for i,row in enumerate(rows)]
        if sheet=='Kardex' and not rows:
            text='Esta plantilla no registra movimientos de existencias. Añada la hoja Compras con movimientos reales o importe un Excel maestro.'
        elif not rows:
            text='Sin registros para este modelo y periodo. Complete los datos aplicables en el Excel y vuelva a importarlo.'
        else:
            text=f'{label} · {len(rows)} registros. Use el ojo para consultar detalles y el lápiz para simular valores numéricos; después ejecute nuevos cálculos.'
        self.datos_info_var.set(text)
        self.populate_tree('datos',rows if rows else [{'Estado':text}])

    def output_nexi(self, kind):
        if not self.nexi_result or self.nexi_dirty:
            messagebox.showwarning('Reportes','Ejecute el costeo importado antes de generar un reporte.',parent=self)
            return
        from ..nexobot import dashboard, exports
        folder=self.reports_dir/'nexi'/str(self.nexi_selection['id'])
        folder.mkdir(parents=True,exist_ok=True)
        path=folder/f'Costeo_ABC.{kind}'
        try:
            if kind=='xlsx':
                exports.export_excel(path,self.nexi_result)
                classic.export_inputs(self.db_path,self.nexi_selection['id'],folder/'Entradas_simulacion.xlsx',self.nexi_account)
            elif kind=='docx':
                exports.export_word(path,self.nexi_result,self.nexi_selection['empresa'])
            else:
                dashboard.export_png(path,self.nexi_result)
            self.refresh_outputs()
            messagebox.showinfo('Reportes',str(path),parent=self)
        except Exception as exc:
            messagebox.showerror('Reportes',str(exc),parent=self)

    def refresh_outputs(self):
        if not self.nexi_selection:
            return super().refresh_outputs()
        folder=self.reports_dir/'nexi'/str(self.nexi_selection['id'])
        self.populate_tree('salidas',[{'archivo':path.name,'ruta':str(path),'tipo':path.suffix}
                                     for path in sorted(folder.glob('*')) if path.is_file()])

    def generate_reports(self):
        return self.output_nexi('xlsx') if self.nexi_selection else super().generate_reports()

    def generate_documents(self):
        return self.output_nexi('docx') if self.nexi_selection else super().generate_documents()

    def generate_dashboard_png(self):
        return self.output_nexi('png') if self.nexi_selection else super().generate_dashboard_png()

    def generate_kardex(self):
        if not self.nexi_selection:
            return super().generate_kardex()
        if not (rows:=self.nexi_kardex_rows()):
            messagebox.showinfo('Kardex','Añada la hoja Compras con movimientos reales para calcular el promedio ponderado.',parent=self)
            return
        from openpyxl import Workbook
        folder=self.reports_dir/'nexi'/str(self.nexi_selection['id'])
        folder.mkdir(parents=True,exist_ok=True)
        path=folder/'Kardex_Promedio.xlsx'
        book=Workbook()
        try:
            sheet=book.active
            sheet.title='Kardex'
            fields=list(rows[0])
            sheet.append(fields)
            for row in rows:
                sheet.append([row.get(field) for field in fields])
            for row in sheet:
                for cell in row:
                    if cell.data_type=='f':
                        cell.data_type='s'
            sheet.freeze_panes='A2'
            book.save(path)
        finally:
            book.close()
        self.refresh_outputs()
        messagebox.showinfo('Kardex',str(path),parent=self)

    def nexi_kardex_rows(self):
        from ..kardex_compras import filas_para_tabla, valorizar

        data=classic.input_rows(self.db_path,self.nexi_selection['id'],'Compras')
        return [{'Material':item.item_codigo,**row,'Avisos':' | '.join(item.avisos)}
                for item in valorizar(data) for row in filas_para_tabla(item)]
