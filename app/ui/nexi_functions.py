"""Funciones de consulta y simulación del sistema clásico para modelos de Nexi."""
from decimal import Decimal
from collections import Counter
from tkinter import messagebox
from ..nexobot import classic


class NexiFunctionsMixin:
    nexi_dirty=False

    def switch_proposal_period(self, key):
        previous = getattr(self, '_proposal_period', None)
        if previous == key:
            return
        drafts = self.__dict__.setdefault('_proposal_drafts', {})
        if previous is not None:
            drafts[previous] = self.proposal_text.get('1.0', 'end-1c')
        self._proposal_period = key
        self.reset_improvement_proposal()
        if key in drafts:
            self.proposal_text.delete('1.0', 'end')
            self.proposal_text.insert('1.0', drafts[key])
            self.proposal_text.edit_reset()

    def nexi_dashboard_summary(self,result):
        objects=result['objetos'];states=result.get('estado_resultados',[]);currency=result['moneda']
        total=sum(Decimal(r['Costo total']) for r in objects)
        sales_complete=bool(states) and all(r['Ventas']!='Pendiente' for r in states)
        gross_complete=sales_complete and all(r['Margen bruto']!='Incompleto' for r in states)
        sales=sum(Decimal(r['Ventas']) for r in states) if sales_complete else None
        gross=sum(Decimal(r['Margen bruto']) for r in states) if gross_complete else None
        unit=sum(Decimal(r['Costo unitario']) for r in objects)/len(objects) if objects else Decimal(0)
        values={'total_cost':f'{currency} {total:,.2f}','avg_unit':'No aplica' if result.get('unidades_analisis_global') else f'{currency} {unit:,.4f}',
                'sales':f'{currency} {sales:,.2f}' if sales is not None else 'Pendiente',
                'margin':f'{gross/sales*100:.2f} %' if gross is not None and sales else 'Pendiente'}
        for key,value in values.items():self.dashboard_kpis[key].configure(text=value)
        lines=[f'{r["Objeto"]}: costo total {r["Costo total"]} {currency}.' for r in sorted(objects,key=lambda r:Decimal(r['Costo total']),reverse=True)]
        if not gross_complete:lines.append('Rentabilidad pendiente: complete ventas y costo de ventas antes de sacar conclusiones.')
        lines.append('Para evaluar mejoras, simule entradas y consulte la comparación con los valores iniciales.')
        text=self.dashboard_insights_text;text.configure(state='normal');text.delete('1.0','end');text.insert('1.0','\n'.join(lines));text.configure(state='disabled')

    def fila_modificada(self,key,row):
        if not self.nexi_selection:return super().fila_modificada(key,row)
        return key=='datos' and (row.get('_hoja'),row.get('_indice')) in getattr(self,'nexi_marks',set())

    def refresh_nexi_marks(self):
        changes = classic.simulation_changes(self.db_path, self.nexi_selection['id'])
        self.nexi_marks = {(row['Hoja'], row.get('_indice', row['Fila'] - 2)) for row in changes}

    def nexi_matrices(self,result):
        """Matrices por destino derivadas de las mismas asignaciones del motor."""
        nodes = self.nexi_selection['modelo']['nodes']
        name_counts = Counter(node['name'] for node in nodes)
        used = {'Elemento', 'Costo del origen', 'Inductor', 'Total', 'ver_calculos', 'ver_detalles'}
        labels = {}
        for node in nodes:
            name, ident = node['name'], node['id']
            label = f'{name} ({ident})' if name_counts[name] > 1 or name in used else name
            while label in used or label.startswith('_'):
                label = f'{ident} · {label}' if not ident.startswith('_') else f'Destino · {label}'
            labels[ident] = label
            used.add(label)

        def matrix(rows,weights=False):
            groups={}
            for row in rows:
                group=groups.setdefault(row['Origen'],{'Elemento':row['Elemento origen'],'Costo del origen':row['Costo del origen'],'Inductor':row['Regla']})
                group[labels[row['Destino']]]=row['Participacion'] if weights else row['Costo']
            destinations=list(dict.fromkeys(labels[r['Destino']] for r in rows))
            return [{**r,**{d:r.get(d,'0') for d in destinations},'Total':str(sum(Decimal(r.get(d,'0')) for d in destinations))} for r in groups.values()]
        types={n['id']:n['type'] for n in nodes}
        resources=[r for r in result['asignaciones'] if types[r['Origen']] in ('EC','CA')]
        activities=[r for r in result['asignaciones'] if types[r['Origen']]=='AC']
        for key,rows in (('p1',matrix(resources)),('p1_pesos',matrix(resources,True)),('p2',matrix(activities)),('p2_pesos',matrix(activities,True))):
            self.populate_tree(key,rows)
        objects=result['objetos']
        aggregate_ids = set(result.get('unidades_analisis_global', ()))
        for key,fields in (('hoja_matriz',('Cantidad','Costo total')),('hoja_unitaria',('Costo unitario',))):
            self.populate_tree(key, [{'Elemento':field, **{
                labels[row['id']]: 'No aplica' if field == 'Costo unitario' and row['id'] in aggregate_ids else row[field]
                for row in objects}} for field in fields])

    def celda_editable(self,key,row,column):
        if not self.nexi_selection:return super().celda_editable(key,row,column)
        return key=='datos' and column in classic.editable_fields(row.get('_hoja')) and type(row.get(column)) in (int,float)

    def aplicar_cambio(self,key,row,column,value):
        if not self.nexi_selection:return super().aplicar_cambio(key,row,column,value)
        classic.edit_input(self.db_path,self.nexi_selection['id'],row['_hoja'],row['_indice'],column,value,self.nexi_account)
        self.nexi_dirty=True
        self.refresh_nexi_marks()
        self.actualizar_banner_simulacion()

    def ejecutar_nuevos_calculos(self):
        if not self.nexi_selection:return super().ejecutar_nuevos_calculos()
        selected=self.notebook.select();table=self.table_var.get()
        self.execute_calculation()
        if not self.nexi_dirty:
            self.table_var.set(table);self.load_selected_imported_table()
            if selected and self.notebook.tab(selected,'state')!='hidden':self.notebook.select(selected)
            self.sincronizar_navegacion()

    def restablecer_valores(self):
        if not self.nexi_selection:return super().restablecer_valores()
        if not messagebox.askyesno('Restablecer','¿Recuperar las entradas originales de esta importación?',parent=self):return
        self.execute_calculation(restore=True)

    def actualizar_banner_simulacion(self):
        if not self.nexi_selection:return super().actualizar_banner_simulacion()
        changes=classic.simulation_changes(self.db_path,self.nexi_selection['id'])
        self.sim_banner_text.configure(text=f'Simulación: {len(changes)} cambio(s). '+('Pendiente: ejecute nuevos cálculos.' if self.nexi_dirty else 'Resultados recalculados.'))
        if changes:self.sim_banner.pack(fill='x',before=self._banner_antes,padx=12,pady=4)
        else:self.sim_banner.pack_forget()

    def ver_detalle_simulacion(self):
        if not self.nexi_selection:return super().ver_detalle_simulacion()
        import tkinter as tk
        from tkinter import ttk
        window=tk.Toplevel(self);window.title('Comparación y cambios');window.geometry('900x550')
        table=self._make_tree(window)
        rows=[{key:value for key,value in row.items() if not key.startswith('_')}
              for row in classic.simulation_changes(self.db_path,self.nexi_selection['id'])]
        if not self.nexi_dirty and self.nexi_result:
            from io import BytesIO
            from ..nexobot.storage import connection
            from ..nexobot.templates import load_and_calculate
            with connection(self.db_path) as conn:
                source=conn.execute('SELECT * FROM nexi_importaciones WHERE id=?',(self.nexi_selection['id'],)).fetchone()
            baseline=load_and_calculate(BytesIO(source['plantilla']),{'id':source['cuenta']},source['proyecto'],source['version'],self.nexi_selection['modelo'])
            old={r['id']:r for r in baseline['objetos']}
            rows+= [{'Objeto':r['Objeto'],'Costo inicial':old[r['id']]['Costo total'],'Costo simulado':r['Costo total'],
                     'Variación':str(Decimal(r['Costo total'])-Decimal(old[r['id']]['Costo total']))} for r in self.nexi_result['objetos']]
        fields=list(dict.fromkeys(k for r in rows for k in r))
        table.configure(columns=fields)
        for field in fields:table.heading(field,text=field);table.column(field,width=145)
        for r in rows:table.insert('','end',values=[r.get(f,'') for f in fields])
        ttk.Button(window,text='Cerrar',command=window.destroy).pack(pady=8)

    def build_calculation_detail_lines(self,key,row):
        if not self.nexi_selection:return super().build_calculation_detail_lines(key,row)
        return [f'Periodo: {self.nexi_selection["cobertura"]["periodo_id"]}',
                f'Modelo: {self.nexi_selection["modelo"]["name"]}',
                'Fuente: plantilla importada; entradas y cambios consultables en Datos importados.',
                *[f'{k}: {v}' for k,v in row.items() if not k.startswith('_')]]

    def generate_improvement_proposal(self):
        if not self.nexi_selection:return super().generate_improvement_proposal()
        if not self.nexi_result or self.nexi_dirty:
            messagebox.showinfo('Propuestas','Ejecute los cálculos actualizados antes de generar la propuesta.',parent=self);return
        rows=sorted(self.nexi_result['objetos'],key=lambda r:Decimal(r['Costo total']),reverse=True)
        lines=[f'Propuestas de mejora · {self.nexi_selection["empresa"]}',f'Periodo: {self.nexi_result["periodo"]}',
               'Hechos calculados:',*[f'{r["Objeto"]}: costo total {r["Costo total"]} {self.nexi_result["moneda"]}.' for r in rows],
               '', 'Propuestas para evaluar:',
               'Revisar los recursos de mayor importe y las bases de reparto con sus responsables.',
               'Simular cambios en los datos importados y comparar el costo base con el recalculado.',
               'Mantener las cantidades y los supuestos explícitos; verificar su viabilidad antes de aplicar cambios.',
               'El impacto monetario requiere un escenario calculado. Estos textos no afirman ahorros garantizados.']
        self.proposal_text.delete('1.0','end');self.proposal_text.insert('1.0','\n'.join(lines))

    def run_tests(self):
        if not getattr(self,'nexi_selection',None):
            return super().run_tests()
        from ..nexobot.storage import connection

        def write(folder):
            with connection(self.db_path) as conn:
                conn.execute('BEGIN')
                row = conn.execute('SELECT * FROM nexi_importaciones WHERE id=? AND (? IS NULL OR cuenta=?)',
                                   (self.nexi_selection['id'], self.nexi_account, self.nexi_account)).fetchone()
                if row is None:
                    raise ValueError('La plantilla ya no está disponible para esta cuenta.')
                edited = conn.execute('SELECT plantilla FROM nexi_simulaciones WHERE importacion=?', (row['id'],)).fetchone()
            try:
                data = edited[0] if edited else row['plantilla']
                if classic.calculate_workbook(data, row) != classic.calculate_workbook(data, row):
                    raise ValueError('El cálculo no fue reproducible.')
                text = ('CONFORME: identidad, modelo, bases de reparto, datos e inventarios validados. '
                        'Dos ejecuciones producen los mismos resultados.')
            except ValueError as exc:
                text = 'NO CONFORME: ' + str(exc)
            (folder / 'Informe_pruebas.txt').write_text(text, encoding='utf-8')
            return text

        self.generate_output('Informe de pruebas', write)
