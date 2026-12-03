"""Revisión conjunta de los supuestos antes de guardar el Excel."""
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk

from ..nexobot.model import number


class EstimateReview(tk.Toplevel):
    def __init__(self,parent,plan,approve,manual,consult,*,editing=False):
        super().__init__(parent)
        self.title('Revisar estimaciones · NEXO-COST')
        self.geometry('880x650')
        self.minsize(670,530)
        self.transient(parent)
        self.plan=plan
        self.approve=approve
        self.manual=manual
        self.consult=consult
        self.editing=editing
        self.row_map={}
        self.group_map={}
        ttk.Label(self,text='Estimaciones agrupadas por base de distribución',
                  font=('Segoe UI',13,'bold')).pack(anchor='w',padx=14,pady=(13,3))
        ttk.Label(self,text='Seleccione un valor para consultar el criterio, la fuente y su incertidumbre.',
                  wraplength=680).pack(anchor='w',padx=14,pady=(0,9))
        region=ttk.Frame(self)
        region.pack(fill='both',expand=True,padx=14)
        self.tree=ttk.Treeview(region,columns=('value','risk'),show=('tree','headings'),selectmode='browse')
        self.tree.heading('#0',text='Base, origen y destino',anchor='w')
        self.tree.heading('value',text='Valor')
        self.tree.heading('risk',text='Incertidumbre')
        self.tree.column('#0',width=490,minwidth=250)
        self.tree.column('value',width=112,stretch=False,anchor='e')
        self.tree.column('risk',width=112,stretch=False,anchor='center')
        self.tree.pack(side='left',fill='both',expand=True)
        bar=ttk.Scrollbar(region,command=self.tree.yview)
        bar.pack(side='right',fill='y')
        self.tree.configure(yscrollcommand=bar.set)
        self.tree.bind('<<TreeviewSelect>>',self.details)
        self.tree.bind('<Double-Button-1>',lambda _e:self.change_value())
        self.note=tk.Text(self,height=6,wrap='word',font=('Segoe UI',10),padx=8,pady=6,state='disabled')
        self.note.pack(fill='x',padx=14,pady=(10,4))
        buttons=ttk.Frame(self)
        buttons.pack(fill='x',padx=14,pady=(6,12))
        ttk.Button(buttons,text='Editar valor',command=self.change_value).pack(side='left')
        ttk.Button(buttons,text='Cambiar base',command=self.change_basis).pack(side='left',padx=5)
        if any(len(group['options'])>1 for group in plan['groups']):
            ttk.Button(buttons,text='Consultar criterios con Nexi',command=consult).pack(side='left')
        ttk.Button(buttons,text='Aprobar conjunto y guardar',command=approve).pack(side='right')
        ttk.Button(buttons,text='Completar manualmente',command=manual).pack(side='right',padx=6)
        self.populate()
        if editing:
            self.show_note('Seleccione un valor y pulse Editar valor. Nexi comprobará el 100 % por origen antes de guardar.')
        self.grab_set()

    def populate(self):
        self.tree.delete(*self.tree.get_children())
        self.row_map.clear()
        self.group_map.clear()
        sections={}
        for group in self.plan['groups']:
            option=group['options'][group['selected']]
            criterion=option['criterio']
            if criterion not in sections:
                sections[criterion]=self.tree.insert('','end',text=criterion,open=True)
            parent=self.tree.insert(sections[criterion],'end',text=group['label'],open=True)
            self.group_map[parent]=group
            for row in option['rows']:
                value=number(row['valor'],'Estimación')
                display=f'{value:.4%}' if row['metodo']=='percentage' else f'{value.normalize():f}'
                item=self.tree.insert(parent,'end',text=row['dato'],values=(display,row['incertidumbre']))
                self.row_map[item]=(row,group)

    def current(self):
        items=self.tree.selection()
        return items[0] if items else ''

    def show_note(self,text):
        self.note.configure(state='normal')
        self.note.delete('1.0','end')
        self.note.insert('1.0',text)
        self.note.configure(state='disabled')

    def details(self,_event):
        row,_=self.row_map.get(self.current(),(None,None))
        if row:
            self.show_note(f'{row["criterio"]}\n{row["justificacion"]}\n'
                           f'Incertidumbre: {row["incertidumbre"]}\n'
                           f'Fuente: {row.get("archivo","")} · {row["origen"]}')
        elif self.current() in self.group_map:
            self.show_note('Las estimaciones de este origen se aprueban en conjunto con los demás grupos.')

    def change_value(self):
        row,_=self.row_map.get(self.current(),(None,None))
        if row is None:
            self.show_note('Seleccione el valor que desea editar.')
            return
        from ..nexobot.aggregate import GLOBAL_EXPLANATION, GLOBAL_UNIT
        if row['criterio']==GLOBAL_UNIT:
            self.show_note(GLOBAL_EXPLANATION)
            return
        current=self.current()
        prompt='Escriba una fracción o un porcentaje, por ejemplo 0,25 o 25%.' if row['metodo']=='percentage' else 'Escriba la cantidad estimada.'
        entered=simpledialog.askstring('Modificar estimación',f'{row["dato"]}\n{prompt}',
                                       initialvalue=row['valor'],parent=self)
        if entered is None:
            return
        entered=entered.strip().replace(',','.')
        try:
            percent=entered.endswith('%')
            if percent and row['metodo']!='percentage':
                raise ValueError('La base de esta relación es una cantidad.')
            value=number(entered.rstrip('%'),'Estimación')
            if percent:
                value/=100
            if row['metodo']=='percentage' and value>1:
                raise ValueError('La participación de un destino no puede superar el 100 %.')
            if value!=number(row['valor'],'Estimación'):
                row['valor']=str(value)
                row['justificacion']+=' Valor ajustado por el usuario durante la revisión.'
                row['incertidumbre']='Alta · ajuste manual'
            values=(f'{value:.4%}' if row['metodo']=='percentage' else f'{value.normalize():f}',row['incertidumbre'])
            self.tree.item(current,values=values)
            self.details(None)
        except ValueError as exc:
            messagebox.showerror('Estimación',str(exc),parent=self)

    def change_basis(self):
        _,group=self.row_map.get(self.current(),(None,None))
        group=group or self.group_map.get(self.current())
        if not group or len(group['options'])<2:
            self.show_note('Seleccione un origen con más de una base verificable.')
            return
        labels='\n'.join(f'{i}. {option["criterio"]}' for i,option in enumerate(group['options'],1))
        selection=simpledialog.askinteger('Cambiar base',labels+'\n\nElija el número de la base.',
            minvalue=1,maxvalue=len(group['options']),parent=self)
        if selection is not None:
            group['selected']=selection-1
            self.populate()
            self.show_note(f'Base propuesta para {group["label"]}: {group["options"][selection-1]["criterio"]}.')
