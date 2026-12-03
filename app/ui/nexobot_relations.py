"""Revisión de vínculos documentados y propuestos en el diagrama ABC."""
import tkinter as tk
from tkinter import messagebox, ttk

from ..nexobot.relations import add_relation, reviewable


def review_relations(parent, model, save, consult):
    window=tk.Toplevel(parent)
    window.title('Revisar relaciones ABC')
    window.geometry('890x520')
    body=ttk.Frame(window,padding=12)
    body.pack(fill='both',expand=True)
    edges=[dict(edge) for edge in model['edges']]
    labels={node['id']:f'{node["id"]} · {node["name"]}' for node in model['nodes']}
    ids={label:ident for ident,label in labels.items()}

    table=ttk.Treeview(body,columns=('origen','destino','estado'),show='headings',selectmode='browse')
    for name in ('origen','destino','estado'):
        table.heading(name,text=name.capitalize())
        table.column(name,width=155 if name=='estado' else 300)
    scrollbar=ttk.Scrollbar(body,orient='vertical',command=table.yview)
    table.configure(yscrollcommand=scrollbar.set)
    table.grid(row=0,column=0,columnspan=4,sticky='nsew')
    scrollbar.grid(row=0,column=4,sticky='ns')
    body.rowconfigure(0,weight=1)
    for column in (0,1):
        body.columnconfigure(column,weight=1)

    detail=tk.StringVar(value='Seleccione una relación para ver su evidencia.')
    ttk.Label(body,textvariable=detail,wraplength=810).grid(row=1,column=0,columnspan=4,sticky='w',pady=8)
    ttk.Label(body,text='Origen').grid(row=2,column=0,sticky='w')
    ttk.Label(body,text='Destino').grid(row=2,column=1,sticky='w')
    source=ttk.Combobox(body,state='readonly',values=[labels[n['id']] for n in model['nodes'] if n['type']!='OC'])
    target=ttk.Combobox(body,state='readonly',values=[labels[n['id']] for n in model['nodes'] if n['type']!='EC'])
    source.grid(row=3,column=0,sticky='ew',padx=(0,8))
    target.grid(row=3,column=1,sticky='ew',padx=(0,8))

    def refresh():
        table.delete(*table.get_children())
        for index,edge in enumerate(edges):
            status=edge.get('estado','Regla del modelo').capitalize()
            table.insert('','end',iid=str(index),values=(labels[edge['source']],labels[edge['target']],status))

    def selected(_event=None):
        selection=table.selection()
        if selection:
            edge=edges[int(selection[0])]
            detail.set(edge.get('evidencia') or 'Relación del modelo con la regla indicada en el diagrama.')
            remove.configure(state='normal' if reviewable(edge) else 'disabled')
        else:
            remove.configure(state='disabled')

    def add():
        try:
            add_relation(model,edges,ids.get(source.get()),ids.get(target.get()))
            refresh()
            table.selection_set(str(len(edges)-1))
            table.see(str(len(edges)-1))
        except ValueError as exc:
            messagebox.showerror('Relación ABC',str(exc),parent=window)

    def delete():
        selection=table.selection()
        if selection and reviewable(edges[int(selection[0])]):
            edges.pop(int(selection[0]))
            refresh()
            selected()

    def apply(ask=False):
        save(edges)
        window.destroy()
        if ask:
            consult()

    ttk.Button(body,text='Agregar',command=add).grid(row=3,column=2,padx=3)
    remove=ttk.Button(body,text='Quitar propuesta',command=delete,state='disabled')
    remove.grid(row=3,column=3,padx=3)
    actions=ttk.Frame(body)
    actions.grid(row=4,column=0,columnspan=4,sticky='ew',pady=(10,0))
    ttk.Button(actions,text='Consultar vínculos faltantes a Nexi',command=lambda:apply(True)).pack(side='left')
    ttk.Button(actions,text='Cancelar',command=window.destroy).pack(side='right')
    ttk.Button(actions,text='Guardar revisión',command=apply).pack(side='right',padx=6)
    table.bind('<<TreeviewSelect>>',selected)
    refresh()
    return window
