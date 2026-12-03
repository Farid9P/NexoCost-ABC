from tkinter import ttk
import tkinter as tk
from .pagina import agregar_pagina
from ..database import db_session
from ..costing_views import matrices


class ModeloTab:
    def __init__(self,app):
        self.app=app
        self.detalles = {}
        self.botones = {}
        self.notas = {}
        for titulo,tablas,detalles in [
            ('Proceso 1 EC-AC',[('Inductores y participacion','p1_pesos'),('Reparto proporcional S/','p1')],['proceso1']),
            ('Proceso 2 AC-OC',[('Inductores por objeto de costo','p2_pesos'),('Reparto proporcional S/','p2'),('Totales por objeto de costo S/','p2_totales')],['proceso2_produccion','proceso2_soporte']),
            ('Hoja de costos',[('Estructura de costos unitarios S/','hoja_unitaria'),('Costos totales por objeto S/','hoja_matriz')],['hoja']),
            ('Estado de resultados',[('Resultado bruto por objeto','estado_matriz')],['estado'])]:
            pagina,tab=agregar_pagina(app.notebook,titulo,min_alto=700)
            app.module_tabs.append((pagina,titulo))
            ttk.Label(tab,text=titulo,style='Title.TLabel').pack(anchor='w',pady=(0,8))
            nota=('Costos indirectos de produccion y soporte presentados juntos. Las asignaciones originales se conservan.' if 'Proceso' in titulo else
                  'Los costos de fabricacion incluyen soporte. No se calcula resultado operativo sin gastos de administracion, ventas y financieros.')
            caption=ttk.Label(tab,text=nota,wraplength=1050,style='Subtitle.TLabel')
            caption.pack(anchor='w',pady=(0,8))
            self.notas[titulo]=(caption,nota)
            if titulo=='Estado de resultados':
                self.resumen_nexi=ttk.LabelFrame(tab,text='Gastos y resultado del periodo',padding=8,height=200)
                self.resumen_nexi.pack_propagate(False)
                app.trees['resumen_nexi']=app._make_tree(self.resumen_nexi)
            acciones = ttk.Frame(tab)
            acciones.pack(fill='x',pady=(0,8))
            for nombre,clave in tablas:
                marco=ttk.LabelFrame(tab,text=nombre,padding=8,height=150 if clave=='p2_totales' else 280)
                marco.pack(fill='x',pady=5); marco.pack_propagate(False)
                app.trees[clave]=app._make_tree(marco)
            ventana = tk.Toplevel(app)
            ventana.withdraw()
            ventana.title(titulo + ' — Calculos y simulacion')
            ventana.geometry('1120x620')
            ventana.minsize(850, 420)
            ventana.protocol('WM_DELETE_WINDOW', ventana.withdraw)
            self.detalles[titulo] = ventana
            ttk.Label(ventana, text='Seleccione Ver calculos para consultar la formula. Haga clic en una celda con lapiz para simular.\n'
                      'Despues use Ejecutar nuevos calculos en la ventana principal.', padding=10).pack(fill='x')
            panel = ttk.Notebook(ventana)
            panel.pack(fill='both', expand=True, padx=10, pady=8)
            def abrir(v=ventana):
                v.transient('')
                v.deiconify()
                v.update_idletasks()
                v.state("normal")
                v.lift()
                v.focus_set()
            boton=ttk.Button(acciones,text='Ver calculos y simular valores',command=abrir)
            boton.pack(anchor='w')
            self.botones[titulo]=boton
            ttk.Button(ventana,text='Cerrar',command=ventana.withdraw).pack(anchor='e',padx=10,pady=8)
            for clave in detalles:
                caja=ttk.Frame(panel,padding=6)
                panel.add(caja,text={'proceso2_produccion':'Produccion', 'proceso2_soporte':'Soporte'}.get(clave,'Detalle y simulacion'))
                app.trees[clave]=app._make_tree(caja)
                app.trees[clave].bind('<ButtonRelease-1>',lambda e,k=clave:app.open_calculation_detail_from_event(k,e))

    def mostrar_nexi(self, activo):
        for caption,legacy in self.notas.values():
            caption.configure(text='Datos, reglas y resultados de la plantilla importada.'
                              if activo else legacy)
        for button in self.botones.values():
            button.configure(state='disabled' if activo else 'normal')
        if activo:
            self.resumen_nexi.pack(fill='x',pady=6)
        else:
            self.resumen_nexi.pack_forget()

    def refrescar(self):
        with db_session(self.app.db_path) as conn:
            for k,rs in matrices(conn).items():
                self.app.populate_tree(k,rs)
                arbol=self.app.trees[k]
                for item,r in zip(arbol.get_children(),rs):
                    for col,v in r.items():
                        if (k.endswith('_pesos') and col not in ('Elemento','Actividad','Componente','Costo S/','Inductor')) or (k=='estado_matriz' and r.get('Concepto')=='Margen bruto %' and col!='Concepto'):
                            arbol.set(item,col,f'{v:.2%}')
