"""Ventana de planificación para la pantalla inicial."""
from datetime import date
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .. import future_periods as future
from ..future_forecast import factor, period_label
from ..future_report import RESULT_COLUMNS, export
from ..nexobot.classic import limits
from ..nexobot.requests import Requests


def open_planner(app):
    planner = getattr(app, 'future_planner', None)
    if planner is None or not planner.winfo_exists():
        app.future_planner = planner = Planner(app)
    planner.lift()
    planner.focus_set()


class Planner(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app)
        self.title('Simular periodos futuros')
        self.geometry('1120x710')
        self.minsize(780, 600)
        self.app = app
        self.db = Path(app.db_path)
        self.account = getattr(app, 'nexi_account', None)
        self.requests = Requests()
        self.timer = None
        self.result = None
        self.overrides = {}
        self.available = {}
        self.records = []
        self.source = tk.StringVar(self)
        self.mode = tk.StringVar(self, 'Híbrida')
        self.group = tk.StringVar(self)
        self.count = tk.StringVar(self, '3')
        self.name = tk.StringVar(self, 'Plan de costos')
        self.assume_cogs = tk.BooleanVar(self, False)
        self.top_up = tk.BooleanVar(self, False)
        self.status = tk.StringVar(self)
        self.diagnosis = tk.StringVar(self)
        self.coverage = tk.StringVar(self)
        self.vars = {}
        self._build()
        self.reload_sources()
        self.reload_history()
        self.protocol('WM_DELETE_WINDOW', self.destroy)
        self.bind('<Destroy>', self._on_destroy)

    def _build(self):
        top = ttk.Frame(self, padding=(16, 12))
        top.pack(fill='x')
        ttk.Label(top, text='Simular periodos futuros', font=('Segoe UI', 18, 'bold')).pack(side='left')
        self.nexobot = ttk.Button(top, text='Consultar a NexoBot', command=self.ask_nexobot)
        if callable(getattr(self.app, 'show_nexobot', None)):
            self.nexobot.pack(side='right')
        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill='both', expand=True, padx=16)
        self.setup = ttk.Frame(self.tabs, padding=12)
        self.results = ttk.Frame(self.tabs, padding=12)
        self.history = ttk.Frame(self.tabs, padding=12)
        self.tabs.add(self.setup, text='Configurar')
        self.tabs.add(self.results, text='Comparar escenarios')
        self.tabs.add(self.history, text='Simulaciones guardadas')
        self._build_setup()
        self._build_results()
        self._build_history()
        ttk.Label(self, textvariable=self.status, padding=(16, 8), wraplength=1030).pack(fill='x')

    def _build_setup(self):
        form = self.setup
        form.columnconfigure(1, weight=1)
        ttk.Label(form, text='Datos de origen').grid(row=0, column=0, sticky='w', pady=4)
        self.source_combo = ttk.Combobox(form, textvariable=self.source, state='readonly')
        self.source_combo.grid(row=0, column=1, sticky='ew', padx=8)
        self.source_combo.bind('<<ComboboxSelected>>', lambda _e: self.select_source())
        ttk.Button(form, text='Actualizar', command=self.reload_sources).grid(row=0, column=2, sticky='ew')
        notice = ttk.Label(form, textvariable=self.diagnosis, justify='left', wraplength=995)
        notice.grid(row=1, column=0, columnspan=3, sticky='ew', pady=(6, 10))
        notice.bind('<Configure>', lambda event: notice.configure(wraplength=max(300, form.winfo_width() - 34)))
        choices = ttk.Frame(form)
        choices.grid(row=2, column=0, columnspan=3, sticky='ew')
        for label, var, values, size in (
            ('Método', self.mode, future.MODES, 12), ('Frecuencia', self.group, (), 17),
            ('Número de periodos', self.count, None, 6), ('Nombre', self.name, None, 28),
        ):
            box = ttk.Frame(choices)
            box.pack(side='left', padx=(0, 16))
            ttk.Label(box, text=label).pack(anchor='w')
            widget = (ttk.Combobox(box, textvariable=var, values=values, state='readonly', width=size) if values is not None
                      else ttk.Entry(box, textvariable=var, width=size))
            widget.pack(anchor='w', pady=(2, 0))
            if var is self.group:
                self.group_combo = widget
        self.mode.trace_add('write', lambda *_: self.refresh_mode())
        self.group.trace_add('write', lambda *_: self.preview_coverage())
        self.count.trace_add('write', lambda *_: self.preview_coverage())
        ttk.Label(form, textvariable=self.coverage).grid(row=3, column=0, columnspan=3, sticky='w', pady=(8, 0))
        assumptions = ttk.LabelFrame(form, text='Variaciones sobre el escenario base (%)', padding=8)
        assumptions.grid(row=4, column=0, columnspan=3, sticky='ew', pady=(12, 8))
        self.mode_help = ttk.Label(assumptions, wraplength=850, justify='left')
        self.mode_help.grid(row=0, column=0, columnspan=5, sticky='w', pady=(0, 5))
        for index, label in enumerate(('Escenario', 'Volumen', 'Costos de recursos', 'Precio de venta'), 0):
            ttk.Label(assumptions, text=label).grid(row=1, column=index, padx=8, sticky='w')
        self.entries, self.override_buttons = [], []
        for row, (label, values) in enumerate({'Base': None, **future.DEFAULTS}.items(), 2):
            ttk.Label(assumptions, text=label).grid(row=row, column=0, padx=8, sticky='w')
            variables = [tk.StringVar(self, str(value)) for value in (values or ())]
            if values:
                self.vars[label] = variables
            for index, var in enumerate(variables, 1):
                entry = ttk.Entry(assumptions, textvariable=var, width=12)
                entry.grid(row=row, column=index, padx=8, pady=3, sticky='w')
                self.entries.append(entry)
            button = ttk.Button(assumptions, text='Ajustar por entrada', command=lambda key=label: self.edit_overrides(key))
            button.grid(row=row, column=4, padx=8, sticky='w')
            self.override_buttons.append(button)
        self.cogs = ttk.Checkbutton(
            form, variable=self.assume_cogs,
            text='Modelo 1 · Usar costo de fabricación como costo de ventas si se vende toda la producción',
        )
        self.cogs.grid(row=5, column=0, columnspan=3, sticky='w')
        ttk.Checkbutton(
            form, variable=self.top_up,
            text='Cubrir faltantes de materia prima con compras al precio de una compra proyectada anterior',
        ).grid(row=6, column=0, columnspan=3, sticky='w', pady=4)
        buttons = ttk.Frame(form)
        buttons.grid(row=7, column=0, columnspan=3, sticky='w', pady=(9, 0))
        self.run_button = ttk.Button(buttons, text='Calcular y guardar simulación', command=self.run)
        self.run_button.pack(side='left')
        self.cancel_button = ttk.Button(buttons, text='Detener', command=self.cancel, state='disabled')
        self.cancel_button.pack(side='left', padx=8)
        self.refresh_mode()

    def _build_results(self):
        actions = ttk.Frame(self.results)
        actions.pack(fill='x')
        self.result_title = tk.StringVar(self, 'Calcula una simulación o abre una guardada.')
        ttk.Label(actions, textvariable=self.result_title, wraplength=820, font=('Segoe UI', 10, 'bold')).pack(side='left')
        self.export_button = ttk.Button(actions, text='Exportar Excel', command=self.export_result, state='disabled')
        self.export_button.pack(side='right')
        filters = ttk.Frame(self.results)
        filters.pack(fill='x', pady=6)
        self.scenario_filter = self._filter(filters, 'Escenario')
        self.period_filter = self._filter(filters, 'Periodo')
        self.object_filter = self._filter(filters, 'Objeto')
        self.detail = ttk.Button(filters, text='Ver supuestos y validación', command=self.show_details, state='disabled')
        self.detail.pack(side='right')
        self.result_tree = self._tree(self.results, RESULT_COLUMNS)

    def _filter(self, parent, label):
        ttk.Label(parent, text=label).pack(side='left')
        box = ttk.Combobox(parent, state='readonly', width=20)
        box.pack(side='left', padx=(5, 12))
        box.bind('<<ComboboxSelected>>', lambda _e: self.fill_results())
        return box

    def _build_history(self):
        actions = ttk.Frame(self.history)
        actions.pack(fill='x', pady=(0, 5))
        ttk.Button(actions, text='Abrir simulación', command=self.open_saved).pack(side='left')
        ttk.Button(actions, text='Actualizar', command=self.reload_history).pack(side='left', padx=8)
        self.history_tree = self._tree(self.history, {
            'nombre': 'Nombre', 'creado': 'Fecha', 'metodo': 'Método', 'origen': 'Datos de origen',
        })
        self.history_tree.bind('<Double-1>', lambda _event: self.open_saved())

    @staticmethod
    def _tree(parent, columns):
        frame = ttk.Frame(parent)
        frame.pack(fill='both', expand=True)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tree = ttk.Treeview(frame, columns=list(columns), show='headings')
        for key, title in columns.items():
            tree.heading(key, text=title)
            width = 270 if key in ('objeto', 'origen', 'entrada') else max(110, len(title) * 8)
            tree.column(key, width=width, anchor='w' if key in ('objeto', 'origen', 'entrada') else 'center')
        ybar = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
        xbar = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
        tree.grid(row=0, column=0, sticky='nsew')
        ybar.grid(row=0, column=1, sticky='ns')
        xbar.grid(row=1, column=0, sticky='ew')
        return tree

    def reload_sources(self):
        try:
            self.available = future.sources(self.db, self.account)
        except Exception as exc:
            self.status.set(str(exc))
            return
        self.source_combo.configure(values=list(self.available))
        if self.source.get() not in self.available:
            self.source.set(next(iter(self.available), ''))
        self.select_source()

    def select_source(self):
        info = self.available.get(self.source.get())
        if getattr(self, 'previous_source', None) != info:
            self.overrides.clear()
        self.previous_source = info
        self.group_combo.configure(values=info.periods if info else ())
        if not info or self.group.get() not in info.periods:
            self.group.set(info.periods[0] if info else '')
        self.cogs.state(['!disabled'] if info and info.key[0] == 'classic' else ['disabled'])
        self.diagnosis.set(info.guidance() if info else 'Importa un Excel maestro mensual o una plantilla de Nexi para empezar.')
        self.refresh_mode()

    def refresh_mode(self):
        mode = self.mode.get()
        help_text = {
            'Manual': 'Parte de los valores del último periodo. Los porcentajes son ejemplos editables.',
            'Histórica': 'Proyecta entradas con los datos comparables. Calcula el escenario base.',
            'Híbrida': 'Proyecta el escenario base y aplica tus ajustes a Favorable y Adverso. Los porcentajes son ejemplos editables.',
        }
        self.mode_help.configure(text=help_text[mode])
        for widget in self.entries + self.override_buttons:
            widget.state(['disabled'] if mode == 'Histórica' else ['!disabled'])
        self.run_button.state(['disabled'] if not self.available or self.requests.current else ['!disabled'])
        if not self.available:
            for button in self.override_buttons:
                button.state(['disabled'])
        self.preview_coverage()

    def group_size(self, info):
        return future.PERIODS.get(self.group.get(), info.months)

    def preview_coverage(self):
        info = self.available.get(self.source.get())
        if not info:
            self.coverage.set('')
            return
        try:
            count = int(self.count.get())
            months = count * self.group_size(info)
            if not 1 <= months <= future.MAX_MONTHS:
                raise ValueError
        except ValueError:
            self.coverage.set(f'Elige una duración entre 1 y {future.MAX_MONTHS} meses.')
            return
        self.coverage.set(f'Cobertura futura · {period_label(info.start, months)}')

    def edit_overrides(self, scenario):
        info = self.available.get(self.source.get())
        if not info:
            return
        try:
            values = future.adjustable_inputs(self.db, info, self.account)
        except Exception as exc:
            messagebox.showerror('Ajustes por entrada', str(exc), parent=self)
            return
        dialog = tk.Toplevel(self)
        dialog.title(f'Ajustes por entrada · {scenario}')
        dialog.geometry('710x410')
        dialog.transient(self)
        dialog.grab_set()
        panel = ttk.Frame(dialog, padding=12)
        panel.pack(fill='both', expand=True)
        ttk.Label(panel, text='El porcentaje de una entrada sustituye al general de su categoría.').pack(anchor='w')
        bar = ttk.Frame(panel)
        bar.pack(fill='x', pady=6)
        selected = tk.StringVar(dialog)
        percent = tk.StringVar(dialog, '0')
        choices = ttk.Combobox(bar, textvariable=selected, values=sorted(values))
        choices.pack(side='left', fill='x', expand=True, padx=(0, 6))
        choices.bind('<KeyRelease>', lambda _e: choices.configure(values=[
            key for key in sorted(values) if selected.get().casefold() in key.casefold()]))
        ttk.Entry(bar, textvariable=percent, width=8).pack(side='left')
        current = self.overrides.setdefault(scenario, {})

        def update(remove=False):
            key = selected.get().strip()
            if key not in values:
                messagebox.showwarning('Ajustes por entrada', 'Selecciona una entrada de la lista.', parent=dialog)
                return
            try:
                if remove:
                    current.pop(key, None)
                else:
                    factor(percent.get())
                    current[key] = percent.get().strip()
            except ValueError as exc:
                messagebox.showwarning('Ajustes por entrada', str(exc), parent=dialog)
                return
            redraw()

        ttk.Button(bar, text='Aplicar %', command=update).pack(side='left', padx=4)
        ttk.Button(bar, text='Quitar', command=lambda: update(True)).pack(side='left')
        tree = self._tree(panel, {'entrada': 'Entrada', 'base': 'Último valor', 'cambio': 'Variación %'})

        def redraw():
            tree.delete(*tree.get_children())
            for key, value in current.items():
                tree.insert('', 'end', values=(key, values[key], value))

        tree.bind('<<TreeviewSelect>>', lambda _e: selected.set(tree.item(tree.focus(), 'values')[0]) if tree.focus() else None)
        redraw()

    def run(self):
        info = self.available.get(self.source.get())
        if not info or self.requests.current:
            return
        try:
            count = int(self.count.get())
            group = self.group_size(info)
            mode, name = self.mode.get(), self.name.get()
            changes = {} if mode == 'Histórica' else {key: tuple(var.get().strip() for var in vs) for key, vs in self.vars.items()}
            for value in (item for values in changes.values() for item in values):
                factor(value)
        except ValueError as exc:
            self.status.set(f'Revisa el número de periodos y los porcentajes. {exc}')
            return
        assume = self.assume_cogs.get() if info.key[0] == 'classic' else False
        top_up = self.top_up.get()
        overrides = {key: dict(values) for key, values in self.overrides.items() if values}
        db, account = self.db, self.account
        self.status.set('Preparando las entradas de la simulación…')

        def work(request, publish):
            result = future.calculate(db, account, info, mode, group, count, changes, assume_cogs=assume,
                                      top_up=top_up, name=name, per_input=overrides,
                                      progress=lambda scenario, period: publish(f'Calculando {scenario} · {period}…'))
            request.check()
            return result

        self.requests.start(work, self.complete)
        self.cancel_button.state(['!disabled'])
        self.refresh_mode()
        self.timer = self.after(80, self.poll)

    def poll(self):
        self.timer = None

        def finished(callback, result, error, _started):
            self.cancel_button.state(['disabled'])
            self.refresh_mode()
            if error:
                self.status.set('Revisa las entradas o los supuestos antes de volver a calcular.')
                messagebox.showerror('Simulación futura', error, parent=self)
            else:
                callback(result)

        self.requests.drain(self.status.set, finished)
        if self.requests.current:
            self.timer = self.after(80, self.poll)

    def cancel(self):
        self.requests.cancel()
        if self.timer is not None:
            self.after_cancel(self.timer)
            self.timer = None
        self.cancel_button.state(['disabled'])
        self.refresh_mode()
        self.status.set('Se detuvo el cálculo. Puedes ajustar las entradas y reintentar.')

    def _on_destroy(self, event):
        if event.widget is self:
            self.requests.cancel()
            if self.timer is not None:
                self.after_cancel(self.timer)

    def complete(self, result):
        try:
            future.save(self.db, result)
        except (OSError, ValueError) as exc:
            self.status.set(f'La simulación se calculó. No se pudo guardar en el historial: {exc}')
        else:
            self.status.set('Simulación guardada. Los importes corresponden a los escenarios futuros.')
            self.reload_history()
        self.show_result(result)

    def show_result(self, result):
        self.result = result
        self.result_title.set(f'{result["nombre"]} · {result["metodo"]} · {result["moneda"]}')
        self.export_button.state(['!disabled'])
        self.detail.state(['!disabled'])
        for box, key in ((self.scenario_filter, 'escenario'), (self.period_filter, 'periodo'),
                         (self.object_filter, 'objeto')):
            box.configure(values=('Todos', *dict.fromkeys(row[key] for row in result['resultados'])))
            box.current(0)
        self.fill_results()
        self.tabs.select(self.results)

    @staticmethod
    def format_value(value, key):
        if value is None:
            return '—'
        if key == 'margen_pct':
            return f'{value:.2%}'
        if isinstance(value, float):
            return f'{value:,.4f}' if key == 'costo_unitario' else f'{value:,.2f}'
        return value

    def fill_results(self):
        self.result_tree.delete(*self.result_tree.get_children())
        for row in self.filtered_results()[1]:
            self.result_tree.insert('', 'end', values=[self.format_value(row.get(key), key) for key in RESULT_COLUMNS])

    def filtered_results(self):
        filters = {key: box.get() for key, box in (
            ('escenario', self.scenario_filter), ('periodo', self.period_filter), ('objeto', self.object_filter),
        ) if box.current() > 0}
        return filters, [row for row in self.result['resultados'] if all(row[key] == value for key, value in filters.items())]

    def show_details(self):
        result = self.result
        dialog = tk.Toplevel(self)
        dialog.title('Supuestos y validación')
        dialog.geometry('930x560')
        panel = ttk.Frame(dialog, padding=12)
        panel.pack(fill='both', expand=True)
        purchases = len(result['compras_adicionales'])
        pending = sum(row['margen'] is None for row in result['resultados'])
        ttk.Label(panel, text=(f'{result["guia"]}\nCompras adicionales proyectadas: {purchases}. '
                              f'Filas con margen pendiente: {pending}. El guion indica un dato pendiente o no aplicable. '
                              'El error es un promedio absoluto en la unidad de cada entrada, medido sobre periodos previos.'),
                  justify='left', wraplength=880).pack(fill='x', pady=(0, 6))
        tabs = ttk.Notebook(panel)
        tabs.pack(fill='both', expand=True)
        for title, fields, rows in (
            ('Validación por entrada', {'periodo': 'Periodo', 'entrada': 'Entrada', 'metodo': 'Método', 'datos': 'Datos',
                                        'horizonte_validado': 'Horizonte validado', 'error_absoluto': 'Error histórico',
                                        'base_proyectada': 'Valor base'}, result['detalle_proyeccion']),
            ('Compras adicionales', {'escenario': 'Escenario', 'fecha': 'Fecha', 'material': 'Material',
                                     'unidad': 'Unidad', 'cantidad': 'Cantidad', 'costo': 'Costo',
                                     'compra_referencia': 'Compra de referencia'}, result['compras_adicionales']),
            ('Fuentes', {'periodo': 'Periodo', 'archivo': 'Archivo'}, result['fuentes']),
        ):
            page = ttk.Frame(tabs, padding=6)
            tabs.add(page, text=title)
            tree = self._tree(page, fields)
            for row in rows:
                tree.insert('', 'end', values=[self.format_value(row.get(key), key) for key in fields])

    def reload_history(self):
        self.records = future.saved(self.db, self.account)
        self.history_tree.delete(*self.history_tree.get_children())
        for index, result in enumerate(self.records):
            self.history_tree.insert('', 'end', iid=str(index), values=(
                result['nombre'], result['creado'].replace('T', ' '), result['metodo'], result['origen']))

    def open_saved(self):
        focused = self.history_tree.focus()
        if focused:
            self.show_result(self.records[int(focused)])

    def export_result(self):
        path = filedialog.asksaveasfilename(parent=self, title='Exportar escenarios', defaultextension='.xlsx',
                                            initialfile='Simulacion_periodos_futuros.xlsx', filetypes=[('Excel', '*.xlsx')])
        if path:
            try:
                export(path, self.result)
                self.status.set('Reporte de simulación exportado.')
            except (OSError, ValueError) as exc:
                messagebox.showerror('Exportación', str(exc), parent=self)

    def ask_nexobot(self):
        on_results = self.tabs.select() == str(self.results) and self.result is not None
        payload = future.chat_context(self.result if on_results else None, self.diagnosis.get(),
                                      self.available.get(self.source.get()))
        if on_results:
            filters, rows = self.filtered_results()
            payload.update(filtros_resultados=filters, resultados_proyectados=rows)
            if filters:
                period_range = filters.get('periodo', '').split(' a ')
                left = limits(period_range[0])[0] if period_range[0] else date.min
                right = limits(period_range[-1])[1] if period_range[0] else date.max
                payload['compras_adicionales'] = [
                    purchase for purchase in payload['compras_adicionales']
                    if filters.get('escenario', purchase['escenario']) == purchase['escenario']
                    and left <= date.fromisoformat(purchase['fecha']) <= right
                ]
        self.app.show_nexobot(projection=payload)
