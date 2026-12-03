"""Ficha de empresa, recomendación ABC y revisión de entradas sin modificar la fuente."""
from collections import defaultdict
from decimal import Decimal
from statistics import median

import openpyxl
from openpyxl.styles import Font, PatternFill

from .model import number, validate_model
from .sectors import general_sector


ROUTES = {
    "Asignación directa · EC → OC": ("EC", "OC"),
    "Modelo 1 · EC → AC → OC": ("EC", "AC", "OC"),
    "Modelo con centros · EC → CA → AC → OC": ("EC", "CA", "AC", "OC"),
}
ELEMENT_SHEETS = {"EC": "Recursos", "CA": "Centros", "AC": "Actividades", "OC": "Objetos"}


def sector(kind):
    category = general_sector(kind)
    examples = {'Manufactura': 'procesos de producción, consumos y productos',
                'Comercio': 'compras, almacén, ventas y líneas de producto',
                'Servicios': 'horas, tareas y servicios prestados',
                'Por precisar': 'actividad principal, procesos y productos o servicios'}
    return category, examples[category]


def write_intake(path, account):
    work = openpyxl.Workbook()
    sheet = work.active
    sheet.title = "Ficha ABC"
    kind, examples = sector(account["tipo"])
    sheet.append(["Empresa", "Rubro", "Periodo", "Moneda", "Sistema actual"])
    sheet.append([account["empresa"], account["tipo"], None, None, None])
    instructions = work.create_sheet("Instrucciones")
    instructions.append(["Qué registrar"])
    instructions.append([f"Para este rubro indique {examples}."])
    instructions.append(["Liste un nombre real por fila en cada hoja. Complete Centros si comparte recursos entre áreas."])
    instructions.append(["Esta ficha identifica elementos; los importes e inductores se completan en la plantilla final."])
    for name in ELEMENT_SHEETS.values():
        work.create_sheet(name).append(["Nombre"])
    for tab in work:
        tab.freeze_panes = "A2"
        for cell in tab[1]:
            cell.fill = PatternFill("solid", fgColor="082858")
            cell.font = Font(color="FFFFFF", bold=True)
            tab.column_dimensions[cell.column_letter].width = 35
        for row in tab:
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
    instructions.column_dimensions["A"].width = 105
    try:
        work.save(path)
    finally:
        work.close()


def workbook_kind(path):
    from pathlib import Path
    if Path(path).suffix.lower() != ".xlsx":
        raise ValueError("Adjunte un archivo .xlsx.")
    book = openpyxl.load_workbook(path, read_only=True)
    try:
        return classify_sheets(book.sheetnames)
    finally:
        book.close()


def classify_sheets(sheetnames):
    sheets = set(sheetnames)
    if {"Identidad", "Modelo"} & sheets and {"Recursos", "Inductores", "Objetos"} <= sheets:
        return "final"
    if "Ficha ABC" in sheets:
        return "ficha"
    if {"Empresa", "Modelos_Costeo", "Compras"} <= sheets and {"Periodo", "Periodos"} & sheets:
        return "clásico"
    return "fuente"

def summarize_sources(sources, account):
    """Presenta la información leída del Excel, separada de los datos de la cuenta."""
    local=sources[-1].get('perfil_local') if sources else None
    if local:
        return local
    evidence = [f'{source["archivo"]} / {sheet["hoja"]}: {sheet["filas"]} filas con datos'
                for source in sources for sheet in source["hojas"] if sheet["filas"]]
    empty = [f'{sheet["hoja"]} · {field}'
             for source in sources for sheet in source["hojas"] for field in sheet.get("campos_sin_valor", [])]
    return {
        "empresa": "", "rubro": "", "sistema_actual": "",
        "moneda": "desconocido", "periodos": [], "objetos": [], "completos": evidence[:12],
        "pendientes": ["Confirmar periodo y moneda", "Confirmar sistema y elementos de costeo", *empty[:15]],
        "evidencias": [source["archivo"] for source in sources],
    }


def read_intake(path, book=None):
    own_book = book is None
    if own_book:
        book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        company, kind, period, currency, system = next(
            book["Ficha ABC"].iter_rows(min_row=2, max_row=2, max_col=5, values_only=True),
            (None,) * 5,
        )
        elements = {}
        for key, name in ELEMENT_SHEETS.items():
            rows = book[name].iter_rows(min_row=2, max_col=1, values_only=True) if name in book else []
            elements[key] = list(dict.fromkeys(str(row[0]).strip() for row in rows if row[0] and str(row[0]).strip()))
        completed = [f"{label}: {value}" for label, value in zip(
            ("Empresa", "Rubro", "Periodo", "Moneda", "Sistema actual"), (company, kind, period, currency, system),
        ) if value]
        completed.extend(f"{ELEMENT_SHEETS[key]}: {', '.join(values)}" for key, values in elements.items() if values)
        missing = [label for label, value in zip(
            ("Empresa", "Rubro", "Periodo", "Moneda", "Sistema actual"), (company, kind, period, currency, system),
        ) if not value]
        missing.extend(ELEMENT_SHEETS[key] for key in ("EC", "AC", "OC") if not elements[key])
        return {
            "empresa": str(company or "desconocido"), "rubro": str(kind or "Por precisar"),
            "sistema_actual": str(system or "desconocido"), "moneda": str(currency or "desconocido"),
            "periodos": [str(period)] if period else [], "objetos": elements["OC"], "elementos": elements,
            "pendientes": missing, "completos": completed, "evidencias": ["Ficha ABC y listas del Excel adjunto"],
        }
    finally:
        if own_book:
            book.close()


def recommend(profile, company_type):
    kind = sector(profile.get("rubro") or company_type)[0]
    elements = profile.get("elementos", {})
    source=profile.get('datos_fuente',{})
    direct, activities, centers = ROUTES
    if source.get('centros') and source.get('horas_oc') and (source.get('departamentos') or source.get('bases')):
        selected=centers
        reason=("El Excel registra centros de costos, bases de reparto y horas por centro y objeto. "
                "La ruta con centros permite separar los costos compartidos de la actividad que finalmente atiende cada objeto.")
    elif elements.get("CA") and elements.get("AC"):
        selected = centers
        reason = "La ficha identifica centros y actividades: conviene medir primero el consumo de cada área."
    elif not (elements.get("AC") or source.get('actividades') or source.get('horas_oc')) and (
            elements.get("EC") or kind == "Comercio"):
        selected = direct
        reason = "La información disponible permite empezar con recursos atribuibles a líneas u objetos de costo. Verifique que no queden costos compartidos sin una base."
    else:
        selected = activities
        reason = "La ruta por actividades permite explicar cómo los procesos consumen recursos y cómo ese costo llega a cada objeto."
    return selected, (
        f"Recomendación: {selected}.\n{reason}\n\n"
        f"1. {direct}. Ventaja: rápida con costos identificables. Límite: explica poco si varias actividades comparten recursos.\n"
        f"2. {activities}. Ventaja: muestra dónde se consumen los recursos. Límite: exige medir inductores por actividad.\n"
        f"3. {centers}. Ventaja: rastrea costos compartidos entre áreas. Límite: requiere bases adicionales y más mantenimiento.\n\n"
        + (f'Sistema de referencia: {profile["sistema_actual"]}. Objetos identificados: {len(profile["objetos"])}.\n\n'
           if profile.get('sistema_actual') and profile.get('objetos') else '')
        +
        f"Modelo recomendado: opción {tuple(ROUTES).index(selected) + 1}.\n\n"
        "Responda con el número o nombre de la ruta. Revisaré sus elementos y mostraré el diagrama para que lo confirme."
    )


def model_from_profile(profile, route):
    elements = profile.get("elementos", {})
    if not elements:
        return None
    missing = [ELEMENT_SHEETS[key] for key in ROUTES[route] if not elements.get(key)]
    if missing:
        raise ValueError("Complete estas listas en la ficha antes de armar esta ruta: " + ", ".join(missing))
    nodes, edges, previous = [], [], []
    for kind in ROUTES[route]:
        layer = [{"id": f"{kind}{i}", "name": name, "type": kind} for i, name in enumerate(elements[kind], 1)]
        for source in previous:
            for target in layer:
                edges.append({"source": source["id"], "target": target["id"],
                              "method": "direct" if len(layer) == 1 else "percentage", "unit": ""})
        nodes.extend(layer)
        previous = layer
    model = {"name": route, "nodes": nodes, "edges": edges}
    validate_model(model)
    return model


def audit_template(path, account, project, version, *, book=None, check=lambda: None):
    """Identify fields before calculation. Estimates only use the workbook as evidence."""
    own_book = book is None
    if own_book:
        book = openpyxl.load_workbook(path, read_only=True)
    try:
        for sheet in ("Identidad", "Modelo", "Periodo", "Recursos", "Inductores", "Objetos", "Gastos"):
            if sheet not in book:
                raise ValueError(f"Falta la hoja {sheet}. Use la plantilla final del proyecto.")
        identity = next(book["Identidad"].iter_rows(min_row=2,max_row=2,max_col=3,values_only=True), ())
        if identity != (account["id"], project, version):
            raise ValueError("La plantilla pertenece a otra empresa, proyecto o versión.")
        missing, optional, completed, estimates = [], [], [], []
        groups = defaultdict(list)

        def record(sheet, cell, label, value, required=True):
            check()
            if value is None or value == "":
                (missing if required else optional).append((sheet, cell, label))
            elif isinstance(value, str) and value.startswith("="):
                raise ValueError(f"{sheet}!{cell}: reemplace la fórmula por el valor fuente.")
            else:
                completed.append((sheet, cell, label))

        period = list(book["Periodo"].iter_rows(min_row=2, max_row=2, max_col=2, values_only=True))
        for label, cell, value in zip(("Periodo", "Moneda"), ("A2", "B2"), period[0] if period else (None, None)):
            record("Periodo", cell, label, value)
        for row, (ident, name, amount, qty, unit) in enumerate(book["Recursos"].iter_rows(min_row=2, max_col=5, values_only=True), 2):
            if not ident:
                continue
            if qty is None and unit is None:
                record("Recursos", f"C{row}", f"{name} · importe (o cantidad y costo unitario)", amount)
            else:
                record("Recursos", f"D{row}", f"{name} · cantidad", qty)
                record("Recursos", f"E{row}", f"{name} · costo unitario", unit)
                if amount is not None and (qty is None) != (unit is None):
                    known = number(unit if qty is None else qty, name)
                    if known:
                        estimates.append(("Recursos", f'{"D" if qty is None else "E"}{row}',
                                          str(number(amount, name) / known), "Importe de la misma fila ÷ factor informado"))
        for row, (source, target, method, unit, value) in enumerate(book["Inductores"].iter_rows(min_row=2, max_col=5, values_only=True), 2):
            if source:
                cell = f"E{row}"
                record("Inductores", cell, f"{source} → {target}", value)
                groups[(source, method, unit)].append((cell, value))
        for (_, method, _), rows in groups.items():
            pending = [cell for cell, value in rows if value in (None, "")]
            known = [number(value, "Inductor") for _, value in rows if value not in (None, "")]
            if not pending:
                continue
            candidates = []
            if method == "direct":
                candidates = [(cell, Decimal(1), "Regla directa del modelo confirmado") for cell in pending]
            elif method == "percentage" and len(pending) == 1 and sum(known) <= 1:
                candidates = [(pending[0], 1 - sum(known), "Saldo hasta 100 % para el mismo origen")]
            elif method == "quantity" and len(known) >= 2 and median(known) > 0:
                candidates = [(cell, median(known), "Mediana de inductores informados del mismo origen y unidad") for cell in pending]
            estimates.extend(("Inductores", cell, str(value), basis) for cell, value, basis in candidates)
        for row, (ident, name, qty, sales, cogs, sold, initial_qty, initial_value) in enumerate(
            book["Objetos"].iter_rows(min_row=2, max_col=8, values_only=True), 2,
        ):
            if not ident:
                continue
            record("Objetos", f"C{row}", f"{name} · producción", qty)
            record("Objetos", f"D{row}", f"{name} · ventas", sales, False)
            if any(v is not None for v in (sold, initial_qty, initial_value)):
                for col, label, value in zip(("F", "G", "H"), ("unidades vendidas", "saldo inicial", "valor inicial"),
                                             (sold, initial_qty, initial_value)):
                    record("Objetos", f"{col}{row}", f"{name} · {label}", value)
            else:
                record("Objetos", f"E{row}", f"{name} · costo de ventas", cogs, False)
        for row, (name, value) in enumerate(book["Gastos"].iter_rows(min_row=2, max_col=2, values_only=True), 2):
            if name:
                record("Gastos", f"B{row}", str(name), value, False)
        return completed, missing, optional, estimates
    finally:
        if own_book:
            book.close()


def apply_estimates(source, destination, estimates):
    book = openpyxl.load_workbook(source)
    try:
        trace = book["Supuestos ABC"] if "Supuestos ABC" in book else book.create_sheet("Supuestos ABC")
        if trace["A1"].value is None:
            trace.append(["Hoja", "Celda", "Valor estimado", "Base confirmada"])
        for sheet, cell, value, basis in estimates:
            if book[sheet][cell].value not in (None, ""):
                raise ValueError(f"{sheet}!{cell} ya tiene un valor.")
            book[sheet][cell] = float(number(value, f"{sheet}!{cell}"))
            trace.append([sheet, cell, str(value), basis])
        book.save(destination)
    finally:
        book.close()
