from __future__ import annotations

import argparse
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Callable

from .constants import DEFAULT_DB_PATH, DEFAULT_EXCEL_PATH, OUTPUT_DOCUMENTS, OUTPUT_REPORTS, REPORTS_DIR
from .costing_abc import run_model_1_calculation
from .database import db_session, initialize_database, latest_run_id, quote_identifier
from .documents import generate_all_documents
from .importers import import_excel_to_sqlite, validate_workbook
from .model_availability import evaluate_models
from .reports import generate_all_reports


def run_selected_files_tests(excel_paths: list[str | Path], output_dir: str | Path = REPORTS_DIR) -> tuple[list[dict], Path]:
    """Prueba rutas reales en bases descartables; no recibe ni modifica la base de la sesion."""
    from .documents import generate_informe_pruebas

    if not excel_paths:
        raise ValueError("Seleccione al menos un Excel maestro para ejecutar las pruebas.")
    destino = Path(output_dir) / "Pruebas" / datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    results = []
    with tempfile.TemporaryDirectory(prefix="abc_pruebas_") as tmp:
        for i, ruta in enumerate(excel_paths, start=1):
            ruta = Path(ruta)
            # Nombres cortos: el proyecto puede estar en una ruta profunda de OneDrive.
            carpeta = destino / f"{i:02d}"
            filas = run_functional_tests(ruta, Path(tmp) / f"prueba_{i}.sqlite", carpeta, carpeta)
            results.extend({**f, "archivo": ruta.name} for f in filas)
        informe = generate_informe_pruebas(Path(tmp) / "prueba_1.sqlite", results, destino)
    return results, informe


def _count(conn, table: str, run_id: int | None = None) -> int:
    quoted = quote_identifier(table)
    if run_id is None:
        return conn.execute(f"SELECT COUNT(*) FROM {quoted}").fetchone()[0]
    return conn.execute(f"SELECT COUNT(*) FROM {quoted} WHERE run_id = ?", (run_id,)).fetchone()[0]


def _record(results: list[dict], name: str, func: Callable[[], str | None]) -> None:
    try:
        detail = func() or "Conforme"
        results.append({"prueba": name, "ok": True, "detalle": detail})
    except Exception as exc:
        results.append({"prueba": name, "ok": False, "detalle": str(exc)})


def run_functional_tests(
    excel_path: str | Path = DEFAULT_EXCEL_PATH,
    db_path: str | Path = DEFAULT_DB_PATH,
    reports_dir: str | Path = REPORTS_DIR,
    documents_dir: str | Path = REPORTS_DIR,
) -> list[dict]:
    excel_path = Path(excel_path)
    db_path = Path(db_path)
    reports_dir = Path(reports_dir)
    documents_dir = Path(documents_dir)
    initialize_database(db_path)
    results: list[dict] = []
    state: dict[str, int] = {}

    _record(
        results,
        "Validacion de hojas obligatorias",
        lambda: _assert_validation(excel_path),
    )
    _record(
        results,
        "Importacion correcta del Excel",
        lambda: _assert_import(excel_path, db_path),
    )
    _record(
        results,
        "Seleccion exclusiva del Modelo 1",
        lambda: _assert_model_blocking(db_path),
    )
    _record(
        results,
        "Ejecucion de calculo ABC",
        lambda: _assert_calculation(db_path, state),
    )
    for name, table in [
        ("Calculo MOD -> AC", "mod_actividad"),
        ("Calculo otros recursos -> AC", "otros_recursos_actividad"),
        ("Calculo soporte -> AC", "soporte_actividad"),
        ("Calculo AC -> OT", "produccion_ot"),
        ("Calculo hoja de costos", "hoja_costos_ot"),
    ]:
        _record(results, name, lambda table=table: _assert_generated_rows(db_path, table, state["run_id"]))
    _record(
        results,
        "Generacion de reportes Excel",
        lambda: _assert_reports(db_path, reports_dir),
    )
    _record(
        results,
        "Kardex promedio ponderado (hoja Compras)",
        lambda: _assert_kardex_compras(db_path, reports_dir),
    )
    _record(
        results,
        "Analisis por periodos (consolidado de meses)",
        lambda: _assert_analisis_periodos(db_path),
    )
    _record(
        results,
        "Agente IA Finanzas: interpretacion y solo lectura",
        lambda: _assert_agente(db_path),
    )
    _record(
        results,
        "Generacion de documentos Word",
        lambda: _assert_documents(db_path, documents_dir, results),
    )
    return results


def _assert_validation(excel_path: Path) -> str:
    result = validate_workbook(excel_path)
    if not result.ok:
        raise AssertionError("; ".join(issue.message for issue in result.errors))
    return f"Excel valido con {len(result.warnings)} advertencias."


def _assert_import(excel_path: Path, db_path: Path) -> str:
    result = import_excel_to_sqlite(excel_path, db_path)
    if not result.ok:
        raise AssertionError("; ".join(issue.message for issue in result.errors))
    with db_session(db_path) as conn:
        empresas = _count(conn, "empresas")
        ots = _count(conn, "ordenes_trabajo")
        actividades = _count(conn, "actividades")
    if empresas == 0 or ots == 0 or actividades == 0:
        raise AssertionError("No se importaron empresas, ordenes o actividades.")
    return f"Importadas {sum(result.imported_rows.values())} filas no vacias."


def _assert_model_blocking(db_path: Path) -> str:
    models = evaluate_models(db_path)
    if [item.code for item in models] != ["MODELO_1"]:
        raise AssertionError("La seleccion debe contener unicamente el Modelo 1.")
    if not models[0].available:
        raise AssertionError(models[0].reason)
    return "Modelo 1 es el unico modelo seleccionable y esta disponible."



def _assert_calculation(db_path: Path, state: dict[str, int]) -> str:
    run_id = run_model_1_calculation(db_path)
    state["run_id"] = run_id
    if not run_id:
        raise AssertionError("No se genero run_id.")
    return f"Calculo completado con run_id {run_id}."


def _assert_generated_rows(db_path: Path, table: str, run_id: int) -> str:
    with db_session(db_path) as conn:
        count = _count(conn, table, run_id)
    if count == 0:
        raise AssertionError(f"La tabla {table} no tiene resultados.")
    return f"{table}: {count} filas."


def _assert_reports(db_path: Path, reports_dir: Path) -> str:
    paths = generate_all_reports(db_path, reports_dir)
    missing = [name for name in OUTPUT_REPORTS if not (reports_dir / name).exists()]
    if missing:
        raise AssertionError("Reportes faltantes: " + ", ".join(missing))
    return f"Reportes generados: {len(paths)}."


def _assert_kardex_compras(db_path: Path, reports_dir: Path) -> str:
    from .kardex_compras import conciliacion_cmd, kardex_desde_base

    with db_session(db_path) as conn:
        items = kardex_desde_base(conn)
        conciliacion = conciliacion_cmd(conn, items)
    if not items:
        return "El Excel no trae hoja Compras (opcional); no hay kardex que verificar."
    no_cuadra = [item.item_codigo for item in items if not item.cuadra]
    if no_cuadra:
        raise AssertionError(f"La comprobacion del kardex no cuadra en: {', '.join(no_cuadra)}")
    if not (reports_dir / "Reporte_Kardex_Promedio.xlsx").exists():
        raise AssertionError("No se genero Reporte_Kardex_Promedio.xlsx")
    descuadre = [c["material_id"] for c in conciliacion if not c["cuadra"]]
    if descuadre:
        raise AssertionError(f"Las salidas del kardex no igualan al CMD en: {', '.join(descuadre)}")
    total = sum(item.saldo_final_total for item in items)
    salidas = sum(c["salida_soles"] for c in conciliacion)
    return (f"{len(items)} materiales; saldo inicial + compras - salidas = saldo final; "
            f"salidas S/ {salidas:,.2f} = CMD en {len(conciliacion)} materiales; saldo final S/ {total:,.2f}.")


def _assert_analisis_periodos(db_path: Path) -> str:
    """Guarda el periodo calculado en una base temporal y comprueba que el consolidado de ese mes
    reproduce la hoja de costos y el estado de resultados (la base de trabajo no se modifica)."""
    import tempfile

    from . import analisis_periodos as ap

    with tempfile.TemporaryDirectory(prefix="abc_mp_") as tmp:
        destino = Path(tmp) / "mp.sqlite"
        initialize_database(destino)
        mes = ap.guardar_resultados(db_path, destino, archivo="prueba")
        payload = ap.analizar(destino, [(mes.anio, mes.mes)], "Mensual")
    with db_session(db_path) as conn:
        run_id = latest_run_id(conn)
        hoja = [dict(r) for r in conn.execute("SELECT * FROM hoja_costos_ot WHERE run_id = ?", (run_id,))]
        estado = [dict(r) for r in conn.execute("SELECT * FROM estado_resultados_ot WHERE run_id = ?", (run_id,))]
    for filas, clave, campos in ((hoja, "hoja", ap.CAMPOS_HOJA + ["costo_unitario_ot"]),
                                 (estado, "estado", ap.CAMPOS_ESTADO + ["rentabilidad_operativa"])):
        for fila in filas:
            agregado = next(x for x in payload[clave] if x["codigo_producto"] == fila["codigo_producto"])
            for campo in campos:
                if abs(agregado[campo] - (fila[campo] or 0)) > 1e-9:
                    raise AssertionError(f"{clave}.{campo} difiere en {fila['codigo_producto']}")
    return (f"{mes.etiqueta}: el consolidado de un mes reproduce la hoja de costos y el estado de resultados "
            f"({len(hoja)} OT); rentabilidad {payload['kpis']['rentabilidad_global'] * 100:,.2f}%.")


def _assert_agente(db_path: Path) -> str:
    import hashlib

    from .agente_ia import AgenteFinanzas

    antes = hashlib.sha256(db_path.read_bytes()).hexdigest()
    agente = AgenteFinanzas(db_path)
    esperado = {
        "cual es producto con mas ventas?": "¿Cuál es el objeto de costo que genera más ingresos?",
        "Que producto genero mas costos?": "¿Cuál objeto de costo generó más costo de ventas?",
    }
    for pregunta, reformulada in esperado.items():
        obtenida = agente.consultar(pregunta).interpretacion.interpretada
        if obtenida != reformulada:
            raise AssertionError(f"'{pregunta}' se interpreto como '{obtenida}'.")
    reconocidas = sum(
        1 for base in agente.catalogo
        if (agente.consultar(base.texto).interpretacion.pregunta or base).codigo == base.codigo
    )
    agente.propuestas()
    if hashlib.sha256(db_path.read_bytes()).hexdigest() != antes:
        raise AssertionError("El agente modifico la base de datos.")
    return f"{reconocidas}/{len(agente.catalogo)} preguntas del catalogo reconocidas; base sin cambios."


def _assert_documents(db_path: Path, documents_dir: Path, test_results: list[dict]) -> str:
    paths = generate_all_documents(db_path, documents_dir, test_results)
    missing = [name for name in OUTPUT_DOCUMENTS if not (documents_dir / name).exists()]
    if missing:
        raise AssertionError("Documentos faltantes: " + ", ".join(missing))
    return f"Documentos generados: {len(paths)}."


def main() -> None:
    parser = argparse.ArgumentParser(description="Ejecuta pruebas funcionales del Sistema de Costos ABC Frenosa.")
    parser.add_argument("--excel", default=str(DEFAULT_EXCEL_PATH))
    parser.add_argument("--db", default=None, help="Base de prueba explicita; si se omite se usa una base temporal.")
    parser.add_argument("--reports-dir", default=str(REPORTS_DIR))
    args = parser.parse_args()
    if args.db:
        results = run_functional_tests(args.excel, args.db, args.reports_dir, args.reports_dir)
    else:
        results, informe = run_selected_files_tests([args.excel], args.reports_dir)
        print(f"Informe de pruebas: {informe}")
    for item in results:
        status = "OK" if item["ok"] else "ERROR"
        print(f"[{status}] {item['prueba']}: {item['detalle']}")
    if not all(item["ok"] for item in results):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
