# Inicio con NexoBot

Ejecute `python -m app.main`. La bienvenida permite registrarse o iniciar sesion; cada cuenta tiene una empresa y sus datos persisten entre sesiones. **Configuracion IA** permite editar solamente el presupuesto mensual de referencia y consultar el gasto estimado; no bloquea consultas. Para registrar la clave fuera de la interfaz ejecute una vez `python -m app.nexobot.configure_key` e introdúzcala en la entrada oculta. No pegue la clave en los archivos del proyecto. Consulte [la guia NexoBot](docs/NEXOBOT.md).

La preparacion permite adjuntar o arrastrar Excel, revisar la interpretacion, confirmar un modelo con su diagrama y guardar una plantilla. Los proyectos configurables generan sus procesos segun las conexiones EC, CA, AC y OC. El acceso **Modelo 1 compatible** mantiene las pantallas y calculos de Frenosa dentro del espacio privado de la cuenta.

Las plantillas pueden incorporar datos de celdas verificadas y confirmadas, con su procedencia. El nuevo espacio de trabajo incluye dashboard, detalles, edicion para simulaciones, historial de periodos y versiones, y exportaciones. Los escenarios propuestos por NexoBot se calculan en copias independientes despues de confirmar sus supuestos.

La evaluacion real de OpenAI con las cuatro empresas sigue pendiente de configurar la clave; las pruebas locales y de respuestas simuladas no sustituyen esa evaluacion. El ejecutable se compilara despues de la validacion funcional.

Las referencias siguientes describen el flujo compatible anterior; la documentacion de NexoBot prevalece para cuentas, persistencia y modelos personalizados.

Actualizacion funcional del 1 de diciembre de 2026 (prevalece sobre las referencias anteriores a OT):
- El sistema es generico para empresas; Frenosa es un caso de estudio.
- El objeto de costo de Frenosa es Producto terminado. Se usa una sola hoja Objetos_Costo.
- Costos_Indirectos agrupa los registros de todos los recursos indirectos, manteniendo cada elemento separado. Inductores_CI_AC reune sus inductores. AC_OC_Pesos conserva las rutas de produccion y soporte, porque tienen pesos diferentes.
- La tabla fisica unica es objetos_costo; ordenes_trabajo es una vista interna de compatibilidad, sin datos independientes.
- Las pantallas y reportes usan EC-AC y AC-OC y matrices por objeto. Margen bruto = ventas - costo total de fabricacion, incluido soporte. No se presenta resultado operativo sin gastos administrativos, comerciales y financieros.
- Los nombres propuestos de inductores estan identificados; los porcentajes y costos originales se conservan. Los identificadores y metadatos tecnicos permanecen para trazabilidad y se ocultan de la vista principal.
- El agente y la compilacion del ejecutable se revisaran al finalizar la definicion del sistema.

# Sistema Informatico de Costos ABC

Aplicativo desktop offline para la Monografia 01 del curso GE605U Sistema y Gestion Financiera.

El sistema implementa el **Modelo 1 de costeo ABC** para distintas empresas; Frenosa es el caso de estudio, importando datos desde un Excel maestro y generando calculos, reportes, dashboard, documentos Word y pruebas funcionales.

## Ejecutar

```bash
python -m app.main
```

## Flujo de uso

1. Abrir la aplicación e iniciar sesión. La lista de archivos cargados comienza vacía. **Historial de importaciones**
   permite cargar nuevamente los periodos guardados de la cuenta.
2. *Seleccionar* uno o varios Excel maestros (Ctrl/Shift + clic), por ejemplo `data/frenosa_datos_entrada_abc.xlsx` o los de `data/simulacion_2010/`. Cada archivo es un mes: el sistema lo identifica por su hoja `Periodo`.
3. *Validar estructura* (valida todos) e *Importar a SQLite* (importa y calcula cada mes).
4. En *Seleccion del periodo de analisis* elegir el tipo (mensual, bimestral, trimestral, cuatrimestral, semestral, anual) y el periodo. Solo aparecen los tipos posibles con los meses consecutivos cargados (enero y febrero → mensual o bimestral).
5. Seleccionar `Modelo 1` y presionar `Ejecutar calculo`.
6. Revisar Datos importados, Proceso 1, Proceso 2 AC-OC (produccion y soporte), hoja de costos, estado de resultados, dashboard y evolucion.
7. Simular: clic en una celda con lapiz (✎), nuevo valor, *Ejecutar nuevos cálculos*; *Reestablecer valores iniciales* vuelve a los datos de los Excel.
8. En **Reportes**, elegir la carpeta al generar los Excel, Word, el kardex, el dashboard PNG o el informe de pruebas.
   Si un archivo con el mismo nombre ya existe, la aplicación guarda una copia numerada.
9. Para planificar, abrir **Simular periodos futuros** en Inicio. Seleccionar el origen,
   la frecuencia y el método, revisar los supuestos y pulsar **Calcular y guardar simulación**.
   El módulo compara costo, ventas y margen cuando hay sustento para calcularlos. Permite
   volver a abrir los escenarios o exportarlos a Excel. Consulta la
   [guía de proyección y simulaciones](docs/NEXOBOT.md#simular-periodos-futuros).

## Modelo de costeo

Solo se ofrece el Modelo 1. Flujo: elementos de costo a actividades (EC-AC), y actividades a objetos de costo (AC-OC). Produccion y soporte mantienen sus pesos propios dentro del mismo modulo AC-OC.

## Reportes generados

- `Reporte_Proceso_1_EC_AC.xlsx`
- `Reporte_Proceso_2_AC_OT.xlsx`
- `Reporte_Hoja_Costos_OT.xlsx`
- `Reporte_Estado_Resultados.xlsx`
- `Reporte_Dashboard.xlsx`

## Documentos generados

- `Manual_descriptivo.docx`
- `Manual_usuario.docx`
- `Informe_pruebas.docx`
- `Informe_propuestas_mejora.docx`
- `Analisis_funcional_diseno_sistema.docx`
- `Codigos_programacion_principales.docx`

## Objetos de costo y datos fuente

La unica hoja de objetos es `Objetos_Costo`, con una columna para el tipo. En Frenosa son productos terminados: FORRO FEF 00014P SW50, FORRO FEF 00014P FRE-9000 y FORRO FEF 00011P FRE9002. `ordenes_trabajo` es una vista interna de compatibilidad y no tiene datos independientes.

`Costos_Indirectos` reune personal indirecto, servicios, operacionales, no operacionales, instalaciones, mantenimiento, control de calidad e ingenieria y desarrollo, manteniendo cada elemento separado. `Inductores_CI_AC` contiene sus inductores y `AC_OC_Pesos` conserva las rutas Produccion y Soporte. Los nombres propuestos de inductores estan identificados.

Los Excel contienen datos fuente; la aplicacion calcula costos y resultados. Los precios unitarios de venta estan guardados como valores numericos. El margen bruto incluye todos los costos de fabricacion, incluido soporte.

## Kardex de materiales directos (hoja Compras) = fuente del CMD

- Ya no existe la hoja/tabla `Materiales_Directos`. El costo de material directo (CMD) de cada OT sale del **kardex por promedio ponderado** de la hoja `Compras` (obligatoria): saldo inicial, compras con IGV (19 % en 2010) y flete, devoluciones a proveedor y salidas (consumos) a la OT de la columna `destino` (codigo_ot u ot_id).
- Costo de compra = (cantidad × precio con IGV / (1 + IGV) + flete) / cantidad; salidas al costo promedio vigente; saldo inicial + compras − salidas = saldo final (`app/kardex_compras.py`). CMD de la OT = suma de sus salidas valorizadas (`app/costing_direct.py`).
- En los Excel incluidos, las salidas reproducen el CMD anterior (en julio, las cantidades y costos unitarios del Cuadro 1 del caso) con diferencias menores a S/ 0.000001: los resultados no cambian. Los objetivos usados estan en `tools/cmd_objetivo_2010.json`.
- El kardex muestra todos los materiales y permite filtrar uno. Sus datos de entrada son editables para simular; los saldos y costos promedio los calcula la aplicacion.
- **Donde se ve:** *Datos importados* → `compras` o `kardex_compras` (kardex valorizado por material); *Reportes* → *Generar kardex promedio (Excel)*.
- **Hoja `Ventas`:** `cantidad_vendida` y `valor_venta_unitario_soles` (= ventas netas / cantidad).

## Varios meses: analisis mensual, bimestral, trimestral, semestral, anual

- Cada Excel importado se valida, importa y calcula por separado; se guardan sus datos (valores iniciales) y resultados (`mp_periodos`, `mp_datos`, `mp_resultados`). Si se importa otra vez el mismo mes, se reemplaza. *Quitar archivos cargados* deja el sistema vacio.
- Un mes: el calculo ABC normal (con *Ver calculos*). Varios meses: las pestañas muestran el consolidado del periodo (importes sumados; costo unitario = costo / cantidad del periodo; rentabilidad = margen bruto / ventas del periodo; peso AC-OC efectivo; las OT de cada mes se agrupan por producto). *Ver calculos* muestra la fila mes por mes y *Datos importados* tiene un selector de mes.
- Pestaña *Evolucion*: mes a mes del periodo, comparativo por subperiodo del año (con los meses cargados) y kardex del periodo.
- *Generar reportes Excel* agrega `Reporte_Analisis_Periodos_<periodo>.xlsx` (hojas consolidadas con SUMIFS sobre el detalle mensual).

## Simulacion para la toma de decisiones

- Celdas modificables (el cursor muestra un lapiz ✎): valores numericos de *Datos importados* del mes visible; en *Proceso 1* PD, otros recursos y soporte de cada actividad; en *Proceso 2* el peso AC-OC; en *Hoja de costos* cantidad producida, CMD y CSD; en *Estado de resultados* ventas netas. Clic → cuadro con el nuevo valor → *Aceptar* o *Cancelar*.
- *Ejecutar nuevos cálculos* recalcula todo con los valores modificados; la franja amarilla y *Ver comparacion y cambios* muestran valores iniciales vs. nuevos (ventas, costos, margen, rentabilidad por OT) y la lista de cambios.
- *Reestablecer valores iniciales* (junto a *Volver a pantalla inicial*) descarta los cambios y recalcula.
- En un periodo de varios meses, el nuevo total se reparte entre los meses en proporcion a sus valores (los pesos se aplican igual a todos los meses). Los cambios se guardan en `sim_ajustes`; los Excel no se modifican.

## Pantallas

- Pestañas con barras de desplazamiento generales (el contenido no se aprieta), pestañas mas espaciadas y numeros con separador de miles.
- Pantalla inicial desplazable con el grafico del modelo grande, zoom, barras y *Ver en pantalla completa*.

## Simulación 2010 (enero a diciembre)

`data/simulacion_2010/` trae 12 Excel maestros (uno por mes) con la estructura del caso de julio 2010: julio con los datos reales y los demás meses con datos ficticios. Según el sistema, enero, febrero y noviembre tienen rentabilidad bruta negativa y junio, agosto, setiembre y octubre superan a julio. `Resumen_simulacion_2010.xlsx` resume los resultados. Ver `data/simulacion_2010/LEEME.md`; generador en `tools/simular_periodos_2010.py`.

## Agente IA de Finanzas y Contabilidad

Pestaña **Agente IA Finanzas** (y consola `python -m app.agente_ia`). El agente:

1. **Interpreta** preguntas en lenguaje cotidiano y las reformula con el vocabulario del Modelo ABC por Órdenes de Trabajo:
   - `¿cuál es producto con más ventas?` → `¿Cuál es el objeto de costo que genera más ingresos?`
   - `¿Qué producto generó más costos?` → `¿Cuál objeto de costo generó más costo de ventas?`
2. **Responde** leyendo los datos importados y los cálculos ya generados (fórmula, periodo, fuente y observaciones).
3. **Propone mejoras** cuantificadas (impacto estimado en margen bruto) y sugiere el área responsable.
4. Usa el **kardex por promedio ponderado** (`app/agente_ia/kardex.py`, mismas reglas de `inventory_average.py`) para el CMD, el costo promedio de salida y el saldo de inventario, y lo concilia con la tabla `kardex_promedio`.

**Solo lectura:** abre SQLite con `mode=ro` y `PRAGMA query_only`, acepta únicamente `SELECT`, no importa, no calcula, no genera archivos ni corre pruebas. Ante un pedido de cambio ("modifica", "borra", "sube el costo…") responde que no realiza cambios.

Base de conocimiento: `app/agente_ia/preguntas_base.txt` (48 preguntas en 6 categorías). Se puede editar el txt para agregar preguntas: las líneas `N. pregunta` son preguntas y las demás, categorías. Ejemplos de redacción y plantillas de "el mayor / el menor" en `app/agente_ia/catalogo.py`; sinónimos en `app/agente_ia/lexico.py`. Funciona sin internet (no usa modelos externos), por eso va dentro del `.exe`.

```bash
python -m app.agente_ia "¿Qué producto generó más costos?"
python -m app.agente_ia --propuestas
python -m unittest tests.test_agente_ia tests.test_kardex_compras tests.test_simulacion_2010 tests.test_analisis_periodos -v
```

## Pruebas

El boton de pruebas utiliza las rutas seleccionadas y una base temporal por Excel. Los resultados del analisis activo no se reemplazan. Los informes y archivos de prueba se guardan en `reports/Pruebas/<ejecucion>/`. El comando de pruebas tambien usa una base temporal por defecto; `--db` permite indicar expresamente una base de prueba.

```bash
python -m app.tests_runner
```

Correcciones de integridad: los movimientos de Compras que no pueden valorizarse (incluido stock insuficiente o destino sin OT) bloquean el calculo. Las advertencias de importacion se conservan por mes y se muestran al cargar los archivos.

El estado de resultados descuenta el CSD antes del margen bruto. Las simulaciones de costos conservan `base_calculada_soles` y `ajuste_simulacion_soles`; los detalles, totales y asignaciones usan el mismo resultado ajustado. La precision y las reglas de redondeo existentes se mantienen.

El kardex exportado utiliza los meses de la ejecucion consolidada, con hojas por mes/material y resumen del periodo. Cambiar el mes visible no cambia ese reporte. Las OT de los reportes de Proceso 2 conservan sus codigos al consolidar.

Cada sesion de varios meses corresponde a una misma empresa y modelo. Si otro archivo identifica una empresa o modelo diferente, se rechaza antes de reemplazar los meses cargados; la misma empresa/modelo puede actualizar su mes.

## Compilar EXE

En Windows:

```bat
build_windows.bat
```

La compilacion genera un unico archivo ejecutable:

```text
dist\Sistema_Costos_ABC_Frenosa.exe
```

Para usarlo en otra maquina, copie solo ese `.exe`. No requiere internet, Python ni instalacion de librerias. Al ser `onefile`, puede tardar unos segundos adicionales al abrir porque Windows extrae dependencias internas en una carpeta temporal.

El sistema no contiene datos calculados hardcodeados. Los calculos se reproducen desde el Excel maestro importado y se guardan en SQLite local.

## Revision de regresiones del 2 de diciembre de 2026

Se recuperaron los precios de venta del maestro y los doce meses, la edicion para simulaciones, los detalles de Ver calculos, la sincronizacion de Ir al modulo y los tres materiales del kardex. Los reportes conservan los detalles y graficos ademas de las matrices. Los porcentajes originales y la precision del calculo se conservan.

La revision previa paso 62 pruebas automatizadas y 14 comprobaciones funcionales, incluida la comparacion con los resultados de referencia de los doce meses. El agente y el ejecutable se revisaran al finalizar la definicion de la aplicacion.

Actualizacion de usabilidad del 2 de diciembre de 2026: los inductores CI-AC muestran el nombre del recurso; las tablas ofrecen Ver detalles mediante un ojo y una ventana, sin panel inferior. Proceso 2 muestra totales por objeto, distinguiendo MOD + CIF de CIF sin MOD. El Excel de julio conserva sus datos y tiene formato legible.

Cierre previo a NexoBot (2 de diciembre de 2026): el archivo de julio fue regenerado y su apertura normal se verifico en Microsoft Excel. Se conservaron las 16 hojas y todos sus valores. Las ultimas comprobaciones incluyeron 11 pruebas de interfaz y 8 pruebas de integridad y resultados de los doce meses. NexoBot y la nueva compilacion del ejecutable quedan para la siguiente etapa.
