# NexoCost · Costeo ABC y simulación de periodos

Aplicación de escritorio para Windows que convierte datos de Excel en **costos por actividad y objeto de costo**, con reportes y escenarios para comparar decisiones. Comenzó como un proyecto del curso GE605U Sistema y Gestión Financiera, con Frenosa como caso de estudio.

## Qué puedes hacer

- **Calcular costos ABC** con el Modelo 1 compatible o preparar un modelo configurable con recursos, centros de costo, actividades y objetos de costo. El motor sigue las conexiones y los inductores confirmados.
- **Revisar resultados** por empresa, modelo y periodo. La aplicación muestra hojas de costos, estado de resultados, dashboard, evolución y kardex de materiales.
- **Simular cambios** en los valores importados o proyectar periodos futuros. El módulo de proyección compara costos, ventas y margen de los escenarios Base, Favorable y Adverso cuando los datos lo permiten.
- **Exportar** reportes Excel, documentos Word, kardex, dashboard PNG e informes de pruebas a la carpeta que elijas.
- **Consultar a NexoBot** para preparar modelos, revisar supuestos y explicar los resultados. La aplicación valida las entradas y realiza los cálculos.

## Inicio rápido

En Windows, desde la carpeta del proyecto y con Python instalado. La versión usada en las pruebas fue Python 3.12.

```powershell
python -m pip install -r requirements.txt
python -m app.main
```

1. Regístrate o inicia sesión. Cada cuenta tiene su propio espacio de datos.
2. Para probar el **Modelo 1**, selecciona [el Excel maestro de Frenosa](data/frenosa_datos_entrada_abc.xlsx) o varios maestros de [la muestra de 2010](data/simulacion_2010/LEEME.md). Pulsa **Validar estructura** e **Importar a SQLite**.
3. En **Selección del periodo de análisis**, elige el periodo y pulsa **Ejecutar cálculo**. Usa **Ver cálculos** para revisar el detalle de las asignaciones.
4. En **Reportes**, elige la carpeta de destino. Las nuevas exportaciones se numeran cuando el nombre ya existe.

También puedes abrir **Preparar costeo con Nexi** para adjuntar fuentes, confirmar el modelo y generar una plantilla con sus datos, supuestos y procedencia. La plantilla se completa e importa desde Inicio. Consulta la [guía de NexoBot](docs/NEXOBOT.md).

La lista activa de archivos se vacía al cerrar sesión o la aplicación. **Historial de importaciones** permite recuperar los periodos guardados. **Quitar archivos cargados** también conserva los datos, ajustes y resultados archivados.

## Demostración de periodos futuros

1. Importa los doce Excel de [la muestra Frenosa 2010](data/simulacion_2010/LEEME.md). Julio contiene los datos del caso y los otros meses son datos ficticios para practicar.
2. En Inicio, abre **Simular periodos futuros**. Elige **Híbrida**, frecuencia **Bimestral** y **2 periodos**. La cobertura será enero a abril de 2011.
3. Revisa los supuestos. Para esta demostración, activa **Cubrir faltantes de materia prima** y pulsa **Calcular y guardar simulación**.
4. En **Comparar escenarios**, filtra un forro y un bimestre. Revisa el costo unitario y el cambio frente a la base. **Ver supuestos y validación** muestra las entradas proyectadas y las compras adicionales. Puedes exportar la simulación a Excel.

En modo **Manual** se toma el último periodo como punto de partida. **Histórica** compara métodos a partir de los datos disponibles. **Híbrida** combina esa proyección con ajustes. La aplicación indica cuándo faltan periodos comparables o datos para calcular el margen. Consulta las [reglas de proyección](docs/NEXOBOT.md#simular-periodos-futuros).

## Datos y cálculos del Modelo 1 compatible

- Los Excel maestros contienen datos fuente. La aplicación calcula el costeo y conserva la precisión de los valores originales.
- `Objetos_Costo` identifica el tipo de objeto. En Frenosa son tres productos terminados. `Costos_Indirectos` e `Inductores_CI_AC` alimentan EC–AC. `AC_OC_Pesos` conserva las rutas de producción y soporte.
- El kardex de `Compras` valoriza los consumos por promedio ponderado y alimenta el costo de material directo. Un consumo sin stock o con destino inválido bloquea el cálculo.
- El análisis admite meses, bimestres, trimestres, cuatrimestres, semestres y años cuando se han cargado los meses consecutivos. El costo unitario consolidado usa el costo total dividido entre la producción total. En el estado de resultados del caso se incluyen todos los costos de fabricación y soporte en el margen bruto.
- Las celdas con el lápiz admiten ajustes. **Ejecutar nuevos cálculos** aplica los cambios a la simulación. **Restablecer valores iniciales** recupera los valores importados.

## NexoBot y Preguntas Frecuentes

El costeo, la consulta de archivos y la generación de reportes funcionan localmente. El chat de NexoBot y el dictado requieren conexión y una clave de OpenAI. Para guardar la clave en Credenciales de Windows, ejecuta:

```powershell
python -m app.nexobot.configure_key
```

**Configuración IA** muestra el consumo estimado y permite cambiar el presupuesto de referencia. La aplicación avisa al llegar al 80 % y las consultas continúan disponibles. El catálogo local **Preguntas Frecuentes** se puede consultar sin conexión. La [guía de NexoBot](docs/NEXOBOT.md) explica la preparación de plantillas, las consultas y los límites.

## Pruebas y compilación

```powershell
python -B -m unittest discover -s tests -p "test_*.py" -v
```

La [guía de pruebas](tests/README.md) describe la verificación de los doce meses de Frenosa, los casos de periodos futuros y las pruebas de interfaz. En Windows, `build_windows.bat` ejecuta la compilación de un archivo único en `dist\Sistema_Costos_ABC_Frenosa.exe`. La validación final del ejecutable sigue pendiente.

Consulta el [contexto académico y técnico](CONTEXT.md) y el [manual de marca de NexoCost](parte_visual/BRAND-BOOK/Manual_de_marca.md).
