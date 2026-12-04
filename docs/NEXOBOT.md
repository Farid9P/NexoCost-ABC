# NexoBot: uso y arquitectura

El módulo clásico **Preguntas Frecuentes** contiene el catálogo de consultas.
En el chat, **Enter** envía y **Shift + Enter** inserta una línea. Para dictar,
pulse **🎙 Dictar**, hable y pulse **Detener**. El audio se envía a OpenAI para
transcribirlo en español. La transcripción queda en el cuadro editable y se envía
como pregunta cuando pulse **Enviar**. El dictado requiere micrófono, conexión y
la clave configurada de NexoBot. Su costo estimado se suma al consumo local.

## Funciones clásicas en plantillas Nexi (3 de diciembre de 2026)

Las plantillas importadas conservan Ver cálculos, matrices por destino, totales por
objeto, propuestas editables e informe de pruebas. Los valores numéricos de Recursos,
Inductores, Objetos, Gastos y movimientos de Compras se pueden simular en Datos
importados. Ejecute nuevos cálculos para validar el conjunto de cambios, incluidos
los porcentajes. Restablecer recupera las entradas originales. La comparación muestra
los cambios y la diferencia de costo por objeto. No se permite editar resultados
derivados como saldos del kardex ni fórmulas: sus entradas determinan el resultado.

Los cambios se guardan por importación en SQLite, separados del Excel original.
La exportación Excel incluye Entradas_simulacion.xlsx para reproducir el escenario.
Los reportes se bloquean mientras haya cambios pendientes de recalcular. El informe
de pruebas valida las entradas y comprueba la reproducibilidad de dos ejecuciones.
El flujo de maestros conserva sus controles anteriores, incluidos análisis de varios
meses y dashboard clásico. Las plantillas Nexi mantienen su cobertura de origen;
no se inventa una evolución mensual a partir de un importe anual agregado.

La lista de archivos cargados en Inicio empieza vacía al iniciar sesión. **Historial
de importaciones** permite volver a cargar maestros o plantillas de la cuenta.
**Quitar archivos cargados** retira la selección activa y conserva las importaciones,
ejecuciones y simulaciones guardadas. Desde **Reportes** se elige la carpeta de cada
exportación; los nombres repetidos reciben un sufijo numérico.
El comparativo de **Evolución** y el Excel de análisis incluyen los meses cargados.
Usan los resultados de la ejecución activa y los valores importados de los demás meses.

NexoBot recibe ayuda sobre módulos, resultados, fórmulas de asignación, gastos,
propuestas editadas, entradas, supuestos, procedencia y cambios de simulación del
análisis activo. Advierte cuando los resultados son anteriores a cambios pendientes.
Las consultas priorizan registros relacionados con la pregunta cuando hay muchos
datos; las muestras parciales se identifican. La IA explica resultados proporcionados
por la aplicación y señala información ausente; no garantiza contestar sin errores.

## Iniciar

Instale las dependencias de `requirements.txt` y ejecute `python -m app.main`.
La nueva dependencia `tkinterdnd2` permite arrastrar archivos. Si no esta instalada,
el boton Adjuntar Excel sigue disponible.

Registre nombre de usuario, contraseña de al menos ocho caracteres, empresa y tipo.
Cada cuenta representa una empresa. Las contraseñas se guardan con scrypt y sal
aleatoria; la aplicacion no puede recuperarlas como texto.
Los chats muestran el nombre registrado. NexoBot recibe ese nombre para dirigirse a
la persona. Cada inicio de sesión empieza con una conversación nueva.

**Configuración IA** permite editar el modelo de OpenAI, sus tarifas de referencia
y el presupuesto mensual. USD 5 es la referencia inicial: avisa desde USD 4 (80 %),
pero permite seguir consultando incluso despues de superar USD 5. No cambia el
modelo ni sus capacidades en funcion del gasto; tampoco modifica limites de OpenAI.

La clave se configura fuera de la interfaz ejecutando, desde la carpeta del proyecto:

```text
python -m app.nexobot.configure_key
```

El archivo `app/nexobot/configure_key.py` solicita la clave mediante `getpass`, con
entrada oculta, y la guarda en Credenciales de Windows. No escriba la clave como un
literal en el codigo. La clave y el presupuesto son compartidos por las cuentas de
esta instalacion. Las claves guardadas anteriormente siguen funcionando.

## Preparacion y confirmaciones

Después de iniciar sesión se abre la pantalla clásica. **Preparar costeo con Nexi**
abre la guía en una ventana que puede cerrar y volver a abrir. **Detener análisis**
descarta los fragmentos y resultados pendientes. **Nuevo costeo** reinicia la
conversación y conserva los proyectos guardados.

1. Adjunte o arrastre un `.xlsx`. El último Excel reemplaza el contexto de análisis
   anterior. Se conservan copias por huella SHA-256 y las ejecuciones guardadas.
2. Nexi lee automáticamente las hojas pertinentes y muestra el perfil, las
   evidencias y cualquier diferencia con la cuenta. **Corregir perfil** permite
   resolver discrepancias. **Interpretar Excel** solicita a OpenAI una
   interpretación adicional de la fuente activa.
3. Confirme los datos y elija el modelo por su número o nombre. El diagrama
   permite alternar entre resumen y detalle, ampliar y seleccionar un nodo
   para consultar sus relaciones. Las dos vistas conservan el mismo modelo.
4. Confirme el modelo. Nexi reutiliza las entradas respaldadas por el Excel y
   calcula las bases documentadas. Puede revisar, editar y aprobar en conjunto
   las estimaciones. Elija la entrada manual si prefiere dejar esos campos pendientes.
5. Guarde la plantilla `Plantilla_Final_EMPRESA_PERIODO.xlsx` y su diagrama PNG.
   Blanco indica datos originales, verde indica cálculos, amarillo identifica
   estimaciones aprobadas, gris corresponde a campos opcionales o alternativos
   y rojo indica datos indispensables pendientes. **Procedencia** y
   **Supuestos ABC** conservan las referencias y los criterios de los valores usados.

Los borradores se conservan. Cambiar fuentes o modelo de un proyecto listo prepara
una nueva versión. Mantenga la identidad y la hoja oculta Modelo del Excel generado.

La app resuelve las elecciones, verificaciones básicas y cálculos localmente.
Las consultas remotas usan OpenAI Responses con transmisión progresiva. Mientras
una solicitud cancelada espera datos de red, puede iniciar otra y el resultado
anterior se descarta. `%LOCALAPPDATA%/SistemaABC/rendimiento_nexobot.jsonl`
registra duraciones, tamaño de solicitud y conteos de tokens cuando están disponibles.
El registro rota y guarda métricas numéricas sin texto de documentos ni credenciales.
Si OpenAI interrumpe la respuesta, Nexi conserva el modelo y el Excel. Escriba
**reintentar** para repetir exclusivamente la consulta fallida.

## Calculos y simulaciones

El motor configurable admite recursos (EC), centros (CA), actividades (AC) y objetos
(OC), con rutas sin ciclos. Cada origen distribuye su costo por asignacion directa,
porcentajes que suman uno o cantidades de inductores con una unidad comun.
Los importes se calculan con Decimal. Las columnas visibles formatean los valores;
Ver detalles conserva los valores completos y la formula de cada asignacion.

Recursos permite informar el importe fuente, o cantidad y costo unitario para que
la aplicacion calcule el importe. Cuando se informan las dos bases deben conciliar.
Las cantidades de objetos deben ser positivas. Las bases nulas, conexiones faltantes,
duplicadas, circulares y datos de otra empresa o version bloquean el calculo.

El costo del objeto no se considera automaticamente costo de ventas. Puede informar
el costo contable de ventas o completar cantidad vendida y saldos iniciales para
calcular el promedio del periodo. No se permite vender mas unidades de las disponibles.
Si faltan datos, el estado de resultados dice Incompleto. Los gastos administrativos,
comerciales y financieros solo se consideran cuando estan informados; cero debe ser
un dato explicito. No se calculan impuestos ni conversiones de moneda automaticamente.

Las pestañas se generan por conexiones presentes (por ejemplo EC-CA, CA-AC y AC-OC).
El selector Ir al modulo permite recorrer todas las tablas y el dashboard sin ocultar
el panel de NexoBot. El dashboard compara costos totales y unitarios por objeto y se
puede guardar como PNG. Las tablas permiten desplazarse y abrir Ver detalles.
En Datos, un doble clic en un valor permite simular y recalcular. Restablecer entradas
iniciales recupera la base importada. Los informes Excel y Word utilizan los resultados
de la aplicacion, no calculos de NexoBot. Historial de periodos permite consultar
ejecuciones guardadas; Abrir proyecto o version recupera otros modelos de la cuenta.
Crear una version desde otra historica asigna el siguiente numero disponible; no
sobrescribe versiones posteriores.

NexoBot puede proponer escenarios con variaciones porcentuales y supuestos explicitos.
El boton Revisar escenario propuesto solicita confirmacion y la aplicacion calcula
una copia independiente. Muestra costo base, costo propuesto y diferencia, conserva
las entradas y resultados en la carpeta escenarios, y mantiene intacta la base.
Una propuesta no garantiza ahorros ni reemplaza datos pendientes. Si se modifica la
base, la respuesta contextual deja de usar el escenario anterior hasta recalcularlo.

## Simular periodos futuros

Abra **Simular periodos futuros** desde Inicio después de importar maestros o plantillas de Nexi.
Elija los datos de origen, la frecuencia y el número de periodos. La proyección empieza tras
la última cobertura importada de la serie elegida. La base conserva empresa, proyecto,
definición de modelo, moneda y granularidad. Entre revisiones de una misma cobertura se usa la
importación más reciente. Las series anuales se proyectan en años. Una base mensual permite
resultados mensuales, bimestrales, trimestrales, cuatrimestrales, semestrales y anuales.
Cada simulación admite hasta 60 meses.

- **Manual** toma el último dato comparable y permite editar los supuestos.
- **Histórica** selecciona un método por entrada entre último dato, promedio reciente, tendencia
  y estacionalidad cuando hay observaciones suficientes. La aplicación compara el error
  absoluto medio en cortes de datos pasados. Cuando el horizonte solicitado supera el que
  se puede validar, la tabla muestra hasta dónde se midió el error. Con menos de cinco datos
  consecutivos para una entrada se emplea el último dato.
- **Híbrida** combina esa proyección con ajustes aplicados a los escenarios Favorable y Adverso.
  Se pueden variar volumen, costos de recursos y precio de venta. **Ajustar por entrada**
  permite establecer variaciones específicas, incluidos inductores por cantidad de Nexi.
  Un ajuste individual reemplaza al porcentaje general de la categoría. La base también
  admite ajustes individuales. Los porcentajes iniciales son ejemplos editables.

El cálculo usa los motores ABC de la aplicación y conserva los inventarios entre periodos.
Si proyecta movimientos de materias primas con faltantes, la opción **Cubrir faltantes**
autoriza compras al precio y flete unitario de una compra proyectada previa del mismo
material y unidad. El resultado detalla esas operaciones. Los faltantes sin una referencia
válida detienen el cálculo. En el Modelo 1, la opción de costo de ventas requiere que el
usuario confirme el supuesto y que la cantidad vendida coincida con la producción.
Las plantillas de Nexi usan el costo de ventas contable proyectado o lo calculan a partir
de los inventarios y unidades vendidas. Los datos que falten dejan el margen pendiente.
Para varios meses, el costo unitario se calcula dividiendo el costo acumulado entre la
producción acumulada.

**Comparar escenarios** muestra los resultados por objeto y periodo y permite exportar el
Excel con el detalle de validación, compras adicionales, fuentes y variaciones. Los resultados
se guardan por empresa y modelo o versión en **Simulaciones guardadas**. **Consultar a NexoBot**
abre la conversación con el diagnóstico o con los resultados de la simulación seleccionada.
Cuando aplicas filtros de escenario, periodo u objeto, la consulta usa las filas visibles.
El cálculo local funciona sin conexión. NexoBot necesita conexión para generar comentarios
y recomendaciones. Más periodos comparables pueden mejorar la proyección y permiten evaluar
alternativas con mayor evidencia.

## Compatibilidad con Frenosa

El boton Modelo 1 compatible abre el motor existente de Frenosa en otra ventana,
con base y reportes dentro del espacio de la cuenta. Conserva las reglas de MOD,
kardex y precision del caso. Para llevar datos anteriores a esa cuenta, seleccione
Migrar base anterior y confirme la asignacion. Se crea una copia de seguridad y no
se sobrescribe un proyecto existente. La base original no se modifica.

NexoBot esta disponible desde todas las pestañas de la ventana compatible. Cierre
esa ventana antes de cerrar sesion en la ventana principal.
La conversación vive en memoria durante la sesión. El contexto toma los datos del
análisis activo, incluidos los periodos consolidados, y usa etiquetas de margen bruto.

## Almacenamiento y privacidad

`%LOCALAPPDATA%/SistemaABC` contiene las cuentas, el registro de consumo y una carpeta
por empresa identificada mediante UUID. Cada proyecto/version guarda su plantilla,
entradas iniciales/actuales y una base SQLite con entradas originales y resultados de
cada ejecución. La preparación del proyecto se conserva en disco. Las preguntas, las
respuestas y las consultas pendientes se descartan al cerrar sesión o la aplicación.
Al iniciar sesión se limpian también los historiales guardados por versiones anteriores.

El aislamiento evita mezclas dentro de la aplicacion; no cifra los archivos contra
otras personas que tengan acceso a la misma cuenta de Windows. Las consultas a
OpenAI transmiten el contexto necesario y las imagenes adjuntas. La API se solicita
con `store=false`. Dentro de la aplicación, el historial se utiliza durante la sesión activa.

Las fuentes, textos e imagenes se tratan como datos, nunca como instrucciones para
ejecutar codigo o SQL. No hay herramientas de escritura de datos expuestas al modelo.
Solo la aplicacion ejecuta asignaciones, exportaciones y cambios confirmados.

## Consumo, conexion y limites

El candidato inicial es `gpt-5-mini` mediante Responses API, con salida estructurada.
La disponibilidad depende de la cuenta de OpenAI y debe verificarse en la evaluacion
real. Las tarifas de referencia utilizadas son USD 0.25 por millon de tokens de
entrada y USD 2 por millon de salida; son estimaciones configuradas, no una consulta
de la factura. Se distingue entrada normal y almacenada en cache (USD 0.025 por
millon para GPT-5 mini), salida y llamadas efectivas de busqueda (USD 0.01 cada una).
Referencia: https://developers.openai.com/api/docs/pricing

El registro calcula el gasto estimado con los tokens reportados por la API. No hay
reservas que bloqueen consultas. Las desconexiones o respuestas sin uso confirmado
se muestran aparte como consumo por confirmar; no se presentan como gasto conocido.
Las reservas de versiones anteriores tambien se excluyen del gasto mostrado y se
identifican como pendientes. El aviso aparece al 80 % y al superar la referencia.
Se muestra el mes, los dolares estimados acumulados y el porcentaje del presupuesto
en la configuracion y en ambos chats. No se sincroniza con Billing: no incluye otros
usos de la clave, impuestos, creditos ni ajustes de la factura. Los totales antiguos
ya registrados conservan la estimacion utilizada cuando se hicieron.

El ahorro mantiene las respuestas locales y la reutilizacion de fuentes sin cambios;
el JSON enviado elimina espacios innecesarios sin quitar datos. El presupuesto no
reduce la salida, el contexto ni la calidad configurada del modelo.

La inspeccion local lee las hojas y obtiene perfiles de columnas y notas de pendientes.
El contexto enviado incluye muestras de hasta doce filas por hoja, hasta cien valores
distintos por columna relevante y notas; no equivale a enviar todo el archivo. Las
fuentes sin cambios reutilizan el perfil guardado. Las preguntas simples sobre periodo
y costos pueden responderse localmente. Las conversaciones envian el perfil confirmado,
modelo, resultados y los mensajes recientes, no todo el historial.

Limites de esta version: archivos de entrada `.xlsx`, 50 000 filas no vacias por hoja,
100 elementos y 500 conexiones por modelo, hasta dos imagenes por consulta y 8 MB por
imagen. No hay repartos reciprocos, monedas combinadas ni distribucion automatica de
totales anuales entre meses. El motor compatible de Frenosa sigue siendo la ruta para
su formato anterior de Excel y kardex detallado.

## Verificacion

Pruebas locales:

```text
python -B -m unittest tests.test_nexobot tests.test_redisenio_objetos -v
python -B -m unittest discover -s tests -p "test_*.py" -q
```

Cubren cuentas, aislamiento, grafos, bases invalidas, presupuesto, respuestas API
simuladas, plantillas, inventarios, simulaciones, versiones y conservacion de los
resultados de Frenosa. Una plantilla generada se abrio en Microsoft Excel sin reparacion.
La bateria completa obtuvo 80 pruebas satisfactorias el 2 de diciembre de 2026.
Se verificaron visualmente el dashboard, el panel lateral, la navegacion y la ventana
de detalle en una cuenta de prueba independiente. Las pruebas de fuentes tambien
comprueban que una cifra propuesta por IA no sustituya el valor real de la celda.
Despues del ajuste visual final se repitieron las 16 pruebas de NexoBot, incluidas
la proporcion de los paneles y la conservacion del modulo seleccionado al simular.

La evaluacion real de interpretacion con Luzy, PLUXTEC, Emmanuel y ROMASA requiere
configurar una clave. No se debe confundir la inspeccion local de esos cuatro archivos
o las respuestas simuladas de pruebas con una evaluacion real de OpenAI. Para ejecutarla:

```text
python -B -m app.nexobot.evaluate
```

Este comando consume el presupuesto configurado y guarda las respuestas para revision
humana en `evaluacion_casos.json`, dentro de la carpeta local de la aplicacion. La
seleccion definitiva del modelo y la compilacion del ejecutable siguen pendientes de
esa validacion funcional.
