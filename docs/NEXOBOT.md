# NexoBot: uso y arquitectura

## Iniciar

Instale las dependencias de `requirements.txt` y ejecute `python -m app.main`.
La nueva dependencia `tkinterdnd2` permite arrastrar archivos. Si no esta instalada,
el boton Adjuntar Excel sigue disponible.

Registre nombre de usuario, contraseña de al menos ocho caracteres, empresa y tipo.
Cada cuenta representa una empresa. Las contraseñas se guardan con scrypt y sal
aleatoria; la aplicacion no puede recuperarlas como texto.
Los chats muestran el nombre registrado en lugar de Usuario, tambien al recuperar
conversaciones anteriores. NexoBot recibe ese nombre para dirigirse a la persona.

**Configuracion IA** contiene solo el presupuesto mensual editable y el consumo
estimado de la instalacion. USD 5 es la referencia inicial: avisa desde USD 4 (80 %),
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

1. Adjunte o arrastre fuentes `.xlsx`. Se conservan copias por huella SHA-256.
   Un archivo corregido con el mismo nombre reemplaza la fuente activa anterior.
2. NexoBot analiza los resumenes locales y presenta un perfil propuesto con fuentes,
   periodos, objetos, moneda, sistema actual y pendientes. Revise y confirme.
3. Elija Modelo 1 o describa el modelo por chat; puede adjuntar PNG, JPEG o WebP.
   Las conexiones y nombres se muestran en un diagrama desplazable.
4. Confirme el modelo. Al guardar la plantilla se guarda tambien su diagrama PNG.
   Si NexoBot propone vinculos con celdas, la aplicacion lee sus valores del archivo
   local y muestra su procedencia para una confirmacion adicional. No utiliza cifras
   generadas por el modelo. La hoja Procedencia conserva archivo, hoja, celda y huella.
   Los vinculos ambiguos, duplicados o que apuntan a texto/formulas se rechazan.
5. Complete las celdas amarillas con datos reales. Pulse Continuar e importe la
   plantilla para validarla y ejecutar el calculo local.

Los borradores se conservan. Un inicio de sesion vuelve a preparacion hasta guardar
la plantilla; despues abre la pantalla de trabajo. Cambiar fuentes o modelo de un
proyecto listo crea una nueva version. No cambie manualmente la identidad ni la hoja
oculta Modelo del Excel.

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

## Compatibilidad con Frenosa

El boton Modelo 1 compatible abre el motor existente de Frenosa en otra ventana,
con base y reportes dentro del espacio de la cuenta. Conserva las reglas de MOD,
kardex y precision del caso. Para llevar datos anteriores a esa cuenta, seleccione
Migrar base anterior y confirme la asignacion. Se crea una copia de seguridad y no
se sobrescribe un proyecto existente. La base original no se modifica.

NexoBot esta disponible desde todas las pestañas de la ventana compatible. Cierre
esa ventana antes de cerrar sesion en la ventana principal.
La conversacion compatible se conserva junto a su base. El contexto toma los datos
del analisis activo, incluidos los periodos consolidados, y usa etiquetas de margen bruto.

## Almacenamiento y privacidad

`%LOCALAPPDATA%/SistemaABC` contiene las cuentas, el registro de consumo y una carpeta
por empresa identificada mediante UUID. Cada proyecto/version guarda su plantilla,
entradas iniciales/actuales y una base SQLite con entradas originales y resultados de
cada ejecucion. Los borradores y conversaciones se guardan localmente.

El aislamiento evita mezclas dentro de la aplicacion; no cifra los archivos contra
otras personas que tengan acceso a la misma cuenta de Windows. Las consultas a
OpenAI transmiten el contexto necesario y las imagenes adjuntas. La API se solicita
con `store=false`; el historial utilizado por la aplicacion es local.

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
