# Pruebas de NexoCost

Ejecuta los comandos desde la raíz del proyecto, con las dependencias de [requirements.txt](../requirements.txt) instaladas.

## Suite local

```powershell
python -B -m unittest discover -s tests -p "test_*.py" -v
```

La revisión previa a la publicación de v3 completó **124 pruebas**. La suite usa archivos y bases temporales. Incluye la referencia de los doce meses de Frenosa en [referencia_2010.json](fixtures/referencia_2010.json).

## Flujos que conviene verificar por separado

| Flujo | Qué cubre |
| --- | --- |
| Periodos futuros | Frecuencias, escenarios, costo unitario ponderado, kardex de un mes más corto, saldos decimales e inventario de productos terminados. |
| Interfaz y sesión | Cierre y reapertura, recuperación desde el historial, navegación, edición, recálculo y carpeta de reportes. |
| Modelos e importación | Aislamiento de cuentas, maestros y plantillas Nexi, inductores, valores pendientes, precisión y trazabilidad. |
| Exportaciones | Excel y Word, conciliación del kardex, margen bruto y resultados por periodo. |
| NexoBot y dictado | Contexto del periodo activo y de la simulación, filtros, transcripción editable y respuestas simuladas de la API. |

```powershell
python -B -m unittest discover -s tests -p "test_future_periods.py" -v
python -B -m unittest discover -s tests -p "test_regresiones_interfaz.py" -v
python -B -m unittest discover -s tests -p "test_nexobot_dictation.py" -v
```

## Prueba de un Excel maestro

```powershell
python -B -m app.tests_runner --excel data/frenosa_datos_entrada_abc.xlsx
```

Este comando genera un informe de pruebas en una carpeta con fecha. Desde la aplicación, **Ejecutar informe de pruebas** permite elegir el destino. El motor usa una base temporal por archivo de entrada.

## Evaluación con conexión a OpenAI

Las pruebas locales simulan las respuestas de la API. Para evaluar la interpretación de las fuentes de Luzy, PLUXTEC, Emmanuel y ROMASA con OpenAI, se necesita una clave configurada. Consulta las [instrucciones de evaluación](../docs/NEXOBOT.md#verificacion).
