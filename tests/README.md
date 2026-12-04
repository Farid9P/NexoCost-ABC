# Pruebas funcionales

Recuperacion de funciones clasicas en Nexi y contexto de NexoBot:

```text
python -B -m unittest tests.test_nexi_recovered tests.test_nexi_classic tests.test_redisenio_objetos tests.test_correcciones_costeo tests.test_integridad_entradas -v
```

Comprueba edicion, recalculo, copia de entradas, restauracion, aislamiento, matrices,
detalles, propuesta editable, informe reproducible y contexto de consultas con cambios.

Las pruebas ejecutables viven en `app/tests_runner.py`.

Comando:

```bash
python -m app.tests_runner
```

Regresiones de kardex, CSD, detalles de simulacion, periodos, etiquetas de OT y pruebas aisladas:

```bash
python -B -m unittest discover -s tests -p 'test_*.py' -v
```


Pruebas del Agente IA de Finanzas y Contabilidad (interpretación, solo lectura, kardex y propuestas):

```bash
python -m unittest tests.test_agente_ia -v
```

La seleccion de modelos debe ofrecer unicamente MODELO_1. Las pruebas funcionales comprueban su disponibilidad. Las regresiones de interfaz cubren navegacion, detalles, edicion, recalculo y restablecimiento; la integridad de entradas verifica precios numericos, matrices y exportaciones. La comparacion de los doce meses usa tests/fixtures/referencia_2010.json.

## NexoBot

`python -B -m unittest tests.test_nexobot -v` verifica cuentas aisladas, motor configurable, plantillas, inventarios, presupuestos, respuestas de API simuladas y simulaciones desde la interfaz. La evaluacion real de los cuatro casos requiere una clave configurada y se ejecuta con `python -B -m app.nexobot.evaluate`. Ver `docs/NEXOBOT.md`.

Tambien verifica procedencia de celdas, bloqueo de fuentes alternativas, historial
aislado, versiones sin sobrescritura, escenarios independientes, contexto consolidado
del motor compatible y navegacion de la interfaz. El 2 de diciembre de 2026 pasaron
80 pruebas de la bateria completa y, despues del ajuste visual, las 16 de NexoBot.
