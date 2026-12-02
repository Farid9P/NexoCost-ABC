# Pruebas funcionales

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
