# Simulación 2010 (enero a diciembre)

Doce Excel maestros con la misma estructura que `data/frenosa_datos_entrada_abc.xlsx` (julio 2010), uno por mes:
`frenosa_datos_entrada_abc_2010_01.xlsx` … `frenosa_datos_entrada_abc_2010_12.xlsx`.

- **Julio** conserva los datos reales del caso (mismos resultados que el Excel maestro); solo cambian los códigos del periodo y de las OT.
- **Los demás meses son datos ficticios**: producción por objeto de costo, costo del material, operarios, horas, otros recursos, mantenimiento,
  pruebas de calidad, planos, pesos AC-OC (según la mezcla del mes), cantidades y precios de venta. Cada archivo explica su
  escenario en la hoja README y en la hoja Periodo.
- **Rentabilidad bruta calculada por el sistema**: enero −5.95 %, febrero −14.01 %, marzo 13.00 %, abril 21.97 %,
  mayo 24.96 %, junio 30.00 %, julio 27.96 % (caso real), agosto 32.00 %, setiembre 36.00 %, octubre 31.01 %,
  noviembre −5.04 %, diciembre 16.06 %. Año: 22.64 %.
- **Kardex de la hoja Compras** (materiales directos SW-50, FRE-9000 y FRE-9002, almacén de materias primas): continuo durante el año (el saldo final de cada mes es el saldo inicial del siguiente); sus salidas a cada objeto de costo son el costo de material directo (CMD).
- `Resumen_simulacion_2010.xlsx`: resultados de los 12 meses, rentabilidad por objeto de costo y saldos del kardex.

Uso: en la aplicación, *Seleccionar* → elegir uno o varios meses (Ctrl/Shift + clic) → *Validar estructura* → *Importar a SQLite*
→ elegir el tipo de análisis (mensual, bimestral, trimestral, cuatrimestral, semestral, anual) y el periodo → *Ejecutar cálculo*.

Para probar la planificación de NexoCost, importa los doce meses y abre
**Simular periodos futuros**. Elige **Híbrida**, **Bimestral** y **2 periodos**.
La proyección cubrirá enero a abril de 2011. Activa **Cubrir faltantes de materia
prima** para probar los supuestos iniciales y revisa las compras adicionales en
**Ver supuestos y validación**. Consulta la [guía de proyección](../../docs/NEXOBOT.md#simular-periodos-futuros).

Regenerar: `python tools/simular_periodos_2010.py --indices tools/indices_precio_2010.json` y `python tools/resumen_simulacion_2010.py`.

Ya no hay hoja `Materiales_Directos`: el CMD de cada objeto de costo sale de las salidas del kardex (hoja `Compras`). Los objetivos de CMD usados para generar el kardex están en `tools/cmd_objetivo_2010.json` (diferencia < S/ 0.000001).

Estos archivos se usan con el Modelo 1 compatible. Las hojas de entrada incluyen
Objetos_Costo, Costos_Indirectos, Inductores_CI_AC y AC_OC_Pesos. La aplicación
realiza los cálculos y conserva la precisión de los valores originales. El kardex
permite editar entradas para simular y filtrar cualquiera de los tres materiales.

El archivo de julio fue corregido para abrir normalmente en Microsoft Excel; se verificaron las 16 hojas y la igualdad de todos los valores. Los cambios de formato no alteran los calculos.
