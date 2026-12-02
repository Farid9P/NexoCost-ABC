"""Documentacion del formato unificado, compartida por los generadores de entradas."""

LECTURA = {
    'Objetivo':'Datos de entrada para un sistema generico de costeo ABC. Frenosa es el caso de estudio de este archivo.',
    'Modelo aplicado':'Modelo ABC por Objetos de Costo.',
    'Regla central':'Material directo al objeto de costo; personal directo y costos indirectos a actividades; actividades al objeto de costo. Produccion y soporte conservan sus distintos pesos.',
    'Objeto de costo':'Producto terminado. Una sola hoja Objetos_Costo contiene tipo, descripcion, cantidad producida y unidad de cada producto.',
    'Importante':'La aplicacion calcula el kardex, MOD, costos de soporte, asignaciones EC-AC y AC-OC, costos unitarios y margen bruto. Este archivo no contiene esos resultados.',
}

DICCIONARIO = [
    ['README','Documentacion','Instrucciones de uso del archivo.',None],
    ['Empresa','Entrada','Empresa estudiada y moneda.',None],
    ['Periodo','Entrada','Periodo exacto, fechas y fuente.',None],
    ['Modelos_Costeo','Entrada','Modelo de costeo seleccionado.',None],
    ['Objetos_Costo','Entrada','Maestro unico: tipo de objeto, producto, cantidad producida y unidad.','El costo total y unitario los calcula la aplicacion.'],
    ['Personal_directos','Entrada','Tiempos, tolerancias, horas, operarios y salarios.','La aplicacion calcula la MOD por actividad.'],
    ['Servicios_Directos','Entrada opcional','Cantidad y precio de servicios atribuibles al objeto.','La aplicacion calcula el CSD. Si no existen servicios, CSD = 0.'],
    ['Costos_Indirectos','Entrada','Recursos separados: personal indirecto, servicios, operacionales, no operacionales, instalaciones, equipos de mantenimiento, pruebas y planos. Cantidad y costo unitario aplican a pruebas y planos; el importe de esos registros es referencial.','La aplicacion calcula cantidad por costo unitario para pruebas y planos, y asigna todos los costos a actividades.'],
    ['Actividades','Entrada','Actividades y tiempos normales.','La aplicacion calcula costos por actividad.'],
    ['Inductores_CI_AC','Entrada','Participaciones de recursos, control de calidad e ingenieria; mantenimiento por equipo y actividad destino. Los nombres explicativos propuestos estan identificados.','La aplicacion calcula los importes asignados. Mantenimiento directo usa 100% en la actividad destino.'],
    ['AC_OC_Pesos','Entrada','Pesos de cada actividad y objeto. La columna ruta distingue Produccion y Soporte.','La aplicacion calcula la asignacion AC-OC.'],
    ['Ventas','Entrada','Cantidad vendida, precio unitario y ventas netas del objeto. Si falta el unitario y existen cantidad y total, la aplicacion lo completa.','La aplicacion calcula el margen bruto como ventas menos costo total de fabricacion, incluido soporte.'],
    ['Compras','Entrada (fuente del CMD)','Movimientos por material: saldo inicial, compras, devoluciones y consumos con destino al objeto.','La aplicacion calcula el promedio ponderado, salidas valorizadas, saldos y CMD.'],
    ['Reglas_Calculo','Documentacion','Reglas ejecutadas por la aplicacion.',None],
    ['Fuentes','Trazabilidad','Documentos y cuadros fuente.',None],
    ['Diccionario','Documentacion','Descripcion de las hojas que existen en este archivo.',None],
]


def actualizar_documentacion(wb):
    from .input_layout import poner
    if 'README' in wb.sheetnames:
        for row in wb['README'].iter_rows(min_row=2):
            if row[0].value in LECTURA:
                row[1].value=LECTURA[row[0].value]
    poner(wb,'Diccionario',['hoja','tipo','descripcion','calculos_no_incluidos'],
          [dict(zip(['hoja','tipo','descripcion','calculos_no_incluidos'],r)) for r in DICCIONARIO])
