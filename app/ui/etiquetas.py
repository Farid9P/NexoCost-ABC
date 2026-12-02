"""Nombres legibles sin sustituir fragmentos dentro de otras palabras."""
NOMBRES = {
    'codigo_ot':'Objeto de costo', 'descripcion_producto':'Producto / objeto de costo',
    'tipo_objeto':'Tipo de objeto', 'nombre_actividad':'Actividad',
    'costo_pd_ac':'MOD de la actividad S/', 'costo_otros_recursos_ac':'Otros recursos de la actividad S/',
    'costo_conversion_ac':'Conversion de la actividad S/', 'costo_soporte_ac':'Soporte de la actividad S/',
    'costo_total_ac':'Total de la actividad S/', 'peso_ac_ot':'Participacion AC-OC (1 = 100%)',
    'valor_venta_unitario_soles':'Precio de venta unitario S/', 'ventas_netas_soles':'Ventas netas S/',
    'cantidad_producida':'Cantidad producida', 'cantidad_vendida':'Cantidad vendida',
    'precio_unitario_con_igv':'Precio de compra con IGV S/', 'flete_soles':'Flete S/',
    'margen_bruto':'Margen bruto S/', 'margen_bruto_pct':'Margen bruto (1 = 100%)',
    'costo_total_ot':'Costo total S/', 'costo_unitario_ot':'Costo unitario S/',
}


def etiqueta_campo(campo):
    if campo in NOMBRES:
        return NOMBRES[campo]
    siglas={'ot':'OC','ac':'AC','oc':'OC','pd':'MOD','mod':'MOD','cmd':'CMD','csd':'CSD','cif':'CIF','igv':'IGV','pct':'%'}
    texto=' '.join(siglas.get(p,p) for p in campo.split('_'))
    return texto[:1].upper()+texto[1:]
