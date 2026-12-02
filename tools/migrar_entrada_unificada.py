"""Migracion reversible del formato de entrada; preserva caches de formulas de Excel con XML."""
from pathlib import Path
import sys,shutil,zipfile,xml.etree.ElementTree as ET
sys.path.insert(0,str(Path(__file__).resolve().parent.parent))
import openpyxl
from openpyxl.styles import Font,PatternFill,Alignment
from app.input_layout import registros,poner,costos_unificados,CI_COLUMNAS


def migrar(path):
    wb=openpyxl.load_workbook(path)
    if 'Costos_Indirectos' in wb.sheetnames:
        wb.close(); return
    valores=openpyxl.load_workbook(path,data_only=True)
    caches={(s.title,c.coordinate):valores[s.title][c.coordinate].value for s in wb for row in s for c in row if c.data_type=='f'}
    ventas_originales=registros(valores,'Ventas')
    valores.close()
    respaldo=Path('tmp/redesign/originales')/path.name
    respaldo.parent.mkdir(parents=True,exist_ok=True)
    if not respaldo.exists(): shutil.copy2(path,respaldo)
    objs=registros(wb,'Objetos_Costo'); ots={f['objeto_costo_id']:f for f in registros(wb,'Ordenes_Trabajo')}
    etiquetas={}
    for o in objs:
        t=ots[o['objeto_costo_id']]
        p=o['codigo_producto']
        nombre=('FORRO FEF 00014P SW50' if 'SW50' in p else 'FORRO FEF 00014P FRE-9000' if '9000' in p else 'FORRO FEF 00011P FRE9002')
        etiquetas[t['codigo_ot']]=nombre
        o.update(tipo_objeto='Producto terminado',descripcion_producto=nombre,cantidad_producida=t['cantidad_producida'],unidad=t['unidad'])
    poner(wb,'Objetos_Costo',list(objs[0]),objs); del wb['Ordenes_Trabajo']
    ci=costos_unificados(wb); poner(wb,'Costos_Indirectos',CI_COLUMNAS,ci)
    ind=[]
    for f in registros(wb,'EC_AC_Inductores'):
        ind.append(dict(f,inductor=f['inductor_recurso'],origen='Caso publicado'))
    for f in registros(wb,'Soporte_CC_ING_Inductores'):
        ind.append(dict(f,elemento_costo_id='CONTROL_CALIDAD' if 'calidad' in f['proceso_soporte'].lower() else 'INGENIERIA',
                        inductor='Participacion de servicio por actividad',porcentaje_inductor=f['porcentaje_distribucion'],
                        origen='Nombre explicativo propuesto; porcentajes publicados'))
    for f in registros(wb,'Soporte_Mantenimiento(CI)'):
        ind.append(dict(f,elemento_costo_id=f['soporte_item_id'],actividad_id=f['actividad_id_destino'],
                        inductor='Equipo atendido: asignacion directa',porcentaje_inductor=1.,origen='Relacion equipo-actividad del caso'))
    poner(wb,'Inductores_CI_AC',['elemento_costo_id','actividad_id','inductor','porcentaje_inductor','origen','fuente','observacion'],ind)
    pesos=[]
    for ruta,hoja in [('Produccion','AC_OT_Pesos_Produccion'),('Soporte','AC_OT_Pesos_Soporte')]:
        for f in registros(wb,hoja):
            f.pop('ot_id',None); pesos.append(dict(f,ruta=ruta))
        del wb[hoja]
    poner(wb,'AC_OC_Pesos',list(pesos[0]),pesos)
    for hoja in ('Ventas','Servicios_Directos'):
        datos=registros(wb,hoja)
        for i,f in enumerate(datos):
            if hoja=='Ventas':
                original=ventas_originales[i]
                precio=original.get('valor_venta_unitario_soles')
                if precio is None and original.get('cantidad_vendida'):
                    precio=original['ventas_netas_soles']/original['cantidad_vendida']
                f['valor_venta_unitario_soles']=precio
            f['objeto_costo_id']=f.get('objeto_costo_id') or f.get('ot_id'); f.pop('ot_id',None)
        if datos: poner(wb,hoja,list(datos[0]),datos)
    ws=wb['Compras']; cols=[c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2):
        c=row[cols.index('destino')]
        if c.value in etiquetas: c.value=etiquetas[c.value]
    for nombre in ['costo_otros_recursos(CI)','Soporte_Mantenimiento(CI)','Soporte_Control_Calidad(CI)',
                   'Soporte_Ingenieria(CI)','EC_AC_Inductores','Soporte_CC_ING_Inductores','Inductores']:
        if nombre in wb.sheetnames: del wb[nombre]
    from app.input_documentation import actualizar_documentacion
    actualizar_documentacion(wb)
    for s in wb:
        s.freeze_panes='B2'; s.auto_filter.ref=s.dimensions
        for c in s[1]:
            c.font=Font(name='Calibri',bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='0F766E')
            c.alignment=Alignment(wrap_text=True)
        s.row_dimensions[1].height=32
        for col in s.columns:
            s.column_dimensions[col[0].column_letter].width=min(48,max(16,len(str(col[0].value or ''))+2))
        for row in s:
            for c in row:
                if isinstance(c.value,str) and c.data_type!='f':
                    c.value=c.value.replace('Modelo ABC por Ordenes de Trabajo','Modelo ABC por Objetos de Costo')
    wb.save(path)
    hojas=[s.title for s in wb]; wb.close()
    # openpyxl no conserva los valores cacheados; restaurarlos evita cambiar las entradas numericas.
    ns={'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with zipfile.ZipFile(path) as z: archivos={n:z.read(n) for n in z.namelist()}
    for i,hoja in enumerate(hojas,1):
        nombre=f'xl/worksheets/sheet{i}.xml'; root=ET.fromstring(archivos[nombre])
        for c in root.findall('.//x:c',ns):
            if c.find('x:f',ns) is not None and (hoja,c.get('r')) in caches:
                v=c.find('x:v',ns)
                if v is None:v=ET.SubElement(c,'{'+ns['x']+'}v')
                value=caches[hoja,c.get('r')]; v.text='' if value is None else str(value)
        archivos[nombre]=ET.tostring(root,encoding='utf-8',xml_declaration=True)
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as z:
        for n,b in archivos.items():z.writestr(n,b)


if __name__=='__main__':
    for p in [Path('data/frenosa_datos_entrada_abc.xlsx'),*sorted(Path('data/simulacion_2010').glob('frenosa_datos_entrada_abc_2010_*.xlsx'))]:
        migrar(p); print(p)
