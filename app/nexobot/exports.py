"""Reportes de proyectos configurables; únicamente resultados del motor."""
import openpyxl
from openpyxl.styles import Font,PatternFill
from docx import Document

from .aggregate import present_objects


def export_excel(path,result):
    wb=openpyxl.Workbook();wb.remove(wb.active)
    meta=wb.create_sheet('Contexto');meta.append(['Periodo','Moneda']);meta.append([result.get('periodo'),result.get('moneda')])
    for name in ('asignaciones','objetos','estado_resultados','gastos','resumen'):
        rows=present_objects(result) if name=='objetos' else result.get(name,[])
        if not rows:continue
        ws=wb.create_sheet(name[:31]);ws.append(list(rows[0]))
        for row in rows:
            values=[]
            for value in row.values():
                try:values.append(float(value))
                except (ValueError,TypeError):values.append(value)
            ws.append(values)
        for c in ws[1]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='0F766E')
        for col in ws.columns:ws.column_dimensions[col[0].column_letter].width=30
        ws.freeze_panes='A2'
    for ws in wb:
        for row in ws:
            for c in row:
                if c.data_type=='f':c.data_type='s'
    wb.save(path);wb.close()


def export_word(path,result,company):
    doc=Document();doc.add_heading('Informe de costeo ABC',0);doc.add_paragraph(company)
    doc.add_paragraph(f'Periodo: {result["periodo"]} · Moneda: {result["moneda"]}')
    for name in ('objetos','estado_resultados','gastos','resumen'):
        rows=present_objects(result) if name=='objetos' else result.get(name,[])
        if not rows:continue
        doc.add_heading(name.replace('_',' ').title(),1)
        table=doc.add_table(rows=1,cols=len(rows[0]));table.style='Light Shading Accent 1'
        for cell,key in zip(table.rows[0].cells,rows[0]):cell.text=key
        for row in rows:
            for cell,value in zip(table.add_row().cells,row.values()):cell.text=str(value)
    doc.add_paragraph('Los importes se calcularon en la aplicación. Los campos incompletos requieren datos contables adicionales.')
    doc.save(path)
