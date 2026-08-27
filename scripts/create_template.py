#!/usr/bin/env python3
"""
Script para crear una plantilla DOCX de ejemplo con placeholders
"""

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_sample_template():
    # Crear documento
    doc = Document()
    
    # Título
    title = doc.add_heading('{{titulo}}', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Información del documento
    doc.add_paragraph('')
    
    p = doc.add_paragraph()
    runner = p.add_run('Autor: {{autor}}\n')
    runner.bold = True
    runner = p.add_run('Fecha: {{fecha}}\n')
    runner.bold = True
    runner = p.add_run('Departamento: {{departamento}}\n')
    runner.bold = True
    
    doc.add_paragraph('')
    
    # Sección de introducción
    doc.add_heading('Introducción', level=1)
    doc.add_paragraph(
        'Este es un documento generado automáticamente usando una plantilla '
        'con placeholders. Los textos entre {{llaves dobles}} serán reemplazados '
        'con valores personalizados.'
    )
    
    # Tabla de ejemplo
    doc.add_heading('Detalles del Proyecto', level=1)
    table = doc.add_table(rows=4, cols=2)
    table.style = 'Table Grid'
    
    # Llenar tabla con placeholders
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Campo'
    hdr_cells[1].text = 'Valor'
    
    row1 = table.rows[1].cells
    row1[0].text = 'Proyecto'
    row1[1].text = '{{nombre_proyecto}}'
    
    row2 = table.rows[2].cells
    row2[0].text = 'Cliente'
    row2[1].text = '{{nombre_cliente}}'
    
    row3 = table.rows[3].cells
    row3[0].text = 'Versión'
    row3[1].text = '{{version}}'
    
    doc.add_paragraph('')
    
    # Contenido principal
    doc.add_heading('Contenido Principal', level=1)
    doc.add_paragraph(
        'Este párrafo contiene el contenido principal del documento. '
        'Puedes agregar tanto texto como necesites.'
    )
    
    # Lista con viñetas
    doc.add_heading('Características', level=2)
    items = [
        'Conversión automática de Markdown a Word',
        'Soporte para plantillas personalizadas',
        'Reemplazo inteligente de placeholders',
        'Mantenimiento de formato y estilos'
    ]
    
    for item in items:
        doc.add_paragraph(item, style='List Bullet')
    
    # Conclusión
    doc.add_heading('Conclusión', level=1)
    doc.add_paragraph(
        'Este documento demuestra las capacidades del sistema de conversión '
        'Markdown a Word con soporte para plantillas.'
    )
    
    # Pie de página
    doc.add_paragraph('')
    doc.add_paragraph('---')
    footer = doc.add_paragraph('*Documento generado por Markdown to Word Converter*')
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Guardar documento
    doc.save('/workspace/templates/plantilla_ejemplo.docx')
    print('✅ Plantilla creada exitosamente: /workspace/templates/plantilla_ejemplo.docx')
    print('\nPlaceholders incluidos:')
    print('  - titulo')
    print('  - autor')
    print('  - fecha')
    print('  - departamento')
    print('  - nombre_proyecto')
    print('  - nombre_cliente')
    print('  - version')

if __name__ == '__main__':
    create_sample_template()
