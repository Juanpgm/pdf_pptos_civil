import pdfplumber
import pandas as pd
import re
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

class APUExtractor:
    def __init__(self, context_folder="context"):
        self.context_folder = context_folder
        self.pdf_files = [
            "APUS_CONSTRUCCIÓN GUADUAS.pdf",
            "APUS_URBANISMO GUADUAS.pdf", 
            "APUS_VIAS GUADUAS.pdf"
        ]
        self.all_apus = []
        
    def extract_apu_from_text(self, text, page_num):
        """Extrae un APU del texto de una página"""
        apu_data = {}
        
        # Buscar el ITEM
        item_match = re.search(r'ITEM:\s*(\d+\.\d+)\.\s*([^\\n]+)', text)
        if not item_match:
            return None
            
        apu_data['item_number'] = item_match.group(1)
        apu_data['item_description'] = item_match.group(2).strip()
        apu_data['page'] = page_num
        
        # Buscar la unidad
        unit_match = re.search(r'UNIDAD:\s*([A-Z]+)', text)
        apu_data['unit'] = unit_match.group(1) if unit_match else ""
        
        # Buscar el total costo directo
        total_match = re.search(r'Total Costo Directo\s*\$\s*([\d.,]+)', text)
        apu_data['total_cost'] = total_match.group(1) if total_match else "0"
        
        # Extraer secciones
        sections = {
            'I. EQUIPO': [],
            'II. MATERIALES EN OBRA': [],
            'III. TRANSPORTES': [],
            'IV. MANO DE OBRA': []
        }
        
        # Dividir el texto en secciones
        section_pattern = r'(I\. EQUIPO|II\. MATERIALES EN OBRA|III\. TRANSPORTES|IV\. MANO DE OBRA)'
        parts = re.split(section_pattern, text)
        
        current_section = None
        for i, part in enumerate(parts):
            if part in sections:
                current_section = part
            elif current_section and part.strip():
                sections[current_section] = self.parse_section(part, current_section)
                
        apu_data['sections'] = sections
        
        # Extraer subtotales
        subtotals = {}
        for section_name in sections:
            subtotal_pattern = rf'{section_name}.*?Sub-Total\s*\$\s*([\d.,]+)'
            subtotal_match = re.search(subtotal_pattern, text, re.DOTALL)
            subtotals[section_name] = subtotal_match.group(1) if subtotal_match else "0,00"
        
        apu_data['subtotals'] = subtotals
        
        return apu_data
    
    def parse_section(self, section_text, section_name):
        """Parsea una sección específica del APU"""
        items = []
        
        if section_name == 'I. EQUIPO':
            # Patrón para equipo: Descripción Unidad Tarifa Rendimiento Valor-Unit.
            lines = section_text.strip().split('\n')
            for line in lines:
                if line.strip() and not line.startswith('Descripción') and not line.startswith('Sub-Total'):
                    # Intentar parsear línea de equipo
                    parts = line.strip().split()
                    if len(parts) >= 4:
                        desc_parts = []
                        numeric_parts = []
                        for part in parts:
                            if re.match(r'^[\d.,]+$', part):
                                numeric_parts.append(part)
                            else:
                                desc_parts.append(part)
                        
                        if len(numeric_parts) >= 3:
                            items.append({
                                'descripcion': ' '.join(desc_parts[:-1]) if len(desc_parts) > 1 else ' '.join(desc_parts),
                                'unidad': desc_parts[-1] if len(desc_parts) > 1 else '',
                                'precio_unit': numeric_parts[0] if len(numeric_parts) > 0 else '',
                                'cantidad': numeric_parts[1] if len(numeric_parts) > 1 else '',
                                'valor_unit': numeric_parts[2] if len(numeric_parts) > 2 else ''
                            })
                            
        elif section_name == 'II. MATERIALES EN OBRA':
            # Patrón para materiales: Descripción Unidad Precio-Unit. Cantidad Valor-Unit.
            lines = section_text.strip().split('\n')
            for line in lines:
                if line.strip() and not line.startswith('Descripción') and not line.startswith('Sub-Total'):
                    # Usar regex más específico para materiales
                    material_match = re.match(r'^(.+?)\s+([A-Z]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)', line.strip())
                    if material_match:
                        items.append({
                            'descripcion': material_match.group(1).strip(),
                            'unidad': material_match.group(2),
                            'precio_unit': material_match.group(3),
                            'cantidad': material_match.group(4),
                            'valor_unit': material_match.group(5)
                        })
                        
        elif section_name == 'III. TRANSPORTES':
            # Patrón para transportes: Material Vol-peso ó Cant. Distancia M3-Km Tarifa Valor-Unit.
            lines = section_text.strip().split('\n')
            for line in lines:
                if line.strip() and not line.startswith('Material') and not line.startswith('Sub-Total'):
                    # Parsear líneas de transporte si existen
                    parts = line.strip().split()
                    if len(parts) >= 5:
                        items.append({
                            'descripcion': ' '.join(parts[:-4]),
                            'unidad': '',
                            'precio_unit': parts[-2] if len(parts) > 1 else '',
                            'cantidad': parts[-3] if len(parts) > 2 else '',
                            'valor_unit': parts[-1] if len(parts) > 0 else ''
                        })
                        
        elif section_name == 'IV. MANO DE OBRA':
            # Patrón para mano de obra: Trabajador Jornal Prestaciones Jornal Total Rendimiento Valor-Unit.
            lines = section_text.strip().split('\n')
            for line in lines:
                if line.strip() and not line.startswith('Trabajador') and not line.startswith('Sub-Total'):
                    # Usar regex para mano de obra
                    labor_match = re.match(r'^(.+?)\s+([\d.,]+)\s+([\d.,]+%)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)', line.strip())
                    if labor_match:
                        items.append({
                            'descripcion': labor_match.group(1).strip(),
                            'unidad': '',
                            'precio_unit': labor_match.group(4),  # Jornal Total
                            'cantidad': labor_match.group(5),     # Rendimiento
                            'valor_unit': labor_match.group(6)    # Valor-Unit
                        })
        
        return items
    
    def extract_from_pdf(self, pdf_path):
        """Extrae todos los APU de un archivo PDF"""
        print(f"Procesando: {pdf_path}")
        apus = []
        
        with pdfplumber.open(pdf_path) as pdf:
            total_pages = len(pdf.pages)
            print(f"Total de páginas: {total_pages}")
            
            for page_num in range(total_pages):
                try:
                    page = pdf.pages[page_num]
                    text = page.extract_text()
                    
                    if text and 'ITEM:' in text:
                        apu = self.extract_apu_from_text(text, page_num + 1)
                        if apu:
                            apu['pdf_source'] = os.path.basename(pdf_path)
                            apus.append(apu)
                            print(f"  Extraído APU {apu['item_number']}: {apu['item_description'][:50]}...")
                            
                    # Mostrar progreso cada 50 páginas
                    if (page_num + 1) % 50 == 0:
                        print(f"  Procesadas {page_num + 1}/{total_pages} páginas")
                        
                except Exception as e:
                    print(f"  Error en página {page_num + 1}: {str(e)}")
                    continue
                    
        print(f"Extraídos {len(apus)} APUs de {pdf_path}")
        return apus
    
    def extract_all_apus(self):
        """Extrae APUs de todos los archivos PDF"""
        print("Iniciando extracción de APUs...")
        
        for pdf_file in self.pdf_files:
            pdf_path = os.path.join(self.context_folder, pdf_file)
            if os.path.exists(pdf_path):
                apus = self.extract_from_pdf(pdf_path)
                self.all_apus.extend(apus)
            else:
                print(f"Archivo no encontrado: {pdf_path}")
        
        print(f"\nTotal de APUs extraídos: {len(self.all_apus)}")
        return self.all_apus
    
    def create_excel_output(self, output_file="APUs_Extraidos.xlsx"):
        """Crea un archivo Excel con todos los APUs extraídos"""
        if not self.all_apus:
            print("No hay APUs para exportar")
            return
            
        print("Creando archivo Excel...")
        
        # Crear workbook
        wb = Workbook()
        
        # Eliminar hoja por defecto
        wb.remove(wb.active)
        
        # Agrupar APUs por fuente PDF
        apus_by_source = {}
        for apu in self.all_apus:
            source = apu['pdf_source']
            if source not in apus_by_source:
                apus_by_source[source] = []
            apus_by_source[source].append(apu)
        
        # Crear una hoja por cada PDF fuente
        for source, apus in apus_by_source.items():
            sheet_name = source.replace('.pdf', '').replace('APUS_', '')[:31]  # Limite de 31 chars
            ws = wb.create_sheet(title=sheet_name)
            
            self.populate_sheet(ws, apus)
        
        # Crear hoja de insumos consolidados
        self.create_insumos_sheet(wb)
        
        # Crear hoja resumen
        summary_ws = wb.create_sheet(title="RESUMEN", index=0)
        self.create_summary_sheet(summary_ws)
        
        # Guardar archivo
        wb.save(output_file)
        print(f"Archivo Excel guardado como: {output_file}")
        
    def populate_sheet(self, ws, apus):
        """Pobla una hoja de Excel con los APUs"""
        # Estilos
        header_font = Font(bold=True, size=12)
        item_font = Font(bold=True, size=11, color='FFFFFF')
        section_font = Font(bold=True, size=10, italic=True)
        
        header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
        item_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid')
        section_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        row = 1
        
        for apu in apus:
            # Encabezado del APU
            headers = ['ITEM', 'DESCRIPCIÓN', 'UNIDAD', 'PRECIO-UNIT', 'CANTIDAD', 'VALOR-UNIT', 'SUBTOTAL']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=row, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = border
                cell.alignment = Alignment(horizontal='center')
            
            row += 1
            
            # Fila principal del ítem
            item_row = [
                f"{apu['item_number']}",
                apu['item_description'],
                apu['unit'],
                '',
                '',
                '',
                apu['total_cost']
            ]
            
            for col, value in enumerate(item_row, 1):
                cell = ws.cell(row=row, column=col, value=value)
                cell.font = item_font
                cell.fill = item_fill
                cell.border = border
                if col == 1:
                    cell.alignment = Alignment(horizontal='center')
            
            row += 1
            
            # Secciones
            section_order = ['I. EQUIPO', 'II. MATERIALES EN OBRA', 'III. TRANSPORTES', 'IV. MANO DE OBRA']
            
            for section_name in section_order:
                # Título de sección
                cell = ws.cell(row=row, column=1, value=section_name)
                cell.font = section_font
                cell.fill = section_fill
                cell.border = border
                
                # Merge cells para el título de sección
                ws.merge_cells(f'A{row}:G{row}')
                row += 1
                
                # Items de la sección
                section_items = apu['sections'].get(section_name, [])
                for item in section_items:
                    item_data = [
                        '',  # Clasificación vacía
                        item.get('descripcion', ''),
                        item.get('unidad', ''),
                        item.get('precio_unit', ''),
                        item.get('cantidad', ''),
                        item.get('valor_unit', ''),
                        ''   # Subtotal vacío para items individuales
                    ]
                    
                    for col, value in enumerate(item_data, 1):
                        cell = ws.cell(row=row, column=col, value=value)
                        cell.border = border
                        if col in [4, 5, 6, 7]:  # Columnas numéricas
                            cell.alignment = Alignment(horizontal='right')
                    
                    row += 1
                
                # Subtotal de sección
                subtotal_value = apu['subtotals'].get(section_name, '0,00')
                subtotal_row = ['Sub-Total', '', '', '', '', '', f"${subtotal_value}"]
                
                for col, value in enumerate(subtotal_row, 1):
                    cell = ws.cell(row=row, column=col, value=value)
                    cell.font = Font(bold=True)
                    cell.border = border
                    if col == 7:
                        cell.alignment = Alignment(horizontal='right')
                        cell.fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
                
                row += 1
                
                # Línea separadora
                for col in range(1, 8):
                    cell = ws.cell(row=row, column=col, value='---' if col == 1 else '')
                    cell.border = border
                
                row += 1
            
            # Total Costo Directo
            total_row = ['Total Costo Directo', '', '', '', '', '', f"${apu['total_cost']}"]
            for col, value in enumerate(total_row, 1):
                cell = ws.cell(row=row, column=col, value=value)
                cell.font = Font(bold=True, size=12)
                cell.border = border
                if col == 7:
                    cell.alignment = Alignment(horizontal='right')
                    cell.fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
            
            row += 3  # Espacio entre APUs
        
        # Ajustar ancho de columnas
        column_widths = [10, 50, 10, 15, 12, 15, 15]
        for col, width in enumerate(column_widths, 1):
            ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = width
    
    def create_summary_sheet(self, ws):
        """Crea una hoja de resumen con estadísticas"""
        ws.title = "RESUMEN"
        
        # Título
        ws['A1'] = "RESUMEN DE EXTRACCIÓN DE APUs"
        ws['A1'].font = Font(bold=True, size=16)
        
        row = 3
        
        # Estadísticas por archivo
        apus_by_source = {}
        for apu in self.all_apus:
            source = apu['pdf_source']
            if source not in apus_by_source:
                apus_by_source[source] = []
            apus_by_source[source].append(apu)
        
        ws[f'A{row}'] = "ESTADÍSTICAS POR ARCHIVO:"
        ws[f'A{row}'].font = Font(bold=True, size=12)
        row += 2
        
        headers = ['Archivo PDF', 'Cantidad APUs', 'Primer Ítem', 'Último Ítem']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col, value=header)
            cell.font = Font(bold=True)
        
        row += 1
        
        for source, apus in apus_by_source.items():
            apus_sorted = sorted(apus, key=lambda x: float(x['item_number']))
            ws.cell(row=row, column=1, value=source)
            ws.cell(row=row, column=2, value=len(apus))
            ws.cell(row=row, column=3, value=apus_sorted[0]['item_number'] if apus else '')
            ws.cell(row=row, column=4, value=apus_sorted[-1]['item_number'] if apus else '')
            row += 1
        
        row += 2
        ws[f'A{row}'] = f"TOTAL DE APUs EXTRAÍDOS: {len(self.all_apus)}"
        ws[f'A{row}'].font = Font(bold=True, size=14)
        
        # Ajustar ancho de columnas
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 15
    
    def create_insumos_sheet(self, wb):
        """Crea una hoja consolidada de INSUMOS con todos los materiales, mano de obra y equipo únicos"""
        print("Creando hoja de INSUMOS consolidada...")
        
        # Crear la hoja
        insumos_ws = wb.create_sheet(title="INSUMOS", index=1)
        
        # Estilos
        header_font = Font(bold=True, size=12, color='FFFFFF')
        category_font = Font(bold=True, size=11, color='FFFFFF')
        item_font = Font(size=10)
        
        header_fill = PatternFill(start_color='2F5597', end_color='2F5597', fill_type='solid')
        equipo_fill = PatternFill(start_color='E7E6E6', end_color='E7E6E6', fill_type='solid')
        materiales_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        mano_obra_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
        
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Recopilar todos los insumos únicos
        insumos_unicos = {
            'EQUIPO': {},
            'MATERIALES': {},
            'MANO_OBRA': {}
        }
        
        # Procesar todos los APUs
        for apu in self.all_apus:
            sections = apu.get('sections', {})
            
            # Procesar EQUIPO
            for item in sections.get('I. EQUIPO', []):
                if item.get('descripcion'):
                    key = f"{item['descripcion']}_{item.get('unidad', '')}"
                    if key not in insumos_unicos['EQUIPO']:
                        insumos_unicos['EQUIPO'][key] = {
                            'descripcion': item['descripcion'],
                            'unidad': item.get('unidad', ''),
                            'precio_unit': item.get('precio_unit', ''),
                            'tipo': 'EQUIPO',
                            'apariciones': 1,
                            'valores': [item.get('valor_unit', '')]
                        }
                    else:
                        insumos_unicos['EQUIPO'][key]['apariciones'] += 1
                        insumos_unicos['EQUIPO'][key]['valores'].append(item.get('valor_unit', ''))
            
            # Procesar MATERIALES
            for item in sections.get('II. MATERIALES EN OBRA', []):
                if item.get('descripcion'):
                    key = f"{item['descripcion']}_{item.get('unidad', '')}"
                    if key not in insumos_unicos['MATERIALES']:
                        insumos_unicos['MATERIALES'][key] = {
                            'descripcion': item['descripcion'],
                            'unidad': item.get('unidad', ''),
                            'precio_unit': item.get('precio_unit', ''),
                            'tipo': 'MATERIAL',
                            'apariciones': 1,
                            'valores': [item.get('valor_unit', '')]
                        }
                    else:
                        insumos_unicos['MATERIALES'][key]['apariciones'] += 1
                        insumos_unicos['MATERIALES'][key]['valores'].append(item.get('valor_unit', ''))
            
            # Procesar MANO DE OBRA
            for item in sections.get('IV. MANO DE OBRA', []):
                if item.get('descripcion'):
                    key = f"{item['descripcion']}_{item.get('unidad', '')}"
                    if key not in insumos_unicos['MANO_OBRA']:
                        insumos_unicos['MANO_OBRA'][key] = {
                            'descripcion': item['descripcion'],
                            'unidad': item.get('unidad', ''),
                            'precio_unit': item.get('precio_unit', ''),
                            'tipo': 'MANO DE OBRA',
                            'apariciones': 1,
                            'valores': [item.get('valor_unit', '')]
                        }
                    else:
                        insumos_unicos['MANO_OBRA'][key]['apariciones'] += 1
                        insumos_unicos['MANO_OBRA'][key]['valores'].append(item.get('valor_unit', ''))
        
        # Crear encabezados
        row = 1
        
        # Título principal
        insumos_ws.merge_cells('A1:H1')
        title_cell = insumos_ws['A1']
        title_cell.value = "CONSOLIDADO DE INSUMOS - MATERIALES, EQUIPO Y MANO DE OBRA"
        title_cell.font = Font(bold=True, size=14, color='FFFFFF')
        title_cell.fill = PatternFill(start_color='2F5597', end_color='2F5597', fill_type='solid')
        title_cell.alignment = Alignment(horizontal='center')
        title_cell.border = border
        
        row = 3
        
        # Encabezados de columna
        headers = ['TIPO', 'DESCRIPCIÓN', 'UNIDAD', 'PRECIO-UNIT', 'APARICIONES', 'VALORES PROMEDIO', 'VALOR MIN', 'VALOR MAX']
        for col, header in enumerate(headers, 1):
            cell = insumos_ws.cell(row=row, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border
            cell.alignment = Alignment(horizontal='center')
        
        row += 1
        
        # Función para limpiar y convertir valores numéricos
        def limpiar_valor(valor_str):
            if not valor_str or valor_str == '':
                return 0
            try:
                # Remover símbolos y convertir formato colombiano a float
                valor_limpio = str(valor_str).replace('$', '').replace(',', '').replace('.', '')
                if valor_limpio:
                    return float(valor_limpio) / 100  # Ajuste para formato colombiano
                return 0
            except:
                return 0
        
        def formatear_valor(valor):
            if valor == 0:
                return "$0,00"
            # Convertir a formato colombiano
            valor_formateado = f"{valor:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
            return f"${valor_formateado}"
        
        # Agregar datos por categoría
        categorias_orden = [
            ('EQUIPO', insumos_unicos['EQUIPO'], equipo_fill),
            ('MATERIALES', insumos_unicos['MATERIALES'], materiales_fill),
            ('MANO_OBRA', insumos_unicos['MANO_OBRA'], mano_obra_fill)
        ]
        
        for categoria_nombre, categoria_datos, categoria_fill in categorias_orden:
            if not categoria_datos:
                continue
                
            # Separador de categoría
            insumos_ws.merge_cells(f'A{row}:H{row}')
            cat_cell = insumos_ws[f'A{row}']
            cat_cell.value = f"=== {categoria_nombre} ==="
            cat_cell.font = category_font
            cat_cell.fill = categoria_fill
            cat_cell.alignment = Alignment(horizontal='center')
            cat_cell.border = border
            row += 1
            
            # Ordenar por descripción
            items_ordenados = sorted(categoria_datos.items(), key=lambda x: x[1]['descripcion'])
            
            for key, item in items_ordenados:
                # Calcular estadísticas de valores
                valores_numericos = [limpiar_valor(v) for v in item['valores'] if v]
                valores_numericos = [v for v in valores_numericos if v > 0]
                
                if valores_numericos:
                    valor_promedio = sum(valores_numericos) / len(valores_numericos)
                    valor_min = min(valores_numericos)
                    valor_max = max(valores_numericos)
                else:
                    valor_promedio = valor_min = valor_max = 0
                
                # Limpiar precio unitario
                precio_unit_limpio = limpiar_valor(item['precio_unit'])
                
                data_row = [
                    item['tipo'],
                    item['descripcion'],
                    item['unidad'],
                    formatear_valor(precio_unit_limpio),
                    item['apariciones'],
                    formatear_valor(valor_promedio),
                    formatear_valor(valor_min),
                    formatear_valor(valor_max)
                ]
                
                for col, value in enumerate(data_row, 1):
                    cell = insumos_ws.cell(row=row, column=col, value=value)
                    cell.font = item_font
                    cell.border = border
                    cell.fill = categoria_fill
                    
                    # Alineación para columnas numéricas
                    if col in [4, 5, 6, 7, 8]:
                        cell.alignment = Alignment(horizontal='right')
                    elif col == 1:
                        cell.alignment = Alignment(horizontal='center')
                
                row += 1
            
            # Espacio entre categorías
            row += 1
        
        # Estadísticas finales
        row += 1
        insumos_ws.merge_cells(f'A{row}:H{row}')
        stats_cell = insumos_ws[f'A{row}']
        total_insumos = len(insumos_unicos['EQUIPO']) + len(insumos_unicos['MATERIALES']) + len(insumos_unicos['MANO_OBRA'])
        stats_cell.value = f"TOTAL DE INSUMOS ÚNICOS IDENTIFICADOS: {total_insumos}"
        stats_cell.font = Font(bold=True, size=12)
        stats_cell.alignment = Alignment(horizontal='center')
        stats_cell.border = border
        
        row += 1
        breakdown_text = f"Equipo: {len(insumos_unicos['EQUIPO'])} | Materiales: {len(insumos_unicos['MATERIALES'])} | Mano de Obra: {len(insumos_unicos['MANO_OBRA'])}"
        insumos_ws.merge_cells(f'A{row}:H{row}')
        breakdown_cell = insumos_ws[f'A{row}']
        breakdown_cell.value = breakdown_text
        breakdown_cell.font = Font(bold=True, size=10)
        breakdown_cell.alignment = Alignment(horizontal='center')
        breakdown_cell.border = border
        
        # Ajustar ancho de columnas
        column_widths = [15, 60, 12, 15, 12, 15, 15, 15]
        column_letters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']
        for col, width in enumerate(column_widths):
            insumos_ws.column_dimensions[column_letters[col]].width = width
        
        print(f"Hoja INSUMOS creada con {total_insumos} insumos únicos")
        print(f"  - Equipo: {len(insumos_unicos['EQUIPO'])}")
        print(f"  - Materiales: {len(insumos_unicos['MATERIALES'])}")
        print(f"  - Mano de Obra: {len(insumos_unicos['MANO_OBRA'])}")


def main():
    """Función principal"""
    print("=== EXTRACTOR DE APUs ===")
    print("Iniciando proceso de extracción...")
    
    # Crear extractor
    extractor = APUExtractor()
    
    # Extraer APUs
    apus = extractor.extract_all_apus()
    
    if apus:
        # Crear archivo Excel
        extractor.create_excel_output()
        print("\n=== PROCESO COMPLETADO ===")
        print(f"Se extrajeron {len(apus)} APUs exitosamente")
        print("Archivo Excel creado: APUs_Extraidos.xlsx")
    else:
        print("No se encontraron APUs para extraer")


if __name__ == "__main__":
    main()
