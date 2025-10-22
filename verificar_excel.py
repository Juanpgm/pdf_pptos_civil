import openpyxl

# Verificar el archivo Excel creado
wb = openpyxl.load_workbook('APUs_Extraidos.xlsx')

print("=== VERIFICACIÓN DEL ARCHIVO EXCEL ===")
print(f"Hojas disponibles: {wb.sheetnames}")

# Verificar hoja INSUMOS
if 'INSUMOS' in wb.sheetnames:
    ws = wb['INSUMOS']
    print(f"\n📊 HOJA INSUMOS:")
    print(f"   - Total de filas: {ws.max_row}")
    print(f"   - Total de columnas: {ws.max_column}")
    
    print(f"\n   - Encabezados:")
    for col in range(1, 9):
        header = ws.cell(3, col).value  # Los encabezados están en la fila 3
        print(f"     Columna {col}: {header}")
    
    print(f"\n   - Primeras 5 filas de datos:")
    for row in range(4, min(9, ws.max_row + 1)):  # Datos inician en fila 4
        tipo = ws.cell(row, 1).value
        descripcion = ws.cell(row, 2).value
        unidad = ws.cell(row, 3).value
        apariciones = ws.cell(row, 5).value
        if tipo and descripcion:
            desc_short = descripcion[:50] + "..." if len(str(descripcion)) > 50 else descripcion
            print(f"     {tipo}: {desc_short} ({unidad}) - {apariciones} apariciones")

# Verificar otras hojas
for sheet_name in wb.sheetnames:
    if sheet_name != 'INSUMOS':
        ws = wb[sheet_name]
        print(f"\n📋 HOJA {sheet_name}:")
        print(f"   - Total de filas: {ws.max_row}")

wb.close()
print("\n✅ Verificación completada")