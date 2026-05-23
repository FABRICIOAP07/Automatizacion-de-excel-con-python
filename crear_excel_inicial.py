from openpyxl.styles import Font, PatternFill, Alignment
import openpyxl

def crear_excel_inicial():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inventario Principal"
    
    #DEFINIR ENCABEZADOS
    encabezados=["ID", "Producto", "Categoria", "Precio", "Stock"]
    
    datos = [
    [1, "Laptop Dell inspiron 15", "Computadora", 1500.99, 10],
    [2, "iPhone 16 pro", "Smartphone", 3299.99, 20],
    [3, "AirPods Pro", "Accesorio", 249.99, 50],
    [4, 'Monitor BENQ 24"', "Monitor", 999.99, 15],
    [5, "Teclado Mecanico RGB", "Periferico", 89.99, 30]
]
    
    #Escribr encabezados
    for col, encabezado in enumerate(encabezados, 1):
        celda = ws.cell(row=1, column=col)
        celda.value= encabezado
        celda.font = Font(bold=True)
        celda.fill = PatternFill(start_color="CCCCCC", fill_type="lightGrid")
        celda.alignment = Alignment(horizontal="center")
        
    #ESCRIBIR DATOS
    for row_idx, fila in enumerate(datos, 2):
        for col_idx, valor in enumerate(fila, 1):
            celda = ws.cell(row=row_idx, column=col_idx)
            celda.value = valor
            celda.alignment = Alignment(horizontal="center")
            
    #Ajustar ancho de columnas
    for col in range(1, len(encabezados) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 25
        
        
    #Guardar el archivo
    wb.save('inventario_tecnologia.xlsx')
    print("Archivo Excel creado exitosamente.")
if __name__ == "__main__":
    crear_excel_inicial()