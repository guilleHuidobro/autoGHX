import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Alignment

# Carpeta OneDrive
carpeta = r"C:\Users\ghxgh\OneDrive\ghx\OneDrive\Documentos"
nombreDoc = "CLP" 
nombreColumna = "Store_Channel"
nombreHoja = "Raw Data"

for archivo in os.listdir(carpeta):

    if nombreDoc in archivo.upper() and archivo.lower().endswith(".xlsx"):

        ruta = os.path.join(carpeta, archivo)

        try:
            wb = load_workbook(ruta)
            ws = wb[nombreHoja]

            # Identificar encabezados
            encabezados = {
                ws.cell(1, col).value: col
                for col in range(1, ws.max_column + 1)
            }

            # Verificar existencia de Unit_Price_MXN
            if nombreColumna not in encabezados:
                raise ValueError("No existe la columna ")

            col_precio = encabezados[nombreColumna]

            # Procesar columna Unit_Price_MXN
            for fila in range(2, ws.max_row + 1):

                celda = ws.cell(fila, col_precio)

                if celda.value is not None:

                    # Convertir a texto
                    valor = str(celda.value).strip()

                    # Eliminar todo excepto números, punto y signo negativo
                    valor = re.sub(r"[^0-9.-]", "", valor)

                    # Validar que el valor no esté vacío
                    if valor:

                        # Convertir a número
                        celda.value = float(valor)

                        # Formato numérico: miles y dos decimales
                        celda.number_format = '#,##0.00'

                        # Alinear a la derecha
                        celda.alignment = Alignment(
                            horizontal="right"
                        )

                    else:
                        celda.value = None

            # Guardar archivo original
            wb.save(ruta)
            wb.close()

            print(f"\nArchivo: {archivo}")
            print("Columna: formato aplicado correctamente.")

        except Exception as e:
            print(f"\nError en {archivo}: {e}")