
import os
from openpyxl import load_workbook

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

            # Identificar columna 
            encabezados = {
                ws.cell(1, col).value: col
                for col in range(1, ws.max_column + 1)
            }

            if nombreColumna not in encabezados:
                raise ValueError("No existe la columna ")

            col_original = encabezados[nombreColumna]

            # 1. Identificar valores únicos originales
            unicos = set()

            for fila in range(2, ws.max_row + 1):
                valor = ws.cell(fila, col_original).value

                if valor is not None:
                    unicos.add(valor)

            # 2. Crear equivalencias normalizadas
            equivalencias = {
                valor: str(valor).strip().upper()
                for valor in unicos
            }

            print("\nVALORES ÚNICOS ORIGINALES:")
            for original, equivalente in equivalencias.items():
                print(f"{original} -> {equivalente}")

            # 3. Crear columna temporal de soporte
            col_soporte = ws.max_column + 1
            ws.cell(1, col_soporte).value = "Column_Support"

            for fila in range(2, ws.max_row + 1):

                valor = ws.cell(fila, col_original).value

                if valor is not None:
                    ws.cell(fila, col_soporte).value = (
                        str(valor).strip().upper()
                    )

            # 4. Reemplazar datos originales
            for fila in range(2, ws.max_row + 1):
                ws.cell(fila, col_original).value = (
                    ws.cell(fila, col_soporte).value
                )

            # 5. Eliminar columna temporal
            ws.delete_cols(col_soporte)

            # 6. Actualizar rango de tablas existentes
            for tabla in ws.tables.values():
                tabla.ref = (
                    f"A1:{ws.cell(1, ws.max_column).column_letter}"
                    f"{ws.max_row}"
                )

            # 7. Guardar archivo
            wb.save(ruta)
            wb.close()

            print(f"\nArchivo: {archivo}")
            print(f"Valores únicos originales: {len(unicos)}")
            print("Columna normalizada correctamente.")

        except Exception as e:
            print(f"\nError en {archivo}: {e}")
