
import os
from openpyxl import load_workbook

# Carpeta OneDrive
carpeta = r"C:\Users\ghxgh\OneDrive\ghx\OneDrive\Books_SIMS"
nombreDoc = "CLP" 
hoja = "Data"

for archivo in os.listdir(carpeta):

    if nombreDoc in archivo.upper() and archivo.lower().endswith(".xlsx"):

        ruta = os.path.join(carpeta, archivo)

        try:
            wb = load_workbook(ruta)
            ws = wb[hoja]

            # 1. Identificar columnas que solo tienen datos en fila 1
            columnas_eliminar = []

            for col in range(1, ws.max_column + 1):

                fila_1 = ws.cell(1, col).value

                if fila_1 is None:
                    continue

                tiene_datos = any(
                    ws.cell(fila, col).value is not None
                    for fila in range(2, ws.max_row + 1)
                )

                if not tiene_datos:
                    columnas_eliminar.append(col)

            # 2. Eliminar columnas de derecha a izquierda
            for col in reversed(columnas_eliminar):
                ws.delete_cols(col)

            # 3. Actualizar rango de tablas existentes
            for tabla in ws.tables.values():
                tabla.ref = (
                    f"A1:{ws.cell(1, ws.max_column).column_letter}"
                    f"{ws.max_row}"
                )

            # 4. Guardar archivo
            wb.save(ruta)
            wb.close()

            print(f"\nArchivo: {archivo}")
            print(f"Columnas eliminadas: {len(columnas_eliminar)}")

        except Exception as e:
            print(f"\nError en {archivo}: {e}")
