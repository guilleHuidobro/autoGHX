
import os
from openpyxl import load_workbook

# Carpeta OneDrive
carpeta = r"C:\Users\ghxgh\OneDrive\ghx\OneDrive\Documentos"
nombreDoc = "CLP" 
hoja = "Data"

for archivo in os.listdir(carpeta):

    if nombreDoc in archivo.upper() and archivo.lower().endswith(".xlsx"):

        ruta = os.path.join(carpeta, archivo)

        try:
            wb = load_workbook(ruta)
            ws = wb[hoja]

            # Identificar filas únicas
            filas_unicas = []
            filas_vistas = set()

            for fila in ws.iter_rows(min_row=2, values_only=True):
                if fila not in filas_vistas:
                    filas_vistas.add(fila)
                    filas_unicas.append(fila)

            originales = ws.max_row - 1
            finales = len(filas_unicas)

            # Eliminar filas de datos existentes
            if ws.max_row > 1:
                ws.delete_rows(2, ws.max_row - 1)

            # Escribir nuevamente los registros únicos
            for fila in filas_unicas:
                ws.append(fila)

            # Actualizar rango de la tabla existente
            for tabla in ws.tables.values():
                tabla.ref = (
                    f"A1:{ws.cell(1, ws.max_column).column_letter}"
                    f"{finales + 1}"
                )

            wb.save(ruta)
            wb.close()

            print(f"\nArchivo: {archivo}")
            print(f"Filas originales: {originales}")
            print(f"Filas finales: {finales}")
            print(f"Duplicados eliminados: {originales - finales}")

        except Exception as e:
            print(f"\nError en {archivo}: {e}")
