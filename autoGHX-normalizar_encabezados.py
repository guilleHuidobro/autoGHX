
import re
from openpyxl import load_workbook

# 1. Configuración local
archivo = r"C:\Users\ghxgh\Desktop\dataAnalisis\archiveAnalisisComercial\Ecommerce_Data_Analysis.xlsx"
hoja = "Data"

# 2. Abrir Excel original
wb = load_workbook(archivo)

if hoja not in wb.sheetnames:
    raise ValueError(f"No existe la hoja: {hoja}")

ws = wb[hoja]

# 3. Normalizar encabezados de la primera fila
contador = {}

for celda in ws[1]:

    if celda.value is None:
        continue

    nombre = str(celda.value).strip().lower()

    # Reemplazar caracteres especiales y espacios
    nombre = re.sub(r"[^a-z0-9_]", "_", nombre)

    # Eliminar guiones bajos repetidos
    nombre = re.sub(r"_+", "_", nombre).strip("_")

    if not nombre:
        nombre = "columna"

    # Evitar nombres duplicados
    contador[nombre] = contador.get(nombre, 0) + 1

    if contador[nombre] > 1:
        nombre = f"{nombre}_{contador[nombre]}"

    celda.value = nombre

# 4. Guardar sobre el mismo archivo
wb.save(archivo)

print("Encabezados normalizados correctamente.")
print("Archivo modificado:", archivo)
print("Encabezados resultantes:")

for celda in ws[1]:
    print(celda.value)
