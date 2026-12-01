import os

# Ruta de la carpeta sincronizada de OneDrive
carpeta = r"C:\Users\ghxgh\OneDrive\ghx\OneDrive\Documentos"

# Obtener archivos
archivos = os.listdir(carpeta)

# Filtrar únicamente archivos
documentos = [
    f for f in archivos
    if os.path.isfile(os.path.join(carpeta, f))
]

# Contar archivos
cantidad = len(documentos)

# Mostrar resultados
print(f"Cantidad de archivos: {cantidad}")

print("\nListado de documentos:")

for documento in documentos:
    print(documento)