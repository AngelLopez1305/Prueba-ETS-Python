import openpyxl
import os
import unicodedata
from tkinter import Tk, filedialog

# ----------------------------------
# NORMALIZAR TEXTO
# ----------------------------------

def normalizar(texto):
    if texto is None:
        return ""
    texto = str(texto).strip().lower()
    texto = unicodedata.normalize('NFKD', texto)
    texto = texto.encode('ascii', 'ignore').decode('utf-8')
    return texto

# ----------------------------------
# PROCESAR UN ARCHIVO
# ----------------------------------

def procesar_excel(ruta_archivo, archivo_destino):

    fila_header = 3

    try:
        excel_dataframe = openpyxl.load_workbook(ruta_archivo)
        sheet = excel_dataframe.active
    except Exception as e:
        print(f"\n❌ No se pudo abrir: {ruta_archivo}")
        return False

    # Detectar headers dinámicamente
    header_map = {}

    for cell in sheet[fila_header]:
        if cell.value:
            nombre_normalizado = normalizar(cell.value)
            header_map[nombre_normalizado] = cell.column

    def buscar_columna(posibles_nombres):
        for header_excel in header_map:
            for posible in posibles_nombres:
                if posible in header_excel:
                    return header_map[header_excel]
        return None

    columnas = {
        "nº": buscar_columna(["nº", "no", "numero"]),
        "codigo": buscar_columna(["codigo", "cod"]),
        "articulo": buscar_columna(["articulo"]),
        "cant.": buscar_columna(["cant"]),
        "costo_uni": buscar_columna(["costo uni"]),
        "detalles": buscar_columna(["detalle"]),
        "proveedor": buscar_columna(["proveedor"]),
        "observaciones": buscar_columna(["obser"]),
        "costo_total": buscar_columna(["costo s"]),
        "porcentaje": buscar_columna(["%"])
    }

    # Validar columnas
    for clave, valor in columnas.items():
        if valor is None:
            print(f"\n⚠ Falta columna '{clave}' en {os.path.basename(ruta_archivo)}")
            return False

    # Manejo de celdas combinadas
    merged_lookup = {}

    for merged in sheet.merged_cells.ranges:
        if merged.min_col == merged.max_col:
            for row in range(merged.min_row, merged.max_row + 1):
                merged_lookup[(row, merged.min_col)] = (merged.min_row, merged.min_col)

    data_final = []
    orden_columnas = list(columnas.keys())

    for row in range(fila_header + 1, sheet.max_row + 1):

        cantidad = sheet.cell(row=row, column=columnas["cant."]).value

        if isinstance(cantidad, (int, float)):

            fila = []

            for campo in orden_columnas:
                col = columnas[campo]

                if (row, col) in merged_lookup:
                    real_row, real_col = merged_lookup[(row, col)]
                    value = sheet.cell(row=real_row, column=real_col).value
                else:
                    value = sheet.cell(row=row, column=col).value

                fila.append(value)

            data_final.append(fila)

    # ----------------------------------
    # GUARDAR EN NUEVA HOJA
    # ----------------------------------

    if os.path.exists(archivo_destino):
        new_wb = openpyxl.load_workbook(archivo_destino)
    else:
        new_wb = openpyxl.Workbook()
        if "Sheet" in new_wb.sheetnames:
            new_wb.remove(new_wb["Sheet"])

    nombre_base = os.path.splitext(os.path.basename(ruta_archivo))[0]
    nombre_hoja = nombre_base[:31]

    if nombre_hoja in new_wb.sheetnames:
        nombre_hoja = nombre_hoja + "_1"

    new_sheet = new_wb.create_sheet(title=nombre_hoja)

    headers_finales = [
        "Nº", "Codigo", "Artículo", "Cant.",
        "Costo uni. Incl. IGV (S/.)",
        "Detalles", "Proveedor",
        "Observaciones", "COSTO S/.", "%"
    ]

    new_sheet.append(headers_finales)

    for row in data_final:
        new_sheet.append(row)

    new_wb.save(archivo_destino)

    return True


# ----------------------------------
# SELECCIONAR CARPETA
# ----------------------------------

Tk().withdraw()
carpeta = filedialog.askdirectory(title="Selecciona la carpeta con los Excel")

if not carpeta:
    print("❌ No seleccionaste carpeta")
    exit()

archivo_destino = os.path.join(carpeta, "Datos_Limpios.xlsx")

archivos = [f for f in os.listdir(carpeta) if f.endswith(".xlsx") and not f.startswith("~$")]

procesados = []
fallidos = []

print("\n🚀 INICIANDO PROCESAMIENTO...\n")

for archivo in archivos:
    ruta_completa = os.path.join(carpeta, archivo)

    print(f"📂 Procesando: {archivo} ...", end=" ")

    resultado = procesar_excel(ruta_completa, archivo_destino)

    if resultado:
        print("✅ COMPLETADO")
        procesados.append(archivo)
    else:
        print("❌ ERROR")
        fallidos.append(archivo)

print("\n==============================")
print("📊 RESUMEN FINAL")
print("==============================")
print(f"✔ Archivos procesados correctamente: {len(procesados)}")
print(f"✖ Archivos con error: {len(fallidos)}")

if fallidos:
    print("\n⚠ Archivos que fallaron:")
    for f in fallidos:
        print(f"   - {f}")

print("\n🎯 Proceso terminado.")