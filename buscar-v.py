import pandas as pd
from openpyxl import load_workbook

# Cargar los archivos Excel
consolidado = pd.read_excel("CONSOLIDADO AJUSTE PRUEBA.xlsx", sheet_name="atendido")
base = pd.read_excel("AJUSTE PRUEBA.xlsx", sheet_name="base")

# Crear diccionario para búsqueda rápida
lookup_dict = dict(zip(consolidado["RECIBO"], consolidado["FECHA ATENDIDO"]))

# Actualizar la columna 'ATENDIDO' en 'base'
base["ATENDIDO"] = base["RECIBO"].map(lookup_dict).fillna("#N/A")

base["ATENDIDO"] = pd.to_datetime(base["ATENDIDO"], errors="coerce").dt.strftime(
    "%d/%m/%Y"
)
base["ATENDIDO"] = base["ATENDIDO"].fillna("#N/A")

wb = load_workbook("AJUSTE PRUEBA.xlsx")
ws = wb["base"]

# Encontrar la columna "ATENDIDO"
col_idx = None
for col in range(1, ws.max_column + 1):
    if ws.cell(row=1, column=col).value == "ATENDIDO":
        col_idx = col
        break

# Si se encuentra la columna, actualizar valores sin alterar el formato
if col_idx:
    for row_idx, value in enumerate(
        base["ATENDIDO"], start=2
    ):  # Empieza desde la fila 2
        ws.cell(row=row_idx, column=col_idx, value=value)

# Guardar sin modificar formatos
wb.save("AJUSTE PRUEBA.xlsx")
wb.close()

print("Proceso completado. Se actualizó la columna ATENDIDO en el mismo archivo.")
