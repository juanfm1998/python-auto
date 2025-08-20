import pandas as pd
from openpyxl import load_workbook
from datetime import datetime
from openpyxl.styles import PatternFill, Font
from collections import defaultdict


def marcar_recibos_repetidos(file_path, sheet_name):
    # Cargar el archivo de Excel con pandas
    df = pd.read_excel(file_path, sheet_name=sheet_name, dtype={"RECIBO": str})

    # Contar los recibos repetidos
    repetidos = df["RECIBO"].value_counts()
    recibos_repetidos = repetidos[repetidos > 1].index.tolist()

    # Cargar el archivo con openpyxl para modificar estilos
    wb = load_workbook(file_path)
    ws = wb[sheet_name]

    # Definir estilos para los recibos repetidos
    fill_red = PatternFill(start_color="ffc7ce", end_color="ffc7ce", fill_type="solid")
    font_red = Font(color="9c0006", bold=True)

    # Recorrer las filas y aplicar el formato a los recibos repetidos
    for row in range(2, ws.max_row + 1):  # Asumiendo que la primera fila es encabezado
        cell = ws[f"A{row}"]  # Columna A (asumiendo que ahí están los recibos)
        if cell.value in recibos_repetidos:
            cell.fill = fill_red
            cell.font = font_red

    # Guardar los cambios en el archivo
    wb.save(file_path)
    print("Recibos repetidos marcados correctamente.")

def cargar_datos(sheets, consolidado_path, hoja_origen, hoja_destino):
    """Carga los datos de origen y destino."""
    if consolidado_path:
        origen = pd.read_excel(consolidado_path, sheet_name=hoja_origen)
    else:
        origen = sheets[hoja_origen]
    
    destino = sheets[hoja_destino]
    return origen, destino

def actualizar_columnas(destino, origen, col_buscar, col_actualizar, col_fin_origen):
    """Actualiza la columna correspondiente en el DataFrame destino."""
    lookup_dict = origen.groupby(col_buscar)[col_fin_origen].first().to_dict()

    if col_actualizar == "ESTADO LINEA":
        destino["ID"] = destino["ID"].astype(int, errors="ignore")
        destino[col_actualizar] = destino["ID"].map(lookup_dict).fillna("#N/A")
    elif col_actualizar == "ESTADO OAC":
        destino["RECIBO"] = destino["RECIBO"].astype(str).str.strip()
        destino[col_actualizar] = destino["RECIBO"].map(lookup_dict).fillna("PENDIENTE")
    else:
        destino["RECIBO"] = destino["RECIBO"].astype(str).str.strip()
        destino[col_actualizar] = destino["RECIBO"].map(lookup_dict).fillna("#N/A")

    return destino

def filtrar_datos(destino, hoja_destino, col_actualizar):
    """Filtra los datos según la hoja de destino y columna de actualización."""
    df_varios, df_cobranzas, df_sb02n = None, None, None

    if hoja_destino in ["SB02", "SB01"] and col_actualizar == "ESTADO LINEA":
        df_varios = destino[~destino[col_actualizar].isin(["F02", "F03"])]
    elif col_actualizar == "ESTADO OAC":
        df_cobranzas = destino[destino[col_actualizar].isin(["PROVISIONADO", "CASTIGADO POR COBRANZAS"])]
    
    if hoja_destino in ["SB02", "SB01"] and col_actualizar in ["ESTADO LINEA", "ESTADO OAC"]:
        id_col = "ID.1" if hoja_destino == "SB02" else "ID"
        if id_col in destino.columns and "MONTO CON IGV" in destino.columns:
            inicio = destino.columns.get_loc(id_col)
            fin = destino.columns.get_loc("MONTO CON IGV") + 1
            if col_actualizar == "ESTADO LINEA":
                df_varios = df_varios.iloc[:, inicio:fin]
            else:
                df_cobranzas = df_cobranzas.iloc[:, inicio:fin]

    if col_actualizar == "ESTADO LINEA":
        df_varios["OBSERVACIÓN"] = destino.loc[df_varios.index, "ESTADO LINEA"].values
        df_sb02n = destino[destino[col_actualizar].isin(["F02", "F03"])]
    elif col_actualizar == "ESTADO OAC":
        df_cobranzas["OBSERVACIÓN"] = destino.loc[df_cobranzas.index, "ESTADO OAC"].values
        df_sb02n = destino[
            (destino[col_actualizar] != "PROVISIONADO") & (destino[col_actualizar] != "CASTIGADO POR COBRANZAS")
        ]

    return df_varios, df_cobranzas, df_sb02n

def escribir_hoja(wb, nombre, df):
    if nombre not in wb.sheetnames:
        ws = wb.create_sheet(nombre)
        for col_idx, value in enumerate(df.columns, start=1):
            ws.cell(row=1, column=col_idx, value=value)
    else:
        ws = wb[nombre]
        ws.delete_rows(2, ws.max_row)
    for i, row in enumerate(df.itertuples(index=False), start=2):
        for j, value in enumerate(row, start=1):
                ws.cell(row=i, column=j, value=value)
                
def escribir_excel(base_path, hoja_destino, df_varios, df_cobranzas, df_sb02n, col_actualizar):
    """Escribe los datos procesados en el archivo Excel."""
    wb = load_workbook(base_path)

    if hoja_destino == "SB02":
        escribir_hoja(wb, "SB02", df_sb02n)
    elif hoja_destino == "SB01":
        escribir_hoja(wb, "SB01", df_sb02n)

    if col_actualizar == "ESTADO LINEA":
        escribir_hoja(wb, "VARIOS", df_varios)
    elif col_actualizar == "ESTADO OAC":
        escribir_hoja(wb, "COBRANZAS", df_cobranzas)

    wb.save(base_path)
    wb.close()
    print(f"✅ Datos de '{col_actualizar}' guardados en la hoja '{hoja_destino}'.")

def actualizar_columna_plan(
    sheets,
    base_path,
    consolidado_path,
    hoja_origen,
    hoja_destino,
    col_buscar,
    col_actualizar,
    col_fin_origen,
):
    # if consolidado_path:
    #     origen = pd.read_excel(consolidado_path, sheet_name=hoja_origen)
    # else:
    #         origen = sheets[hoja_origen]

    # destino = sheets[hoja_destino]

    print("plan123 ")
    origen, destino = cargar_datos(sheets, consolidado_path, hoja_origen, hoja_destino)

    destino = actualizar_columnas(destino, origen, col_buscar, col_actualizar, col_fin_origen)

    df_varios, df_cobranzas, df_sb02n = filtrar_datos(destino, hoja_destino, col_actualizar)

    print("df_varios ",df_varios)
    print("df_cobranzas ",df_cobranzas)
    print("df_sb02n ",df_sb02n)

    escribir_excel(base_path, hoja_destino, df_varios, df_cobranzas, df_sb02n, col_actualizar)

    # lookup_dict = (
    #     origen.groupby(col_buscar)[col_fin_origen]
    #     .first()  # Toma el primer valor encontrado por cada ID
    #     .to_dict()  # Convierte la serie en un diccionario
    # )

    # if col_actualizar == "ESTADO LINEA":
    #     destino["ID"] = destino["ID"].astype(int, errors="ignore")
    #     destino[col_actualizar] = destino["ID"].map(lookup_dict).fillna("#N/A")
    # elif col_actualizar == "ESTADO OAC":
    #     destino["RECIBO"] = destino["RECIBO"].astype(str).str.strip()
    #     destino[col_actualizar] = destino["RECIBO"].map(lookup_dict).fillna("PENDIENTE")
    # else:
    #     destino["RECIBO"] = destino["RECIBO"].astype(str).str.strip()
    #     destino[col_actualizar] = destino["RECIBO"].map(lookup_dict).fillna("#N/A")

    # if (hoja_destino=="SB02" or hoja_destino=="SB01") and col_actualizar == "ESTADO LINEA":
    #     df_varios = destino[~destino[col_actualizar].isin(["F02", "F03"])]
    
    # elif col_actualizar == "ESTADO OAC":
    #     df_cobranzas = destino[
    #         destino[col_actualizar].isin(["PROVISIONADO", "CASTIGADO POR COBRANZAS"])
    #     ]
    #     print("df_cobranzas ",df_cobranzas)


    # columnas_validas = list(destino.columns)
    # print("destino.columns ",destino.columns)

    # if hoja_destino in ["SB02", "SB01"] and col_actualizar in ["ESTADO LINEA", "ESTADO OAC"]:
    #     id_col = "ID.1" if hoja_destino == "SB02" else "ID"
        
    #     if id_col in columnas_validas and "MONTO CON IGV" in columnas_validas:
    #         inicio = columnas_validas.index(id_col)
    #         fin = columnas_validas.index("MONTO CON IGV") + 1
            
    #         if col_actualizar == "ESTADO LINEA":
    #             df_varios = df_varios.iloc[:, inicio:fin]
    #         else:  
    #             df_cobranzas = df_cobranzas.iloc[:, inicio:fin]

    
    # if (hoja_destino=="SB02" or hoja_destino=="SB01") and col_actualizar == "ESTADO LINEA":
    #     df_varios["OBSERVACIÓN"] = destino.loc[df_varios.index, "ESTADO LINEA"].values
    #     df_sb02n = destino[destino[col_actualizar].isin(["F02", "F03"])]

    # elif col_actualizar == "ESTADO OAC":
    #     df_cobranzas["OBSERVACIÓN"] = destino.loc[
    #         df_cobranzas.index, "ESTADO OAC"
    #     ].values
    #     df_sb02n = destino[
    #         (destino[col_actualizar] != "PROVISIONADO") & (destino[col_actualizar] != "CASTIGADO POR COBRANZAS")
    #     ]

    # Cargar workbook sin perder formato
    # wb = load_workbook(base_path)
    # if hoja_destino == "SB02":
    #     if "SB02" not in wb.sheetnames:
    #         ws_sb02n = wb.create_sheet("SB02")
    #         # Escribir encabezados si la hoja es nueva
    #         for col_idx, value in enumerate(df_sb02n.columns, start=1):
    #             ws_sb02n.cell(row=1, column=col_idx, value=value)
    #     else:
    #         ws_sb02n = wb["SB02"]
    #         ws_sb02n.delete_rows(2, ws_sb02n.max_row)
    # elif hoja_destino=="SB01":
    #     if "SB01" not in wb.sheetnames:
    #         ws_sb01n = wb.create_sheet("SB01")
    #         # Escribir encabezados si la hoja es nueva
    #         for col_idx, value in enumerate(df_sb02n.columns, start=1):
    #             ws_sb01n.cell(row=1, column=col_idx, value=value)
    #     else:
    #         ws_sb01n = wb["SB01"]
    #         ws_sb01n.delete_rows(2, ws_sb01n.max_row)

    # if hoja_destino == "SB02":
    #     # Sobrescribir solo los datos sin modificar encabezados
    #     for i, row in enumerate(df_sb02n.itertuples(index=False), start=2):
    #         for j, value in enumerate(row, start=1):
    #             ws_sb02n.cell(row=i, column=j, value=value)
    # elif hoja_destino=="SB01":
    #     for i, row in enumerate(df_sb02n.itertuples(index=False), start=2):
    #         for j, value in enumerate(row, start=1):
    #             ws_sb01n.cell(row=i, column=j, value=value)


    # if col_actualizar == "ESTADO LINEA" and "VARIOS" not in wb.sheetnames:
    #     ws_varios = wb.create_sheet("VARIOS")
    # else:
    #     ws_varios = wb["VARIOS"]

    #     if hoja_destino == "SB02" and col_actualizar == "ESTADO LINEA":
    #         ws_varios.delete_rows(2, ws_varios.max_row)
        

    # if col_actualizar == "ESTADO OAC" and "COBRANZAS" not in wb.sheetnames:
    #     ws_cobranzas = wb.create_sheet("COBRANZAS")
    # else:
    #     ws_cobranzas = wb["COBRANZAS"]
    #     if hoja_destino == "SB02":
    #             ws_cobranzas.delete_rows(2, ws_cobranzas.max_row)
    
    # if col_actualizar == "ESTADO OAC":
    #     if hoja_destino == "SB01":
    #         last_row = ws_cobranzas.max_row + 1 if ws_cobranzas.max_row > 1 else 2 
    #     else: 
    #         last_row = 2

    # elif col_actualizar == "ESTADO LINEA":
    #     last_row_varios = ws_varios.max_row + 1 if ws_varios.max_row > 1 else 2 
    #     print("hoja_destino ",hoja_destino, " ws_varios_max ",ws_varios.max_row)
    #     # if hoja_destino == "SB01":
    #     # else: 
    #     #     last_row_varios = 2

    
    # if col_actualizar == "ESTADO LINEA":

    #     for i, row in enumerate(df_varios.itertuples(index=False), start=last_row_varios):
    #         for j, value in enumerate(row, start=1):
    #             ws_varios.cell(row=i, column=j, value=value)

    #     print("despues del for df_varios ",df_varios)


    # elif col_actualizar == "ESTADO OAC":
    #     for i, row in enumerate(df_cobranzas.itertuples(index=False), start=last_row):
    #         for j, value in enumerate(row, start=1):
    #             ws_cobranzas.cell(row=i, column=j, value=value)

    # wb.save(base_path)
    # wb.close()


def actualizar_columna(
    base_path,
    consolidado_path,
    hoja_origen,
    hoja_destino,
    col_buscar,
    col_actualizar,
    col_fin_origen,
):

    if consolidado_path:
        origen = pd.read_excel(consolidado_path, sheet_name=hoja_origen)
    else:
        origen = pd.read_excel(base_path, sheet_name=hoja_origen)

    destino = pd.read_excel(base_path, sheet_name=hoja_destino)
    print("origen ", origen)

    if col_actualizar == "RECIBO":
        lookup_dict = origen[[col_buscar, col_fin_origen]].drop_duplicates()

        lookup_dict = dict(zip(lookup_dict[col_buscar], lookup_dict[col_fin_origen]))

        destino = destino.merge(
            origen[[col_buscar, col_fin_origen]].drop_duplicates(),
            how="left",
            left_on=col_buscar,
            right_on=col_buscar,
        )

        # 📌 Reemplazar valores nulos con "#N/A"
        destino[col_actualizar] = destino[col_actualizar].where(
            destino[col_actualizar].notna(), destino["ID"].map(lookup_dict)
        ).fillna("N/A")

    elif hoja_origen == "COBRANZAS" and col_actualizar == "DIFERENCIA":
        if "DIFERENCIA" in destino.columns:
            mask = destino["DIFERENCIA"] == "FALSO"
            lookup_dict = dict(zip(origen[col_buscar], origen[col_fin_origen]))
            destino.loc[mask, col_actualizar] = destino.loc[mask, col_buscar].map(lookup_dict).fillna("N/A")
    
    elif hoja_origen == "VARIOS" and col_actualizar == "DIFERENCIA":
        if "DIFERENCIA" in destino.columns:
            print("destino['DIFERENCIA'] ",destino["DIFERENCIA"])
            mask = (destino["DIFERENCIA"] == "N/A") | (destino["DIFERENCIA"].isna()) | (destino["DIFERENCIA"] == "nan")
            lookup_dict = dict(zip(origen[col_buscar], origen[col_fin_origen]))
            destino.loc[mask, col_actualizar] = destino.loc[mask, col_buscar].map(lookup_dict).fillna("N/A")

    else:
        lookup_dict = (
            origen.groupby(col_buscar)[col_fin_origen]
            .first()  # Toma el primer valor encontrado por cada ID
            .to_dict()  # Convierte la serie en un diccionario
        )

    if hoja_origen == col_actualizar:
        print("entre al primer if")
        destino[col_actualizar] = destino[col_buscar].map(lookup_dict).fillna("#N/A")
    elif col_actualizar == "MONTO OAC":
        destino[col_actualizar] = destino["RECIBO"].map(lookup_dict).fillna("#N/A")
    elif col_actualizar == "NO SUNAT" or col_actualizar == "PLAN":
        print("entre al ultimo if")
        destino[col_actualizar] = destino["ID"].map(lookup_dict).fillna("#N/A")

    print("destino ", destino.columns)
    print("hoja_destino ", hoja_destino)

    if hoja_destino == "SB02" or hoja_destino == "SB01":
        destino["Q"] = destino["MONTO CON IGV"] == destino["MONTO OAC"]
        destino["Q"] = destino["Q"].replace({True: "VERDADERO", False: "FALSO"})

    
    # Cargar archivo con openpyxl para mantener formatos
    wb = load_workbook(base_path)
    ws = wb[hoja_destino]

    # Encontrar la columna a actualizar
    col_idx = None

    for col in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=col).value == col_actualizar:
            print("col_idx ", col_idx)
            print("col ", col)
            col_idx = col
            break

    if col_idx:
        for row_idx, value in enumerate(
            destino[col_actualizar], start=2
        ):  # Desde fila 2
            ws.cell(row=row_idx, column=col_idx, value=value)

    if hoja_destino == "SB02" or hoja_destino == "SB01":
        col_u_idx = None
        for col in range(1, ws.max_column + 1):
            if ws.cell(row=1, column=col).value == "Q":
                print("col ", col)
                col_u_idx = col
                print("col_u_idx ", col_u_idx)

                break
        if not col_u_idx:
            col_u_idx = ws.max_column + 1
            ws.cell(row=1, column=col_u_idx, value="Q")

        for row_idx, value in enumerate(destino["Q"], start=2):
            ws.cell(row=row_idx, column=col_u_idx, value=value)

    # Guardar sin alterar formato
    wb.save(base_path)
    wb.close()

    print(
        f"✅ Proceso completado para {col_actualizar}. Hoja {hoja_origen} Archivo guardado sin alterar formatos."
    )


def filtrar_y_pegar_sb02(
    base_path,
    hoja_base,
    col_buscar,
    hoja_destino,
    col_id,  # Columna con los IDs
    col_pegar,
    col_fecha,
):
    # Cargar el archivo y leer la hoja base
    base = pd.read_excel(base_path, sheet_name=hoja_base)

    # Filtrar solo los registros que contienen 'SB02'
    filtrado = base[base[col_buscar].astype(str).str.contains("SB02", na=False)]

    if col_fecha in filtrado.columns:
        filtrado[col_fecha] = pd.to_datetime(
            filtrado[col_fecha], errors="coerce"
        ).dt.strftime("%d/%m/%Y")

    # Extraer solo la columna de ID y darle el formato "'123456',"
    ids = filtrado[col_id].astype(str).tolist()
    ids_formateados = [f"'{id}'," for id in ids[:-1]] + [f"'{ids[-1]}'"] if ids else []

    # Cargar el archivo con openpyxl para modificarlo sin perder formatos
    wb = load_workbook(base_path)

    # Verificar si la hoja de destino existe, si no, crearla
    if hoja_destino not in wb.sheetnames:
        wb.create_sheet(hoja_destino)

    ws = wb[hoja_destino]

    # Pegar los datos filtrados en la hoja destino
    start_row = 2

    for i, row in enumerate(filtrado.itertuples(index=False), start=start_row):
        for j, value in enumerate(row, start=col_pegar):
            ws.cell(row=i, column=j, value=value)

    col_a = 1

    for i, id_value in enumerate(ids, start=start_row):
        ws.cell(row=i, column=col_a, value=id_value)

    # Pegar los IDs formateados en la columna Q (columna 17 en índice base 1)
    col_q = 17

    for i, id_value in enumerate(ids_formateados, start=start_row):
        ws.cell(row=i, column=col_q, value=id_value)

    # Guardar cambios en el archivo original
    wb.save(base_path)
    print(
        f"✅ Datos filtrados y IDs pegados en la columna Q de la hoja '{hoja_destino}'."
    )

def filtrar_y_pegar_sb01(
    base_path,
    hoja_base,
    col_buscar,
    hoja_destino,
    col_id,  # Columna con los IDs
    col_pegar,
    col_fecha,
):
    # Cargar el archivo y leer la hoja base
    base = pd.read_excel(base_path, sheet_name=hoja_base)

    # Filtrar solo los registros que contienen 'SB02'
    filtrado = base[~base[col_buscar].astype(str).str.contains("SB02", na=False)]

    if col_fecha in filtrado.columns:
        filtrado[col_fecha] = pd.to_datetime(
            filtrado[col_fecha], errors="coerce"
        ).dt.strftime("%d/%m/%Y")

    # Extraer solo la columna de ID y darle el formato "'123456',"
    ids = filtrado[col_id].astype(str).tolist()
    ids_formateados = [f"'{id}'," for id in ids[:-1]] + [f"'{ids[-1]}'"] if ids else []

    # Cargar el archivo con openpyxl para modificarlo sin perder formatos
    wb = load_workbook(base_path)

    # Verificar si la hoja de destino existe, si no, crearla
    if hoja_destino not in wb.sheetnames:
        wb.create_sheet(hoja_destino)

    ws = wb[hoja_destino]

    # Pegar los datos filtrados en la hoja destino
    start_row = 2

    for i, row in enumerate(filtrado.itertuples(index=False), start=start_row):
        for j, value in enumerate(row, start=col_pegar):
            ws.cell(row=i, column=j, value=value)

    col_a = 1

    for i, id_value in enumerate(ids, start=start_row):
        ws.cell(row=i, column=col_a, value=id_value)

    # Pegar los IDs formateados en la columna Q (columna 17 en índice base 1)
    col_q = 15

    for i, id_value in enumerate(ids_formateados, start=start_row):
        ws.cell(row=i, column=col_q, value=id_value)

    # Guardar cambios en el archivo original
    wb.save(base_path)
    print(
        f"✅ Datos filtrados y IDs pegados en la columna Q de la hoja '{hoja_destino}'."
    )


def generar_tabla_import(
    base_path, name_sheet_origin, name_sheet_final, column_first, column_final
):
    # Cargar datos desde la hoja "OAC"
    df = pd.read_excel(
        base_path, sheet_name=name_sheet_origin, usecols=[column_first, column_final]
    )

    df = df.groupby(column_first, as_index=False).sum()

    # Cargar archivo con openpyxl
    wb = load_workbook(base_path)

    # Verificar si la hoja IMPORT SB02 existe, si no, crearla
    if name_sheet_final in wb.sheetnames:
        ws = wb[name_sheet_final]
    else:
        ws = wb.create_sheet(name_sheet_final)

    if name_sheet_origin == "SB02" or name_sheet_origin == "SB01":
        col_id = 7  # Columna G (ID)
        col_value = 8  # Columna H (RECIBO)
    else:
        col_id = 1  # Columna A (ID)
        col_value = 2  # Columna B (SALDO PENDIENTE)

    max_row = ws.max_row
    for row in range(2, max_row + 1):
        ws.cell(row=row, column=col_id, value=None)
        ws.cell(row=row, column=col_value, value=None)

    for idx, row in enumerate(df.itertuples(index=False), start=2):
        ws.cell(row=idx, column=col_id, value=row[0])  # ID
        ws.cell(row=idx, column=col_value, value=row[1])

    # Guardar archivo sin alterar formatos
    wb.save(base_path)
    wb.close()


def calcular_diferencia(base_path, hoja_destino):
    # Cargar datos sin alterar formatos
    wb = load_workbook(base_path)
    ws = wb[hoja_destino]

    # Leer la hoja en un DataFrame
    destino = pd.read_excel(
        base_path, sheet_name=hoja_destino, dtype=str
    )  # Mantener formato de texto

    if "SALDO OAC" in destino.columns and "RECIBO" in destino.columns:
        destino["RECIBO_ORIGINAL"] = destino["RECIBO"]

        # Convertir columnas a numérico manejando errores
        destino["SALDO OAC"] = pd.to_numeric(destino["SALDO OAC"], errors="coerce")
        destino["RECIBO"] = pd.to_numeric(destino["RECIBO"], errors="coerce")

        # Calcular la columna "Diferencia"
        destino["DIFERENCIA"] = destino.apply(
            lambda x: (
                "VERDADERO"
                if pd.notna(x["SALDO OAC"])
                and pd.notna(x["RECIBO"])
                and x["SALDO OAC"] >= x["RECIBO"]
                else "FALSO"
            ),
            axis=1,
        )

        # Encontrar la columna "Diferencia" o agregarla si no existe
        col_dif_idx = None
        for col in range(1, ws.max_column + 1):
            if ws.cell(row=1, column=col).value == "DIFERENCIA":
                col_dif_idx = col
                break
        if not col_dif_idx:
            col_dif_idx = ws.max_column + 1
            ws.cell(row=1, column=col_dif_idx, value="DIFERENCIA")

        # Escribir valores en la columna sin alterar el formato
        for row_idx, value in enumerate(destino["DIFERENCIA"], start=2):
            ws.cell(row=row_idx, column=col_dif_idx, value=value)

        # Guardar cambios
        wb.save(base_path)
        wb.close()


def actualizar_concepto(base_path, hoja_destino):
    # Cargar el archivo de Excel sin alterar formatos
    wb = load_workbook(base_path)
    ws = wb[hoja_destino]

    # Leer la hoja en un DataFrame sin modificar los formatos
    destino = pd.read_excel(base_path, sheet_name=hoja_destino, dtype=str)

    # Validar si la columna "CON_IGV" (columna N) existe
    if "CON_IGV" in destino.columns:
        if "NO" in destino["CON_IGV"].values:

            def definir_concepto(row):
                if (
                    "Netflix Premium" in row["CONCEPTO_RUBRO_SUBCUENTA"]
                    or "Netflix Standard" in row["CONCEPTO_RUBRO_SUBCUENTA"]
                ):
                    return "NETFLIX"
                elif "Venta en Cuotas" in row["CONCEPTO_RUBRO_SUBCUENTA"]:
                    return "VTA CTAS"
                elif row["CON_IGV"].strip().upper() == "SI":
                    return "CF"
                else:
                    return "NETFLIX"

            destino["CONCEPTO"] = destino.apply(definir_concepto, axis=1)

            col_concepto_idx = None
            for col in range(1, ws.max_column + 1):
                if ws.cell(row=1, column=col).value == "CONCEPTO":
                    col_concepto_idx = col
                    break

            if not col_concepto_idx:
                col_con_igv = None
                for col in range(1, ws.max_column + 1):
                    if ws.cell(row=1, column=col).value == "CON_IGV":
                        col_con_igv = col
                        break
                print("col_con_igv ", col_con_igv)
                if col_con_igv is not None:
                    new_col_index = col_con_igv + 1
                    ws.insert_cols(new_col_index)
                    ws.cell(row=1, column=new_col_index, value="CONCEPTO")
                    col_concepto_idx = new_col_index

            # Escribir valores en la nueva columna sin alterar formatos
            for row_idx, value in enumerate(destino["CONCEPTO"], start=2):
                ws.cell(row=row_idx, column=col_concepto_idx, value=value)

            # Guardar los cambios sin alterar otros formatos
            wb.save(base_path)
            print("Columna 'CONCEPTO' creada y actualizada correctamente. ✅")


def crear_hoja_res_det2(file_path, hoja_destino):
    df = pd.read_excel(
        file_path, sheet_name="det", dtype={"RECIBO": str}
    )  # Mantiene RECIBO como string
    df["OHENTDATE"] = pd.to_datetime(df["OHENTDATE"], errors="coerce").dt.strftime(
        "%d/%m/%Y"
    )

    df_res = df.groupby(
        ["CUSTOMER_ID", "RECIBO", "OHENTDATE", "CONCEPTO"], as_index=False
    ).agg({"MONTO_SIN_IGV": "sum"})

    df_pivot = df_res.pivot_table(
        index=["CUSTOMER_ID", "RECIBO", "OHENTDATE"],
        columns="CONCEPTO",
        values="MONTO_SIN_IGV",
        aggfunc="sum",
        fill_value=0,
    ).reset_index()

    df_pivot = df_pivot.rename(
        columns={"CF": "CF", "Netflix": "NETFLIX", "Venta en cuotas": "VTA CTAS"}
    )

    wb = load_workbook(file_path)

    if hoja_destino in wb.sheetnames:
        del wb[hoja_destino]
    wb.create_sheet(hoja_destino)

    # Mover la hoja al lado de "det"
    index_det = wb.sheetnames.index("det")
    wb._sheets.insert(index_det + 1, wb._sheets.pop(-1))

    with pd.ExcelWriter(
        file_path, engine="openpyxl", mode="a", if_sheet_exists="replace"
    ) as writer:
        df_pivot.to_excel(writer, sheet_name=hoja_destino, index=False)

    ws = wb[hoja_destino]
    columnas_a_ajustar = ["B", "A"]

    for col in columnas_a_ajustar:
        ws.column_dimensions[col].width = 15

    print(
        f"✅ Hoja '{hoja_destino}' creada correctamente con fechas formateadas en '{file_path}'."
    )


def crear_hoja_res_det(file_path, hoja_destino):

    wb = load_workbook(file_path)

    if hoja_destino in wb.sheetnames:
        del wb[hoja_destino]  # Elimina la hoja existente
    wb.create_sheet(hoja_destino)  # Crea una nueva hoja limpia

    ws_new = wb[hoja_destino]  # Obtener la hoja de destino
    ws = wb["det"]

    index_det = wb.sheetnames.index("det")
    wb._sheets.insert(index_det + 1, wb._sheets.pop(-1))

    headers = [
        "CUSTOMER_ID",
        "RECIBO",
        "OHENDATE",
        "CF",
        "NETFLIX",
        "VTA CTAS",
    ]
    ws_new.append(headers)

    columns_map = {
        "CUSTOMER_ID": "B",  # Segunda columna
        "RECIBO": "C",
        "OHENDATE": "D",
        "CF": "T",  # MONTO_SIN_IGV
        "CONCEPTO_RUBRO": "O",  # Clasificación de Netflix y VTA CTAS
    }

    recibo_data = {}

    col_idx = {key: ws[columns_map[key] + "1"].column for key in columns_map}

    for row in ws.iter_rows(min_row=2, values_only=True):
        customer_id = row[col_idx["CUSTOMER_ID"] - 1]
        recibo = row[col_idx["RECIBO"] - 1]
        ohendate = row[col_idx["OHENDATE"] - 1]
        cf_sin_igv = row[
            col_idx["CF"] - 1
        ]  # Ahora se toma directo de la columna MONTO_SIN_IGV
        concepto_rubro = row[col_idx["CONCEPTO_RUBRO"] - 1]

        cf_sin_igv = cf_sin_igv if isinstance(cf_sin_igv, (int, float)) else 0

        if isinstance(ohendate, datetime):
            ohendate = ohendate.strftime("%d/%m/%Y")
        elif isinstance(ohendate, str):
            try:
                ohendate = datetime.strptime(ohendate, "%Y-%m-%d").strftime("%d/%m/%Y")
            except ValueError:
                ohendate = ""

        if recibo not in recibo_data:
            recibo_data[recibo] = {
                "CUSTOMER_ID": customer_id,
                "RECIBO": recibo,
                "OHENDATE": ohendate,
                "CF": 0,
                "NETFLIX": 0,
                "VTA CTAS": 0,
            }

        if concepto_rubro and "CF" in concepto_rubro:
            recibo_data[recibo]["CF"] += cf_sin_igv
        elif concepto_rubro and "NETFLIX" in concepto_rubro:
            recibo_data[recibo]["NETFLIX"] += cf_sin_igv
        elif concepto_rubro and "VTA CTAS" in concepto_rubro:
            recibo_data[recibo]["VTA CTAS"] += cf_sin_igv

    print("recibo_data ", recibo_data)
    for data in recibo_data.values():
        ws_new.append(list(data.values()))

    wb.save(file_path)
    print(f"✅ Se ha agregado la hoja 'res det' en el archivo {file_path}.")


def actualizar_con_igv(file_path, sheet_name):
    df_res_det = pd.read_excel(file_path, sheet_name="res det", dtype={"RECIBO": str})

    df_filtrado = df_res_det[df_res_det["VTA CTAS"] > 0]

    # Obtener los números de recibo
    recibos_dict = dict(zip(df_filtrado["RECIBO"], df_filtrado["VTA CTAS"]))
    fill_yellow = PatternFill(
        start_color="FFFF00", end_color="FFFF00", fill_type="solid"
    )

    wb = load_workbook(file_path)

    if sheet_name not in wb.sheetnames:
        print(f"La hoja '{sheet_name}' no existe.")
        return

    ws = wb[sheet_name]

    if "EQUIPOS" in wb.sheetnames:
        ws_equipos = wb["EQUIPOS"]
        ws_equipos.delete_rows(2, ws_equipos.max_row)
    else:
        ws_equipos = wb.create_sheet("EQUIPOS")

    col_telefono = "G"
    col_monto_con_igv = "P"
    col_sin_igv = "V"
    col_igv = "W"
    col_no_sunat = "X"
    col_recibo = "M"
    col_con_igv = "Y"
    col_tlf = "Z"
    col_plan = "AA"
    col_desde = "AB"
    col_hasta = "AC"
    col_fecha = "N"
    count_no_sunat = 0

    col_id = "A"
    col_observacion = "S"

    last_row_equipos = ws_equipos.max_row + 1

    for row in range(
        2, ws.max_row + 1
    ):  # Comenzar desde la segunda fila (evitar encabezados)
        monto_con_igv = ws[f"{col_monto_con_igv}{row}"].value
        no_sunat = ws[f"{col_no_sunat}{row}"].value

        if monto_con_igv is not None:
            ws[f"{col_con_igv}{row}"].value = monto_con_igv

        if isinstance(no_sunat, (int, float)) and no_sunat > 0:
            count_no_sunat += no_sunat
    print("Total NO SUNAT acumulado:", count_no_sunat)

    for row in range(2, ws.max_row + 1):
        monto_con_igv = ws[f"{col_con_igv}{row}"].value

        recibo = str(ws[f"{col_recibo}{row}"].value).strip()
        if recibo in recibos_dict:
            vta_ctas_valor = recibos_dict[recibo]
            ws[f"{col_con_igv}{row}"].value = round(
                monto_con_igv - vta_ctas_valor, 2
            )  # Restar VTA CTAS
            ws[f"{col_con_igv}{row}"].fill = fill_yellow

            valores_a_copiar = [ws[f"{col}{row}"].value for col in "CDEFGHIJKLMNOP"]

            valores_a_copiar.append(ws[f"{col_observacion}{row}"].value)

            for col_idx, valor in enumerate(valores_a_copiar, start=1):
                ws_equipos.cell(row=last_row_equipos, column=col_idx, value=valor)

            last_row_equipos += 1

            print(
                f"✅ Recibo {recibo}: {monto_con_igv} - {vta_ctas_valor} = {round(monto_con_igv - vta_ctas_valor, 2)}"
            )

    if count_no_sunat > 0:
        for row in range(2, ws.max_row + 1):
            con_igv_col_y = ws[f"{col_con_igv}{row}"].value
            no_sunat = ws[f"{col_no_sunat}{row}"].value
            num_telefono = ws[f"{col_telefono}{row}"].value
            fecha = ws[f"{col_fecha}{row}"].value

            if con_igv_col_y is not None and isinstance(no_sunat, (int, float)):
                igv = con_igv_col_y - no_sunat  # Calcular IGV
                sin_igv = round(igv / 1.18, 2)  # Calcular sin IGV
                igv_calculado = round(sin_igv * 0.18, 2)  # Recalcular IGV
                total_tlf = sin_igv + igv_calculado + no_sunat  # Calcular total
                fecha_dt = pd.to_datetime(fecha, format="%d/%m/%Y")

                # Asignar valores a las celdas
                ws[f"{col_igv}{row}"].value = igv
                ws[f"{col_sin_igv}{row}"].value = sin_igv
                ws[f"{col_igv}{row}"].value = igv_calculado
                ws[f"{col_tlf}{row}"].value = total_tlf

                ws[f"{col_plan}{row}"].value = round(con_igv_col_y, 2) == round(
                    total_tlf, 2
                )

                if ws[f"{col_plan}{row}"].value is False:
                    desde = con_igv_col_y - total_tlf
                    ws[f"{col_desde}{row}"].value = desde

                    ws[f"{col_igv}{row}"].value = igv_calculado + desde

                ws[f"{col_tlf}{row}"].value = num_telefono
                nueva_fecha_mes = fecha_dt - pd.DateOffset(months=1)
                nueva_fecha_dia = fecha_dt - pd.DateOffset(days=1)

                ws[f"{col_desde}{row}"].value = nueva_fecha_mes.strftime("%d/%m/%Y")
                ws[f"{col_hasta}{row}"].value = nueva_fecha_dia.strftime("%d/%m/%Y")

    else:
        print("No se realizaron cambios ya que NO SUNAT es 0 en todas las filas.")

    wb.save(file_path)

def mover_montos_cero(base_path, hoja_origen, hoja_destino, col_inicio, col_fin, columna_monto, columna_recibo, columna_observacion):
    wb = load_workbook(base_path)

    ws_origen = wb[hoja_origen]

    if hoja_destino not in wb.sheetnames:
        ws_destino = wb.create_sheet(hoja_destino)
    else:
        ws_destino = wb[hoja_destino]

    last_row_destino = ws_destino.max_row + 1 if ws_destino.max_row > 1 else 2

    # Identificar duplicados en la columna RECIBO
    recibo_count = defaultdict(int)

    for row in range(2, ws_origen.max_row + 1):
        recibo = ws_origen.cell(row=row, column=columna_recibo).value
        if recibo:
            recibo_count[recibo] += 1

    recibos_guardados = set()

    filas_a_eliminar = []  

    for row in range(2, ws_origen.max_row + 1):  
        monto = ws_origen.cell(row=row, column=columna_monto).value
        recibo = ws_origen.cell(row=row, column=columna_recibo).value

        observacion = None
        mover_fila = False

        if monto == 0 or monto is None:
            observacion = "Sin saldo en OAC"
            mover_fila = True

        elif recibo and recibo_count[recibo] > 1:
            if recibo in recibos_guardados:
                observacion = "Duplicidad"
                mover_fila = True
            else:
                recibos_guardados.add(recibo)

        if mover_fila:
            for col in range(col_inicio, col_fin + 1):
                ws_destino.cell(row=last_row_destino, column=col - col_inicio + 1, value=ws_origen.cell(row=row, column=col).value)
            
            ws_destino.cell(row=last_row_destino, column=columna_observacion, value=observacion)

            filas_a_eliminar.append(row)

            last_row_destino += 1

    for row in reversed(filas_a_eliminar):
        ws_origen.delete_rows(row)

    wb.save(base_path)
    wb.close()

    print(f"✅ {len(filas_a_eliminar)} filas movidas de '{hoja_origen}' a '{hoja_destino}' con observaciones.")


base_path = "AJUSTE PRUEBA2.xlsx"
consolidado_path = "CONSOLIDADO AJUSTE PRUEBA.xlsx"
sheets = pd.read_excel(base_path, sheet_name=None) 

marcar_recibos_repetidos(base_path, "BASE")
# Actualizar 'ATENDIDO' en hoja 'base'

actualizar_columna(
    base_path,  # Archivo donde se actualizará la columna
    consolidado_path,  # Archivo consolidado (diferente de base_path)
    "ATENDIDO",  # Hoja en consolidado
    "BASE",  # Hoja en base_path
    "RECIBO",  # Columna de búsqueda en ambas hojas
    "ATENDIDO",  # Columna a actualizar en BASE
    "FECHA ATENDIDO",  # Columna que se traerá desde atendido
)


# Actualizar 'COBRANZAS' en hoja 'base'

# actualizar_columna(
#     base_path,  # Archivo donde se actualizará la columna
#     consolidado_path,  # Archivo consolidado (diferente de base_path)
#     "COBRANZAS",  # Hoja en consolidado
#     "BASE",  # Hoja en base_path
#     "RECIBO",  # Columna de búsqueda en ambas hojas
#     "COBRANZAS",  # Columna a actualizar en BASE
#     "FECHA ATENDIDO",  # Columna que se traerá desde atendido
# )
filtrar_y_pegar_sb02(base_path, "BASE", "RECIBO", "SB02", "ID", 3, "F. EMISION RECIBO")

actualizar_columna_plan(
    sheets,
    base_path,  # Archivo base donde está SB02
    None,  # No hay consolidado externo
    "plan",  # Hoja donde se buscarán los datos
    "SB02",  # Hoja donde se actualizarán los datos
    "CUSTOMER_ID",  # Columna en SB02 (en 'plan' es CUSTOMER_ID)
    "ESTADO LINEA",  # Columna en SB02 donde se pegará el resultado
    "MOT_ESTADO",  # Columna en "plan" con la info a traer
)


actualizar_columna_plan(
    sheets,
    base_path,  # Archivo base donde está SB02
    None,  # No hay consolidado externo
    "oac",
    "SB02",
    "NRO_DOC",
    "ESTADO OAC",  # Columna en SB02 donde se pegará el resultado
    "GLOBAL_ATTRIBUTE11",
)

actualizar_columna(
    base_path,  # Archivo base donde está SB02
    None,  # No hay consolidado externo
    "oac",
    "SB02",
    "NRO_DOC",
    "MONTO OAC",  # Columna en SB02 donde se pegará el resultado
    "SALDO_PENDIENTE",
)

generar_tabla_import(base_path, "oac", "IMPORT SB02", "CUID", "SALDO_PENDIENTE")
generar_tabla_import(base_path, "SB02", "IMPORT SB02", "ID", "MONTO CON IGV")

actualizar_columna(
    base_path,  # Archivo base donde está SB02
    None,  # No hay consolidado externo
    "IMPORT SB02",
    "IMPORT SB02",
    "ID.1",
    "RECIBO",  # Columna en SB02 donde se pegará el resultado
    "RECIBO.1",
)
calcular_diferencia(base_path, "IMPORT SB02")

# actualizar_columna(
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "COBRANZAS",
#     "IMPORT SB02",
#     "ID",
#     "DIFERENCIA",  # Columna en SB02 donde se pegará el resultado
#     "OBSERVACION",
# )

# actualizar_columna(
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "VARIOS",
#     "IMPORT SB02",
#     "ID",
#     "DIFERENCIA",  # Columna en SB02 donde se pegará el resultado
#     "OBSERVACION",
# )

# actualizar_concepto(base_path, "det")

# crear_hoja_res_det2(base_path, "res det")

# actualizar_columna(
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "res det",
#     "SB02",
#     "CUSTOMER_ID",
#     "NO SUNAT",  # Columna en SB02 donde se pegará el resultado
#     "NETFLIX",
# )

# actualizar_con_igv(base_path, "SB02")

# actualizar_columna(
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "plan",
#     "SB02",
#     "CUSTOMER_ID",
#     "PLAN",  # Columna en SB02 donde se pegará el resultado
#     "PLAN",
# )

# filtrar_y_pegar_sb01(base_path, "BASE", "RECIBO", "SB01", "ID", 1, "F. EMISION RECIBO")

# actualizar_columna_plan(
#     sheets,
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "plan+",  # Hoja donde se buscarán los datos
#     "SB01",  # Hoja donde se actualizarán los datos
#     "CUSTOMER_ID",  # Columna en SB02 (en 'plan' es CUSTOMER_ID)
#     "ESTADO LINEA",  # Columna en SB02 donde se pegará el resultado
#     "MOT_ESTADO",  # Columna en "plan" con la info a traer
# )

# actualizar_columna_plan(
#     sheets,
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "oac+",
#     "SB01",
#     "NRO_DOC",
#     "ESTADO OAC",  # Columna en SB02 donde se pegará el resultado
#     "GLOBAL_ATTRIBUTE11",
# )

# actualizar_columna(
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "oac+",
#     "SB01",
#     "NRO_DOC",
#     "MONTO OAC",  # Columna en SB02 donde se pegará el resultado
#     "SALDO_PENDIENTE",
# )

# mover_montos_cero(
#     base_path, 
#     "SB01",
#     "VARIOS",
#     1,
#     14,
#     18,
#     11,
#     15
# )

# generar_tabla_import(base_path, "oac+", "IMPORT SB01", "CUID", "SALDO_PENDIENTE")
# generar_tabla_import(base_path, "SB01", "IMPORT SB01", "ID", "MONTO CON IGV")

# actualizar_columna(
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "IMPORT SB01",
#     "IMPORT SB01",
#     "ID.1",
#     "RECIBO",  # Columna en SB02 donde se pegará el resultado
#     "RECIBO.1",
# )

# calcular_diferencia(base_path, "IMPORT SB01")

# actualizar_columna(
#     base_path,  # Archivo base donde está SB02
#     None,  # No hay consolidado externo
#     "COBRANZAS",
#     "IMPORT SB01",
#     "ID",
#     "DIFERENCIA",  # Columna en SB02 donde se pegará el resultado
#     "OBSERVACION",
# )





