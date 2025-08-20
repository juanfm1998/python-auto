import pandas as pd
from tqdm import tqdm
import os
import math


def generar_nombre_salida(nombre_entrada, parte, numero_registros):
    # Separar las partes del nombre del archivo
    partes = nombre_entrada.split("_")

    # Obtener el ciclo (por ejemplo, "C1103" o "C1104")
    ciclo = partes[1]

    ciclo_formateado = f"C0{ciclo[2:]}25"  # Cambia "C1103" a "C031125", por ejemplo

    seccion = partes[2]  # La parte que contiene "02" en "02_PAGA_LO_MISMO"

    if "02_PAGA_LO_MISMO" in nombre_entrada or "01_PAGA_LO_MISMO" in nombre_entrada:
        # Obtener el nombre de la sección abreviado (por ejemplo, "PAGA_LO_MISMO" a "PMISMO")
        nombre_seccion = partes[5].split(
            "_"
        )  # Divide "PAGA_LO_MISMO" en ["PAGA", "LO", "MISMO"]

        nombre_final = (
            f"P{nombre_seccion[0].upper()}{seccion[1:2]}"  # Por ejemplo, "PMISMO2"
        )

        # Obtener el número final (por ejemplo, "8353" en "8353.jn")
        numero_final = partes[6].split(".")[0]  # Toma "8353" de "8353.jn"

    elif "NEGA" in nombre_entrada:
        nombre_seccion = partes[4].split("_")
        nombre_final = nombre_seccion[0][:4]
        numero_final = partes[5].split(".")[0]

    elif any(
        keyword in nombre_entrada
        for keyword in [
            "SVA",
            "NORTON",
            "ALTA",
            "RECONEXION",
            "DOWNGRADE",
            "UPGRADE",
            "OTROS",
        ]
    ):
        nombre_seccion = partes[3].split("_")
        nombre_final = nombre_seccion[0]
        if "SVA" in nombre_entrada or "ALTA" in nombre_entrada:
            numero_final = partes[5].split(".")[0]
        else:
            numero_final = partes[4].split(".")[0]

    nombre_salida = f"ONE-{ciclo_formateado}-{nombre_final}-{numero_final}.csv"
    return nombre_salida


def procesar_archivo(ruta_archivo, nombre_entrada):
    try:
        with open(ruta_archivo, "r", encoding="latin-1") as archivo:
            # Mostrar progreso al leer línea por línea
            contenido = []
            for line in tqdm(archivo, desc="Cargando archivo", unit="línea"):
                contenido.append(line.strip())
    except UnicodeDecodeError as e:
        print(f"Error de decodificación: {e}")

    print("Procesando datos...")
    df = pd.DataFrame(
        [line.strip().split("|") for line in contenido[1:]],
        columns=contenido[0].strip().split("|"),
    )
    print("df ", df.columns)

    df["Item"] = range(1, len(df) + 1)

    print("Eliminando columnas A hasta D...")
    df = df.drop(df.columns[:4], axis=1)

    print("Reemplazando espacios en blanco en la columna C (CORREO)...")
    if "Correo" in df.columns:
        # df["Correo"] = df["Correo"].str.replace(" ", "", regex=False)
        df.iloc[:, 2] = df.iloc[:, 2].str.replace(r"[\s\u00A0]+", "", regex=True)

    print("Reemplazando espacios en blanco en la columna E (NOMBRE)...")
    if "Nombre" in df.columns:
        df.iloc[:, 5] = df.iloc[:, 5].str.replace(",", " ", regex=False)

    print("Eliminando columnas L hasta AV...")
    df = df.drop(df.columns[11:48], axis=1)

    print("Modificando formato de la columna Fecha Vencimiento...")
    if "Fecha_Vencimiento" in df.columns:
        df["Fecha_Vencimiento"] = df["Fecha_Vencimiento"].astype(str)

    # Definir un diccionario de meses
    meses = {
        "ENE": "Ene",
        "FEB": "Feb",
        "MAR": "Mar",
        "ABR": "Abr",
        "MAY": "May",
        "JUN": "Jun",
        "JUL": "Jul",
        "AGO": "Ago",
        "SEP": "Sep",
        "OCT": "Oct",
        "NOV": "Nov",
        "DIC": "Dic",
    }

    for mes_largo, mes_corto in meses.items():
        df.iloc[:, 6] = df.iloc[:, 6].str.replace(mes_largo, mes_corto, regex=False)

    df.iloc[:, 6] = df.iloc[:, 6].str.replace(
        r"(\d{2})/([A-Z][a-z]{2})/\d{4}",  # Expresión para día/mes/año
        r"\1/\2",  # Formato deseado: día/mes
        regex=True,
    )

    print("nombre_salida ", nombre_entrada)
    if "01_PAGA_LO_MISMO" in nombre_entrada:
        limite = 100000  # Límite de registros por archivo
        total_registros = len(df)
        partes = math.ceil(total_registros / limite)
        print("partes ", partes)

        for parte in range(1, partes + 1):
            inicio = (parte - 1) * limite
            fin = min(parte * limite, total_registros)
            df_parcial = df.iloc[inicio:fin]
            nombre_salida = generar_nombre_salida(
                nombre_entrada, parte, len(df_parcial)
            )
            # df_parcial.to_csv(nombre_entrada, index=False, encoding="utf-8-sig")
            print(f"Archivo generado: {nombre_salida}")
    else:
        # Generar un único archivo si no es "01_PAGA_LO_MISMO"
        nombre_salida = generar_nombre_salida(nombre_entrada, 1, len(df))
        # df.to_csv(nombre_entrada, index=False, encoding="utf-8-sig")
        print(f"Archivo generado: {nombre_salida}")

    if "01_PAGA_LO_MISMO" in ruta_archivo.upper():
        columnas_a_formatear = ["Monto_Pagar", "MONTO_PLAN_CF", "MONTO_DCTO"]
    elif "02_PAGA_LO_MISMO" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "MONTO_EQUIPO",
            "MONTO_DCTO",
        ]
    elif "NEGA" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "MONTO_EQUIPO",
            "MONTO_DCTO",
        ]
    elif "SVA" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "MONTO_INT",
            "MONTO_SVA",
            "MONTO_DCTO",
        ]
    elif "NORTON" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "MONTO_SVA",
            "MONTO_DCTO",
        ]
    elif "ALTA" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "MONTO_EQUIPO",
            "MONTO_DCTO",
            "MONTO_P",
        ]
    elif "RECONEXION" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "COBRO_RX",
            "MONTO_EQUIPO",
            "MONTO_DCTO",
            "MONTO_P",
        ]
    elif "DOWN" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "MONTO_PLAN_ANT",
            "MONTO_DCTO",
            "MONTO_P",
        ]
    elif "UP" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "MONTO_PLAN_ANT",
            "MONTO_DCTO",
            "MONTO_P",
        ]
    elif "OTROS" in ruta_archivo.upper():
        columnas_a_formatear = [
            "Monto_Pagar",
            "MONTO_PLAN_CF",
            "COBRO_RX",
            "MONTO_EQUIPO",
            "MONTO_DCTO",
            "MONTO_ADICIONALES",
        ]
    else:
        columnas_a_formatear = []

    print("columnas_a_formatear ", columnas_a_formatear)

    for columna in columnas_a_formatear:
        if columna in df.columns:
            filas_antes = len(df)
            df = df[df[columna].notna() & (df[columna].astype(str).str.strip() != "")]
            filas_despues = len(df)
            print(
                f"Filtradas {filas_antes - filas_despues} filas vacías en la columna '{columna}'."
            )

    if "Item" in df.columns:
        df["Item"] = range(1, len(df) + 1)

    for columna in columnas_a_formatear:
        if columna in df.columns:
            print(f"Formateando columna {columna} como numérica...")
            df[columna] = df[columna].str.replace(
                ",", "", regex=False
            )  # Eliminar separadores de miles
            df[columna] = df[columna].str.replace(
                " ", "", regex=False
            )  # Eliminar espacios
            df[columna] = pd.to_numeric(df[columna], errors="coerce").round(2)
            df[columna] = df[columna].apply(lambda x: f"{x:.2f}")

    print("Valores modificados de Monto_Pagar:")
    print(df["Monto_Pagar"].head())

    print("Valores modificados de MONTO_PLAN_CF:")
    print(df["MONTO_PLAN_CF"].head())

    print(f"Guardando el archivo como {nombre_salida}...")
    df.to_csv(nombre_salida, index=False, sep=";", encoding="utf-8-sig")


directorio_actual = os.getcwd()
archivos_entrada = [f for f in os.listdir(directorio_actual) if f.endswith(".jn")]

for archivo_entrada in archivos_entrada:
    ruta_completa = os.path.join(directorio_actual, archivo_entrada)
    # nombre_salida = generar_nombre_salida(archivo_entrada)
    procesar_archivo(ruta_completa, archivo_entrada)

print("Procesamiento completado.")
