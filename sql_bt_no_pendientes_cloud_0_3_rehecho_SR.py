import pandas as pd
import re
import csv
import pymysql
import datetime

ruta_csv_xl= r"C:\Python\limpieza\Base_Total_Trouble_Tickets_No_pendientes_0_3.csv"
conexion = pymysql.connect(
    host='XXX.XX.XXX.X',
    user='XXXXXXXXXX',
    password='XXXXXXXXXXXXXX',
    database='XXXXXXXX',
    charset='XXXXXXX'
)

cursor = conexion.cursor()
MAX_COLUMNAS = 190

def inicia_con_inc(linea):
    return re.search(r'INC\d{6,}', linea) is not None


def reconstruir_csv_final(ruta_csv):

    filas_reconstruidas = []
    buffer = ""
    header = None

    with open(ruta_csv, "r", encoding="utf-8", errors="ignore") as f:
        
        for i, linea in enumerate(f):
            linea = linea.rstrip("\n")

            if not linea.strip():
                continue

            # detectar header
            if header is None and "Incident Number" in linea:
                header = linea
                continue

            # reconstrucción tipo INC
            if inicia_con_inc(linea):
                if buffer:
                    filas_reconstruidas.append(buffer)
                buffer = linea
            else:
                buffer += " " + linea

        if buffer:
            filas_reconstruidas.append(buffer)

    print(f"Filas reconstruidas: {len(filas_reconstruidas)}")

    if not header:
        raise ValueError("No se encontró el encabezado")

    # 🔥 parsear header correctamente
    columnas = next(csv.reader([header], delimiter="|", quotechar='"'))

    filas_finales = []

    errores = 0

    for fila in filas_reconstruidas:
        try:
            parsed = next(csv.reader([fila], delimiter="|", quotechar='"'))
        except:
            errores += 1
            continue

        # normalizar columnas
        parsed = parsed[:MAX_COLUMNAS] + [""] * max(0, MAX_COLUMNAS - len(parsed))

        filas_finales.append([x.strip() for x in parsed])

    print(f"Filas válidas: {len(filas_finales)}")
    print(f"Filas con error: {errores}")

    # detectar el máximo número de columnas REAL
    max_cols = max(len(f) for f in filas_finales)

    print("Columnas reales detectadas:", max_cols)

    # ajustar TODAS las filas al mismo tamaño
    filas_finales = [f[:max_cols] + [""] * (max_cols - len(f)) for f in filas_finales]

    # arreglar header también
    columnas = columnas[:max_cols] + [f"extra_{i}" for i in range(len(columnas), max_cols)]

    df = pd.DataFrame(filas_finales, columns=columnas)

    return df

df = reconstruir_csv_final(ruta_csv_xl)# aqui pone el nombre del csv
df.to_excel("salida_limpia_2.xlsx", index=False)

columnas = df.columns.tolist()
columnas_str = ", ".join([f"`{col}`" for col in columnas])

fecha_archivo = datetime.date.today()

placeholders = ", ".join(["%s"] * len(columnas))

query = f"""
INSERT INTO tabla ({columnas_str}, `fecha_carga_archivo`)
VALUES ({placeholders}, %s)
"""
# 🔥 preparar datos desde el dataframe
data = [
    tuple(row) + (fecha_archivo,)
    for row in df.itertuples(index=False, name=None)
]

print(f"Insertando {len(data)} filas...")

# 🔥 insertar en bloques (MUY IMPORTANTE)
chunk_size = 1000

for i in range(0, len(data), chunk_size):
    cursor.executemany(query, data[i:i+chunk_size])
    conexion.commit()
    print(f"Insertadas {i + len(data[i:i+chunk_size])} filas")

cursor.close()
conexion.close()

