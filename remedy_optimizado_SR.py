import pandas as pd
import mysql.connector
from datetime import datetime
import os
# ==============================
# 📌 CONEXIÓN MYSQL
# ==============================
conexion = mysql.connector.connect(
    host='XXX.XX.XXX.X',
    user='XXXXXXXXXX',
    password='XXXXXXXXXXXXXX',
    database='XXXXXXXX',
    charset='XXXXXXX'
)
cursor = conexion.cursor()

# ==============================
# 📌 LEER EXCEL
# ==============================

def obtenerRutaExcelRemedy():
    archivo = "REGISTRO DE INCIDENCIAS REMEDYS 3.xlsx"

    rutaOneDrive = (
        os.getenv('OneDrive') or 
        os.getenv('OneDriveConsumer') or 
        os.getenv('OneDrive - Integratel Perú')
    )

    # 🔹 1. Buscar en OneDrive estándar
    if rutaOneDrive:
        posibles_rutas = [
            f"{rutaOneDrive}//DATA_COE//Remedys_Jira",
            f"{rutaOneDrive}//Remedys_Jira",
        ]

        for ruta in posibles_rutas:
            ruta_completa = os.path.join(ruta, archivo)
            if os.path.exists(ruta_completa):
                return ruta_completa

    # 🔹 2. Buscar en carpeta del usuario
    home = os.path.expanduser("~")

    posibles_rutas_home = [
        f"{home}//OneDrive - Integratel Perú//DATA_COE//Remedys_Jira",
        f"{home}//OneDrive - Integratel Perú//Remedys_Jira",
    ]

    for ruta in posibles_rutas_home:
        ruta_completa = os.path.join(ruta, archivo)
        if os.path.exists(ruta_completa):
            return ruta_completa

    # ❌ Si no encuentra nada
    raise FileNotFoundError("❌ No se encontró el archivo de Excel")

ruta_excel = obtenerRutaExcelRemedy()

#ruta_excel = r"C:/Users/amillanp/OneDrive - Integratel Perú/Remedys_Jira/REGISTRO DE INCIDENCIAS REMEDYS 3.xlsx"
df = pd.read_excel(ruta_excel)

df.columns = df.columns.str.strip()
print(ruta_excel)
# ==============================
# 📌 FILTRAR POR HOY
# ==============================
df['Hora de finalización'] = pd.to_datetime(df['Hora de finalización'], errors='coerce')

hoy = datetime.now().date()

df_hoy = df[df['Hora de finalización'].dt.date == hoy].copy()

print(f"📥 Registros de hoy: {len(df_hoy)}")

# ==============================
# 🧹 LIMPIAR COMILLAS "
# ==============================
for col in df_hoy.select_dtypes(include='object').columns:
    df_hoy[col] = df_hoy[col].astype(str).str.replace('"', '', regex=False).str.strip()

# ==============================
# 🔄 MAPEO DE COLUMNAS
# ==============================
df_hoy['Hora de inicio'] = pd.to_datetime(df_hoy['Hora de inicio'], errors='coerce')

df_hoy = df_hoy.rename(columns={
    'Hora de inicio': 'Hora_inicio',
    'Hora de finalización': 'Hora_finalización',
    'Correo electrónico': 'Correo_1',
    'CORREO': 'CORREO_2'
})

# ==============================
# 📅 FORMATO FECHAS
# ==============================
df_hoy['Hora_inicio'] = df_hoy['Hora_inicio'].dt.strftime('%Y-%m-%d %H:%M:%S')
df_hoy['Hora_finalización'] = df_hoy['Hora_finalización'].dt.strftime('%Y-%m-%d %H:%M:%S')

# 👉 fecha_ini SOLO FECHA (como tú pediste)
df_hoy['fecha_ini'] = pd.to_datetime(df_hoy['Hora_inicio'], errors='coerce').dt.date

# ==============================
# 📌 SELECCIONAR COLUMNAS MYSQL
# ==============================
df_hoy = df_hoy[
    [
        'Hora_inicio',
        'Hora_finalización',
        'Correo_1',
        'Nombre',
        'fecha_ini',
        'Language',
        'COD_AVERIA_(INC)',
        'ORDEN_TOA',
        'TICKET_REMEDY_JIRA',
        'CORREO_2'
    ]
]

# ==============================
# 🧼 LIMPIEZA FINAL (VACÍOS = " ")
# ==============================
df_hoy = df_hoy.fillna(' ')

for col in df_hoy.columns:
    df_hoy[col] = df_hoy[col].astype(str).str.strip()

# ==============================
# 🗑️ DELETE EN MYSQL (HOY)
# ==============================
delete_sql = """
DELETE FROM tabla
WHERE DATE(Hora_finalización) = %s
"""

cursor.execute(delete_sql, (hoy,))
conexion.commit()

print(f"🗑️ Filas eliminadas: {cursor.rowcount}")

# ==============================
# 📥 INSERT
# ==============================
columnas = df_hoy.columns.tolist()
columnas_sql = ", ".join([f"`{col}`" for col in columnas])
placeholders = ", ".join(["%s"] * len(columnas))

sql_insert = f"""
INSERT INTO tabla ({columnas_sql})
VALUES ({placeholders})
"""

valores = [tuple(x) for x in df_hoy.to_numpy()]

cursor.executemany(sql_insert, valores)
conexion.commit()

print(f"✅ Filas insertadas: {cursor.rowcount}")

# ==============================
# 🔒 CIERRE
# ==============================
cursor.close()
conexion.close()