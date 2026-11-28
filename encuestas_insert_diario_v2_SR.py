import pandas as pd
import time
import mysql.connector
import warnings
import glob
import os

from datetime import datetime, timedelta

max_retries = 3
hoy = datetime.now().date()
hace_3_dias = hoy - timedelta(days=3) #Este campo se modifica en caso se segun el ultimo dia que se corrio

print("Hoy:", hoy)
print("Desde:", hace_3_dias)

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# =========================
# 1. CONFIGURACIÓN
# =========================
ruta_carpeta = r"C:\Python\Encuesta\nueva_tabla\hoy"

archivos = glob.glob(os.path.join(ruta_carpeta, "*.xlsx"))

conexion = mysql.connector.connect(
    host='XXX.XX.XXX.X',
    user='XXXXXXXXXX',
    password='XXXXXXXXXXXXXX',
    database='XXXXXXXX',
    charset='XXXXXXX'
)

cursor = conexion.cursor()

# 🔥 DELETE SOLO UNA VEZ (ANTES DEL LOOP)
delete_query = """
DELETE FROM TABLA
WHERE DATE(Presentado_el) >= %s AND DATE(Presentado_el) <= %s
"""

cursor.execute(delete_query, (hace_3_dias, hoy))
filas_eliminadas = cursor.rowcount
print(f"🧹 Eliminado desde {hace_3_dias} hasta {hoy}")
print(f"🗑️ Filas eliminadas: {filas_eliminadas}")

query = """
INSERT INTO TABLA (
    Nombre_cuestionario,
    ID_respuesta,
    P1_Recomendacion,
    P3_Solucion,
    P2_Persona_que_atendio,
    P5_CES,
    P4_Satisfaccion_General,
    ID_Negocio_1,
    Numero_usuario,
    Presentado_el
) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
"""

chunk_size = 1000
total_insertadas = 0

# =========================
# 2. PROCESAR ARCHIVOS
# =========================
for ruta_archivo in archivos:

    print(f"\n📂 Procesando: {os.path.basename(ruta_archivo)}")

    df = pd.read_excel(ruta_archivo, dtype=str)

    # LIMPIAR COLUMNAS
    df.columns = (
        df.columns
        .str.strip()
        .str.replace('\xa0', ' ', regex=False)
    )

    # RENOMBRAR
    df = df.rename(columns={
        "Nombre del cuestionario": "Nombre_cuestionario",
        "ID de respuesta": "ID_respuesta",
        "P1 Recomendación": "P1_Recomendacion",
        "P3 Solución": "P3_Solucion",
        "P2 Persona que atendió": "P2_Persona_que_atendio",
        "P5 CES": "P5_CES",
        "P4 Satisfacción General": "P4_Satisfaccion_General",
        "ID de Negocio 1": "ID_Negocio_1",
        "Número de usuario": "Numero_usuario",
        "Presentado el": "Presentado_el"
    })

    # 🔍 Validación básica
    if df.empty:
        print("⚠️ Archivo vacío, se omite")
        continue

    # =========================
    # 3. LIMPIEZA
    # =========================
    columnas_int = [
        "P1_Recomendación",
        "P3_Solución",
        "P2_Persona_que_atendió",
        "P5_CES",
        "P4_Satisfacción_General"
    ]

    for col in columnas_int:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    if "Presentado_el" in df.columns:
        df["Presentado_el"] = pd.to_datetime(df["Presentado_el"], errors='coerce')

    # 🔍 Mostrar rango de fechas del Excel (antes del filtro)
    fecha_min = df["Presentado_el"].min()
    fecha_max = df["Presentado_el"].max()

    print("📅 Rango en archivo:")
    print(f"   ➤ Más antigua: {fecha_min.strftime('%Y-%m-%d %H:%M:%S') if pd.notnull(fecha_min) else 'N/A'}")
    print(f"   ➤ Más reciente: {fecha_max.strftime('%Y-%m-%d %H:%M:%S') if pd.notnull(fecha_max) else 'N/A'}")

    # 🔥 FILTRAR últimos 3 días + hoy
    df = df[
        (df["Presentado_el"].dt.date >= hace_3_dias) &
        (df["Presentado_el"].dt.date <= hoy)
    ]

    # Validar si quedó vacío
    if df.empty:
        print("⚠️ No hay datos en el rango de fechas")
        continue
    
    print("📊 Rango DESPUÉS del filtro:")
    print(df["Presentado_el"].dt.date.value_counts().sort_index())
    
    df = df.replace(r'^\s*$', None, regex=True)
    df = df.astype(object).where(pd.notnull(df), None)


    print("Valores problemáticos:")
    for fila in df.values.tolist():
        if any(str(x).lower() == 'nan' for x in fila):
            print("❌ Aún hay nan:", fila)
            break
    else:
        print("✅ No hay nan, todo limpio")
    # =========================
    # 4. INSERT
    # =========================
    data = df.values.tolist()

    if len(data) == 0:
        print("⚠️ Sin datos después de limpiar")
        continue

    for i in range(0, len(data), chunk_size):
        chunk = data[i:i + chunk_size]
        cursor.executemany(query, chunk)

    print(f"✅ Insertadas: {len(data)} filas")
    total_insertadas += len(data)

# =========================
# 5. FINALIZAR
# =========================
conexion.commit()
print(f"\n🔥 TOTAL INSERTADO: {total_insertadas}")
ruta_sql = r"C:\Python\Encuesta\nueva_tabla\actualizar_campos.sql"

with open(ruta_sql, "r", encoding="utf-8") as f:
    update_query = f.read()

for intento in range(max_retries):
    try:
        cursor.execute(update_query, (hace_3_dias,))
        conexion.commit()
        break
    except mysql.connector.errors.InternalError as e:
        if e.errno == 1213:
            print(f"Deadlock detectado, reintentando ({intento+1})...")
            time.sleep(2)
        else:
            raise

print(f"🔄 Filas actualizadas: {cursor.rowcount}")
print("✅ Proceso completo terminado")

cursor.close()
conexion.close()

print("✅ Carga completada correctamente ✅")