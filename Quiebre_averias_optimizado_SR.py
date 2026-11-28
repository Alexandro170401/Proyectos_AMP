#Correr el codigo en CMD o en el visual estudio abriendo el folder donde esta el codigo de python
import pandas as pd
import mysql.connector
import re
from datetime import datetime
from datetime import datetime, timedelta
import csv
import os
import time
from ftplib import FTP
import sys

# 📁 Carpeta destino (AJUSTA ESTA RUTA)
carpeta_revision = r"C:\Python\Unificado_completo"
carpeta_salida = r"C:\Python\Unificado_completo\Archivos_generados"

# 🔹 1. Conectar a MySQL
conexion = mysql.connector.connect(
    host='XXX.XX.XXX.X',
    user='XXXXXXXXXX',
    password='XXXXXXXXXXXXXX',
    database='XXXXXXXX',
    charset='XXXXXXX'
)

cursor = conexion.cursor(dictionary=True)

# 🔹 2. Leer Excel
# 🔹 Carpeta donde están los archivos
carpeta = r"C:\Python\averias_mensaje" 

# 🔹 Fecha de hoy en formato del archivo (MM-DD-YYYY)
hoy = datetime.now().strftime("%m-%d-%Y")

# 🔹 Expresión regular para capturar fecha y hora
patron = re.compile(r"Reporte QUIEBRES AVERIAS RDC (\d{2}-\d{2}-\d{4}) (\d{1,2}-\d{2}-\d{1,2})\.xlsx")

archivos_validos = []

# 🔹 Buscar archivos en la carpeta
for archivo in os.listdir(carpeta):
    match = patron.match(archivo)
    
    if match:
        fecha_str = match.group(1)
        hora_str = match.group(2)

        # 🔹 Filtrar solo los de hoy
        if fecha_str == hoy:
            # Convertir a datetime para comparar
            fecha_hora = datetime.strptime(f"{fecha_str} {hora_str}", "%m-%d-%Y %H-%M-%S")
            
            archivos_validos.append((archivo, fecha_hora))

# 🔹 Validar si encontró archivos
if not archivos_validos:
    
    print("❌ No se encontró ninguno archivo a la fecha actual")
    sys.exit()
    
else:
    
    # 🔹 Ordenar por fecha (el más reciente primero)
    archivos_validos.sort(key=lambda x: x[1], reverse=True)

    archivo_final = archivos_validos[0][0]
    ruta_completa = os.path.join(carpeta, archivo_final)
    print("   ")
    print(f"✅ Archivo seleccionado: {archivo_final}")
    print("   ")
        
    # 🔹 Leer Excel
    df = pd.read_excel(ruta_completa)

# 🔥 COPIA RAW
df_raw = df.copy()

# =========================================================
# 🔹 1. FORMATEAR FECHA
# =========================================================
df_raw["Work Log Date"] = pd.to_datetime(
    df_raw["Work Log Date"],
    format="%d/%m/%Y, %I:%M:%S %p",
    errors="coerce"
)

# =========================================================
# 🔹 2. TABLA FILTRADA
# =========================================================
df_filtrado = df_raw[
    df_raw["Detailed Description"].str.contains(
        "motivo de transferencia",
        case=False,
        na=False
    )
].copy()

print("📊 Registros después del filtro de motivo:", len(df_filtrado))
print("   ")

# =========================================================
# 🔹 3. ORDENAR
# =========================================================
df_filtrado = df_filtrado.sort_values(
    by=["Incident Number", "Work Log Date"],
    ascending=[True, False]
)

# =========================================================
# 🔹 4. AGRUPAR
# =========================================================
df_grouped = df_filtrado.drop_duplicates(
    subset=["Incident Number"],
    keep="first"
).copy()
print("📊 Registros después de agrupar:", len(df_grouped))
print("   ")

# =========================================================
# 🔹 NORMALIZACIÓN
# =========================================================

df_grouped["Incident Number"] = df_grouped["Incident Number"].astype(str).str.strip()

df_grouped["Detailed Description"] = df_grouped["Detailed Description"].astype(str).str.strip()

df_grouped["Detailed Description"] = df_grouped["Detailed Description"].str.upper()

filtro = df_grouped["Detailed Description"].str.contains(
    "ZONA PELIGROSA|TRABAJOS MUNICIPALES",
    case=False,
    na=False
)

df_grouped = df_grouped[filtro]

print("📊 Filas filtradas por ZONA PELIGROSA o TRABAJOS MUNICIPALES (nueva manera):", len(df_grouped))
print("   ")

df_grouped = df_grouped.rename(columns={'SERVICEID_CRM__c': 'SERVICEID_CRM__c_analisis'})
#df_grouped = df_grouped.drop(columns=['SERVICEID_CRM__c'], errors='ignore')

df_para_cruce = df_grouped.copy()

# 🔹 4. Preparar columna clave
df_para_cruce["Incident Number"] = df_para_cruce["Incident Number"].astype(str)
#print(df_para_cruce.info())
# 🔹 5. Traer solo lo necesario (optimizado)
incidentes = df_para_cruce["Incident Number"].unique().tolist()

#########

if not incidentes:
    print("⚠️ No hay incidentes para cruzar")
    print("   ")
    sys.exit()
else:
    incidentes_str = ",".join([f"'{i}'" for i in incidentes])

    query = f"""
    SELECT incident_number, 
    est_orig,
    servicioAfectado,
    SERVICEID_CRM__c,
    currentProductOffers_OMS__c,
    CFS_ACCESS_ID_NIL__c
    FROM tabla
    WHERE est_orig = 'PEN'
    AND incident_number IN ({incidentes_str})
    """

    cursor.execute(query)
    df_mysql = pd.DataFrame(cursor.fetchall())

    print("📊 Filas traídas de tabla de registradas MySQL:", len(df_mysql))
    print("   ")

    if df_mysql.empty:
        print("⚠️ No hubo Pendiente que coincidan")
        print("   ")
        sys.exit()
    else:
        df_mysql["incident_number"] = df_mysql["incident_number"].astype(str)

        # 🔹 6. Cruce
        df_cruce = df_para_cruce.merge(
            df_mysql,
            left_on="Incident Number",
            right_on="incident_number",
            how="inner"
        )
        print("📊 Filas cruzadas con la tabla de registradas(match):", len(df_cruce))
        print("   ")
        #df_cruce.to_excel("filtrado.xlsx", index=False)
        #print(df_cruce.info())

        # 🔹 7. Seleccionar y ordenar columnas finales
        df_final = df_cruce[[
            "Incident Number",
            "servicioAfectado",
            "SERVICEID_CRM__c",
            "currentProductOffers_OMS__c",
            "CFS_ACCESS_ID_NIL__c",
            "Detailed Description"
        ]]

        # 🔹 8. Renombrar columna
        df_final = df_final.rename(columns={
            "Incident Number": "Incident_Number"
        })        
        df_final = df_final.rename(columns={
            "Detailed Description": "Detailed_Description"
        })

# 🔹 Agregar columnas con valores fijos
df_final["SOLICITANTE"] = "POOL LEON"
df_final["AREA_SOLICITANTE"] = "STC"

#Columna 1 añadida
def mapear_mensaje(texto):
    if pd.isna(texto):
        return None

    texto = texto.upper()

    if "TRABAJOS MUNICIPALES" in texto:
        return "Corte de cable por ordenanza municipal"
    elif "ZONA PELIGROSA" in texto:
        return "Zona peligrosa"

    return None

df_final["DESCRIPCION_MENSAJE"] = df_final["Detailed_Description"].apply(mapear_mensaje)

#Columna 2 y 3 añadidos
#Obtener fechas
hoy = datetime.today()
manana = hoy + timedelta(days=1)

# 🔹 Formatear fechas
fecha_inicio = hoy.strftime("%d-%m-%Y")
fecha_fin = manana.strftime("%d-%m-%Y")

# 🔹 Agregar columnas al DataFrame
df_final["FECHA_INICIO_PUBLICACION"] = fecha_inicio
df_final["FECHA_FIN_PUBLICACION"] = fecha_fin

#columna 4 añadida "Telefono"

# 🔹 1. NORMALIZAR SERVICIOS (una sola vez)
def normalizar_servicio(texto):
    if pd.isna(texto):
        return ""
    texto = texto.lower()
    texto = re.sub(r'\bvoz\b', 'voice', texto)
    texto = re.sub(r'\bint\b', 'internet', texto)
    return texto

df_final["NcurrentProductOffers_OMS__c"] = df_final["currentProductOffers_OMS__c"].apply(normalizar_servicio)

# 🔹 2. LIMPIAR IDS
df_final["CFS_ACCESS_ID_NIL__c"] = df_final["CFS_ACCESS_ID_NIL__c"].astype(str).str.strip()
df_final["SERVICEID_CRM__c"] = df_final["SERVICEID_CRM__c"].astype(str).str.strip()

# 🔹 3. QUERY ÚNICO (más eficiente)
ids_acceso = df_final["CFS_ACCESS_ID_NIL__c"].replace("nan","").replace("",None).dropna().unique().tolist()
ids_service = df_final["SERVICEID_CRM__c"].dropna().unique().tolist()

ids_all = list(set(ids_acceso + ids_service))

ids_str = ",".join([f"'{x}'" for x in ids_all])

query = f"""
SELECT 
    ACCESO_ID_REDHFC,
    nombres,
    apellidos,
    int_service_id, 
    tv_service_id, 
    telefono
FROM tabla
WHERE 
    ACCESO_ID_REDHFC IN ({ids_str})
    OR int_service_id IN ({ids_str})
    OR tv_service_id IN ({ids_str})
    OR telefono IN ({ids_str})
"""

cursor.execute(query)
df_lineas = pd.DataFrame(cursor.fetchall())

# 🔹 4. CREAR MATCH UNIVERSAL (sin 3 dataframes separados)
df_lineas_long = pd.concat([
    df_lineas.assign(match_value=df_lineas["ACCESO_ID_REDHFC"]),
    df_lineas.assign(match_value=df_lineas["int_service_id"]),
    df_lineas.assign(match_value=df_lineas["tv_service_id"]),
    df_lineas.assign(match_value=df_lineas["telefono"]),
], ignore_index=True)

df_lineas_long["match_value"] = df_lineas_long["match_value"].astype(str).str.strip()

# 🔹 5. CREAR COLUMNA DE CRUCE ÚNICA
df_final["match_value"] = df_final["CFS_ACCESS_ID_NIL__c"]

mask_vacio = df_final["match_value"].isin(["", "nan"])
df_final.loc[mask_vacio, "match_value"] = df_final["SERVICEID_CRM__c"]

# 🔹 6. MERGE ÚNICO
df_final = df_final.merge(
    df_lineas_long,
    on="match_value",
    how="left"
)

# 🔹 7. TELEFONO (SIN APPLY, MÁS RÁPIDO)
serv = df_final["NcurrentProductOffers_OMS__c"]

df_final["TELEFONO"] = None

mask_voice = serv.str.contains("voice", na=False)
mask_tv = serv.str.contains("tv", na=False)
mask_int = serv.str.contains("internet", na=False)

# prioridad correcta
df_final.loc[mask_voice, "TELEFONO"] = df_final["telefono"]
df_final.loc[~mask_voice & mask_tv, "TELEFONO"] = df_final["tv_service_id"]
df_final.loc[~mask_voice & ~mask_tv & mask_int, "TELEFONO"] = df_final["int_service_id"]

#columna 5 añadida "MENSAJE"

def obtener_mensaje(texto):
    if pd.isna(texto):
        return None

    texto = texto.upper()

    if "TRABAJOS MUNICIPALES" in texto:
        return "Le informamos que la afectación de su servicio fue ocasionada por trabajos municipales que dañaron parte de nuestra infraestructura. Nuestro equipo técnico ya se encuentra trabajando para restablecer el servicio lo antes posible. El tiempo de atención dependerá del nivel de afectación y las condiciones de acceso a la zona. Agradecemos su comprensión."

    elif "ZONA PELIGROSA" in texto:
        return "Hemos validado que actualmente la zona presenta restricciones que limitan el acceso de nuestro personal técnico. Por motivos de seguridad, la atención deberá ser programada una vez se cuente con las condiciones adecuadas para realizar los trabajos de manera segura y eficiente. Su caso se mantiene en seguimiento prioritario, y le estaremos informando oportunamente cualquier actualización relacionada con la atención. Agradecemos su comprensión y reiteramos nuestro compromiso de brindarle la asistencia necesaria."

    return None

df_final["MENSAJE"] = df_final["Detailed_Description"].apply(obtener_mensaje)

df_final.drop(columns=["NcurrentProductOffers_OMS__c", "match_value"], inplace=True, errors="ignore")
df_final = df_final.rename(columns={
"telefono": "telefono_service_id"
})

###############
columnas_exis = [
    "ACCESO_ID_REDHFC",
    "int_service_id",
    "tv_service_id",
    "telefono_service_id"
]

#df_final.to_excel("revision.xlsx", index=False)
df_final_revision = df_final.copy()
# =========================================================
# 🔹 VALIDAR REGISTROS SIN INFORMACIÓN DE SERVICIO
# =========================================================

# Identificar registros donde las 4 columnas están vacías
mask_sin_servicio = df_final[columnas_exis].isna().all(axis=1)

# Contar cuántos registros están en esta condición
cantidad_sin_servicio = mask_sin_servicio.sum()

print(
    f"⚠️ Registros sin información en las 4 columnas de servicio: "
    f"{cantidad_sin_servicio}"
)
print("   ")

# =========================================================
# 🔹 NUEVA CONDICIÓN PARA TELEFONO
# =========================================================

# Para los registros sin información de servicio,
# utilizar SERVICEID_CRM__c como valor de TELEFONO
df_final.loc[mask_sin_servicio, "TELEFONO"] = (
    df_final.loc[mask_sin_servicio, "SERVICEID_CRM__c"]
)

print(
    f"📱 Registros donde TELEFONO fue completado con SERVICEID_CRM__c: "
    f"{cantidad_sin_servicio}"
)
print("   ")
##############

query_existentes = "SELECT Incident_Number FROM tabla"
cursor.execute(query_existentes)

ids_existentes = set([row["Incident_Number"] for row in cursor.fetchall()])

df_final_filtrado_escaneo = df_final[~df_final["Incident_Number"].isin(ids_existentes)]

df_final_filtrado = df_final.copy()

# 🔹 query DELETE
query_delete = """
DELETE FROM tabla
WHERE FECHA_INICIO_PUBLICACION = DATE_FORMAT(CURDATE(), '%d-%m-%Y');
"""

#print(df_final.info())
print("📥Incdent_Number nuevos a insertar en historico:", len(df_final_filtrado_escaneo))
print("   ")

# 🔹 query INSERT
query_insert = """
INSERT INTO tabla (
Incident_Number, servicioAfectado, SERVICEID_CRM__c,
currentProductOffers_OMS__c, CFS_ACCESS_ID_NIL__c,
Detailed_Description, SOLICITANTE, AREA_SOLICITANTE,
DESCRIPCION_MENSAJE, FECHA_INICIO_PUBLICACION,
FECHA_FIN_PUBLICACION, ACCESO_ID_REDHFC,
nombres, apellidos, int_service_id,
tv_service_id, telefono_service_id,
TELEFONO, MENSAJE
)
VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
"""
df_final_filtrado = df_final_filtrado.astype(object).where(pd.notnull(df_final), None)
data = df_final_filtrado.values.tolist()

if data:  # solo si hay datos
    #cursor.execute(query_delete)
    cursor.executemany(query_insert, data)
    conexion.commit()
    print("📥Registros a insertados en historico:", len(df_final_filtrado))
    print("   ")

else:
    print("⚠️ No hay registros nuevos para insertar")
    print("   ")

# 📂 Crear carpeta si no existe
os.makedirs(carpeta_salida, exist_ok=True)

fecha_hoy_data = datetime.now().strftime("%d%m%Y")
# 📄 Nombre archivo con ruta completa
nombre_archivo = os.path.join(
    carpeta_salida,
    f"Reporte_Quiebre_Averias_RDC{fecha_hoy_data}.csv"
)
#nombre_archivo = f"Reporte_Quiebre_Averias_RDC.csv"


columnas_csv = [
"SOLICITANTE",
"AREA_SOLICITANTE",
"DESCRIPCION_MENSAJE",
"FECHA_INICIO_PUBLICACION",
"FECHA_FIN_PUBLICACION",
"TELEFONO",
"MENSAJE"
]

df_csv = df_final[columnas_csv].copy()

df_csv["FECHA_INICIO_PUBLICACION"] = pd.to_datetime(
    df_csv["FECHA_INICIO_PUBLICACION"],
    format="%d-%m-%Y",
    errors="coerce"
).dt.strftime("%d/%m/%Y")

df_csv["FECHA_FIN_PUBLICACION"] = pd.to_datetime(
    df_csv["FECHA_FIN_PUBLICACION"],
    format="%d-%m-%Y",
    errors="coerce"
).dt.strftime("%d/%m/%Y")

intentos = 0
max_intentos = 3    

intentos = 0
max_intentos = 3

while intentos < max_intentos:
    try:
        df_csv.to_csv(
        nombre_archivo,
        index=False,
        sep=";",                # separador real coma
        encoding="utf-8-sig",
        quoting=csv.QUOTE_NONE,  # ❗ quita comillas innecesarias
        escapechar="\\"
        )

        # 🔍 Validar que realmente existe y tiene tamaño
        if os.path.exists(nombre_archivo) and os.path.getsize(nombre_archivo) > 0:
            print(f"✅ Archivo generado correctamente: {nombre_archivo}")
            print("   ")
            break 
        
        else:
            print("⚠️ Archivo no válido, reintentando...")
            print("   ")

    except Exception as e:
        print(f"❌ Error: {e}")

    intentos += 1
    time.sleep(1)

if intentos == max_intentos:
    print("🚨 No se pudo generar el archivo correctamente")
    print("   ")

# 🔹 9. Resultado final

columnas_ver = [
    "Incident_Number",
    "servicioAfectado",
    "SERVICEID_CRM__c",
    "CFS_ACCESS_ID_NIL__c",
    "DESCRIPCION_MENSAJE",
    "ACCESO_ID_REDHFC",
    "nombres",
    "int_service_id",
    "tv_service_id",
    "telefono_service_id",
    "TELEFONO"
]

print("Filas finales:", len(df_final))
print("\n--- RESULTADO FINAL ---")
print(df_final[columnas_ver].head(20))
#print(df_final.info())
#df_final_revision.to_excel("revision.xlsx", index=False)
# =========================================================
# 🔹 CREAR COLUMNA estado_cliente
# =========================================================

columnas_servicio = [
    "ACCESO_ID_REDHFC",
    "int_service_id",
    "tv_service_id",
    "telefono_service_id"
]

mask_sin_servicio = (
    df_final_revision[columnas_servicio]
    .replace(r"^\s*$", pd.NA, regex=True)
    .isna()
    .all(axis=1)
)

df_final_revision["estado_cliente"] = mask_sin_servicio.astype(int)


# =========================================================
# 🔹 GENERAR CSV DE REVISIÓN
# =========================================================

ruta_csv_revision = os.path.join(carpeta_revision, "revision.csv")

df_final_revision.to_csv(
    ruta_csv_revision,
    index=False,
    sep=";",
    encoding="utf-8-sig"
)

print(f"✅ CSV de revisión generado: {ruta_csv_revision}")
print(f"📊 Total de registros: {len(df_final_revision)}")

# 🔹 cerrar conexión
cursor.close()
conexion.close()