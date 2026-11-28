import pymysql
from datetime import datetime, timedelta
import time


ruta_sql_1 = r"C:\Python\codigo\proceso\afectados_sin.sql"
ruta_sql_2 = r"C:\Python\codigo\proceso\afectados_sin_pendientes.sql"
# Función que ejecuta un script SQL
def ejecutar_script(cursor, script, fecha_str, tipo="SQL"):
    script = script.replace("@FECHA", f"'{fecha_str}'")

    print(f"\n🚀 Ejecutando {tipo}...")
    
    # Divide el script en múltiples queries usando ";"
    for i, statement in enumerate(script.split(";"), start=1):
        if statement.strip():
            try:
                print(f"\n▶ [{tipo}] Query #{i}")
                print(statement[:200])

                cursor.execute(statement)
                
                print("📊 Filas afectadas:", cursor.rowcount)

            except Exception as e:
                print(f"❌ Error en query #{i}: {e}")
                raise

try:
    inicio_total = time.perf_counter()
    
    # Conexión
    conexion = pymysql.connect(
        host='XXX.XX.XXX.X',
        user='XXXXXXXXXX',
        password='XXXXXXXXXXXXXX',
        port=XXXX,
        cursorclass = pymysql.cursors.Cursor,
        database = 'XXXXXXXX',
        autocommit=True
    )

    cursor = conexion.cursor()
    print("✅ Conectado a MySQL (pymysql)")

    cursor.execute("""
        DELETE dw
        FROM tablero.dw_afectados AS dw FORCE INDEX (m_freg)
        WHERE dw.m_freg >= CAST(DATE_SUB(CURRENT_DATE(), INTERVAL 31 DAY) AS CHAR(100));
    """)
    conexion.commit()
    print("❌Ultimos 31 dias elminados correctamente❌")

    # Obtener la última fecha registrada en la tabla
    cursor.execute("""
        SELECT DATE(MAX(m_freg))
        FROM tablero.dw_afectados
        WHERE m_freg IS NOT NULL
    """)

    ultima_fecha = cursor.fetchone()[0]

    hoy = datetime.now().date()
    fecha_limite = hoy - timedelta(days=1)

    print("\n📊 RESULTADOS:")
    print("Última fecha en tabla:", ultima_fecha)
    print("Fecha de hoy:", hoy)
    print("Fecha límite:", fecha_limite)

    # Definir desde qué fecha empezar a procesar
    if ultima_fecha is None:
        fecha_inicio = fecha_limite
    else:
        fecha_inicio = ultima_fecha + timedelta(days=1)

    print("\n📅 Inicio:", fecha_inicio)

    # Si ya está actualizado, no hace nada
    if fecha_inicio > fecha_limite:
        print("\n✅ Ya está actualizado")
    else:
        
        # Leer archivos SQL externos
        with open(ruta_sql_1, "r", encoding="utf-8") as f:
            sql_1 = f.read()

        with open(ruta_sql_2, "r", encoding="utf-8") as f:
            sql_2 = f.read()

        fecha_actual = fecha_inicio

        # Loop por cada día pendiente
        while fecha_actual <= fecha_limite:

            print(f"\n🚀 Procesando {fecha_actual}")

            try:
                fecha_str = fecha_actual.strftime('%Y-%m-%d')
                ejecutar_script(cursor, sql_1, fecha_str, "SQL 1 - AFECTADOS SIN")
                ejecutar_script(cursor, sql_2, fecha_str, "SQL 2 - AFECTADOS CON")
                conexion.commit()
                print("")
                print(f"✅ OK {fecha_str}")

            except Exception as e:
                print(f"\n❌ Error en {fecha_actual}: {e}")
                break

            fecha_actual += timedelta(days=1)

    cursor.execute("""
        SELECT DATE(m_freg) AS fecha,
        COUNT(*) AS clientes,
        SUM(afectado) AS afectados,
        COUNT(DISTINCT(m_incident_number)) AS masivas
        FROM tablero.dw_afectados
        GROUP BY 1
    """)
    resultados = cursor.fetchall()

    print("\n📊 RESULTADO FINAL:\n")

    for fecha, clientes, afectados, masivas in resultados:
        print(f"📅 {fecha} | 👥 {clientes} | ⚠️ {afectados} | 🔥 {masivas}")

except Exception as e:
    print("❌ Error general:", e)

finally:
    fin_total = time.perf_counter()

    print("\n" + "=" * 60)
    print(f"⏱️ TIEMPO TOTAL DEL PROCESO: {fin_total - inicio_total:.2f} segundos")
    print("=" * 60)
    try:
        cursor.close()
        conexion.close()
        print("\n🔒 Conexión cerrada")
    except:
        pass