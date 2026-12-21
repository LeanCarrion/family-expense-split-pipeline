import openpyxl
import pandas as pd
import os
import mysql.connector
from dotenv import load_dotenv
from datetime import datetime
import webbrowser
import urllib.parse


# Carga las variables del archivo .env en la memoria
load_dotenv()



# Obligamos a Pandas a mostrar TODAS las columnas sin poner "..."
pd.set_option('display.max_columns', None)
pd.set_option('display.width', 1000)


# Etapa de extraccion

# 1. Definicion de ruta (esta carpeta siempre tiene que ser invisible por sueguridad).
archivo_excel = "data/resumen.xlsx"

print("="*45)
print("Iniciando extracción del pipeline desde Excel...")
print("="*45)

# 2. Cargamos el libro de trabajo y seleccionamos la hoja activa
wb = openpyxl.load_workbook(archivo_excel, data_only=True) # data_only=True trae los valores, no las fórmulas
hoja = wb.active

datos_tarjetas = []
leyendo_totales = False

# 3. Iteramos fila por fila para parsear la estructura sucia
for fila in hoja.iter_rows(values_only=True):
    # fila es una tupla con los valores de cada celda: (ColA, ColB, ColC, ...)
    
    # Si la fila está completamente vacía, pasamos a la siguiente
    if not fila or fila[0] is None:
        continue
    
    #  SECCIÓN 1: Detectar el inicio de la tabla de totales
    if "Tarjetas incluidas en el resumen" in str(fila[0]):
        leyendo_totales = True
        continue # Saltamos la línea del encabezado
        
    #  SECCIÓN 2: Si estamos en la zona de totales, extraemos los datos de tus hermanos
    if leyendo_totales:
        # Si encontramos una fila vacía o cambia de sección ("Cierres y vencimientos"), frenamos el procesamiento de esta tabla
        if "Cierres" in str(fila[0]) or fila[0] is None:
            leyendo_totales = False
            break
            
        # Mapeamos las columnas exactas según el formato del banco
        tarjeta_info = fila[0]  # Ej: "Visa Crédito terminada en xxxx"
        titular_rol = fila[1]   # Ej: "Adicional de Leonardo..."
        monto_pesos = fila[2]   # Ej: "$379.675,25"
        monto_dolares = fila[3] # Ej: "U$S0,00"
        
        # Limpiamos el rol de los textos del banco para que quede el nombre limpio
        nombre_limpio = str(titular_rol).replace("(Adicional)", "").replace("(Titular)", "").replace("Adicional de ", "").strip()
        
        # Guardamos en nuestra lista de diccionarios
        datos_tarjetas.append({
            "Tarjeta": tarjeta_info,
            "Usuario": nombre_limpio,
            "Pesos": monto_pesos,
            "Dólares": monto_dolares
        })

# 4.Convertimos la lista sucia extraída en un DataFrame limpio de Pandas
df_final = pd.DataFrame(datos_tarjetas)

print("\n📊 Extracción completada. Datos listos en memoria:")
print(df_final)


# Etapa de limpieza de datos


print("\n🧹 Iniciando etapa de transformación y limpieza de strings...")

# Definimos una función helper para limpiar las monedas de manera genérica (Si en algun momento cambian la forma de escribir los datos en el xlsx cambiar aca)
def limpiar_monto_banco(valor):
    # Si el dato es nulo o está vacío, devolvemos 0.0 de entrada
    if pd.isna(valor) or str(valor).strip() == "" or valor is None:
        return 0.0
    
    # Pasamos a string para asegurar que podemos aplicar funciones de texto
    texto = str(valor)
    
    # Paso 1: Limpieza de caracteres de moneda, comillas y espacios
    texto = texto.replace("U$S", "").replace("$", "").replace('"', '').strip()
    
    # Paso 2: Corrección de formato numérico regional
    # Primero eliminamos los puntos que separan miles (ej: 1.234,56 -> 1234,56)
    texto = texto.replace(".", "")
    # Segundo cambiamos la coma decimal por el punto de Python (ej: 1234,56 -> 1234.56)
    texto = texto.replace(",", ".")
    
    # Paso 3: Conversión final a tipo numérico decimal
    try:
        return float(texto)
    except ValueError:
        # Si por alguna razón coló un texto extraño, devolvemos 0.0 y evitamos que rompa el pipeline
        return 0.0


def extraer_detalles_compras(hoja):
    print("\n🔍 Iniciando extracción detallada compra por compra...")
    
    movimientos = []
    tarjeta_actual = None
    ultima_fecha = None
    leyendo_movimientos = False

    for fila in hoja.iter_rows(values_only=True):
        # Si la fila está totalmente vacía, la saltamos
        if not fila or all(celda is None for celda in fila):
            continue
            
        col_a = str(fila[0]).strip() if fila[0] is not None else ""
        col_b = str(fila[1]).strip() if len(fila) > 1 and fila[1] is not None else ""

        # 1. DETECTAR INICIO DE BLOQUE DE TARJETA
        # Buscamos los títulos de sección (ignora la tabla resumen de arriba porque esa dice "Visa Crédito..." en col_a)
        if ("Adicional de " in col_a or "Tarjeta de " in col_a) and "terminada en" in col_a:
            # Extraemos los últimos 4 caracteres del texto (ej: "9612")
            tarjeta_actual = col_a[-4:]
            leyendo_movimientos = True
            ultima_fecha = None # Reseteamos la fecha al cambiar de tarjeta
            continue

        # 2. DETECTAR FIN DE BLOQUE DE TARJETA
        if col_a.startswith("Total de "):
            leyendo_movimientos = False
            tarjeta_actual = None
            continue

        # 3. EXTRAER LA COMPRA SI ESTAMOS DENTRO DE UN BLOQUE
        if leyendo_movimientos and tarjeta_actual is not None:
            # Saltamos la fila de los títulos de columnas ("Fecha", "Descripción"...)
            if col_a == "Fecha":
                continue

            # Lógica de Forward Fill para la fecha
            if col_a != "":
                ultima_fecha = col_a # Actualizamos la fecha si vino escrita
            
            # Extraemos el resto de las columnas según la posición en el Excel
            cuotas = str(fila[2]).strip() if len(fila) > 2 and fila[2] is not None else "1 de 1"
            comprobante = str(fila[3]).strip() if len(fila) > 3 and fila[3] is not None else ""
            
            # Reutilizamosfunción ya validada para limpiar los montos
            pesos_limpio = limpiar_monto_banco(fila[4] if len(fila) > 4 else None)
            dolares_limpio = limpiar_monto_banco(fila[5] if len(fila) > 5 else None)
            
            # 🎯 NUEVO: Leemos la columna G (índice 6) para ver si hay asignación manual
            asignar_a = str(fila[6]).strip() if len(fila) > 6 and fila[6] is not None else ""

            movimientos.append({
                "Tarjeta": tarjeta_actual,
                "Fecha": ultima_fecha,
                "Comercio": col_b,
                "Cuotas": cuotas,
                "Comprobante": comprobante,
                "Pesos": pesos_limpio,
                "Dólares": dolares_limpio,
                "Asignar_A": asignar_a
            })

    # Convertimos la lista de diccionarios en un DataFrame de Pandas
    df_detalles = pd.DataFrame(movimientos)
    return df_detalles

# --- LLAMADA DE PRUEBA AL FINAL DE TU SCRIPT ---
df_compras = extraer_detalles_compras(hoja)

print(f"\n✅ Se extrajeron {len(df_compras)} movimientos individuales.")
print(df_compras.head(39)) # Mostramos las primeras 40 filas para verificar

def calcular_saldos_reales(df_compras):
    print("\n🧮 Calculando saldos netos reales por persona...")
    
    # Diccionario base para saber de quién es cada plástico por defecto
    duenos_tarjetas = {
        "9604": "Leonardo",
        "9612": "Leandro",
        "9638": "Marianela",
        "9406": "Maira"
    }
    
    registros_divididos = []

    for _, fila in df_compras.iterrows():
        tarjeta = fila["Tarjeta"]
        pesos = fila["Pesos"]
        dolares = fila["Dólares"]
        asignacion = fila["Asignar_A"]

        # 1. Definimos quiénes pagan este gasto
        if asignacion != "":
            # Si escribiste algo en la columna G, separamos por coma y limpiamos espacios
            pagadores = [nombre.strip().title() for nombre in asignacion.split(",") if nombre.strip() != ""]
        else:
            # Si está vacía, paga el dueño natural de la tarjeta
            pagadores = [duenos_tarjetas.get(tarjeta, f"Desconocido ({tarjeta})")]

        # 2. Dividimos el monto por la cantidad de pagadores
        cantidad = len(pagadores)
        pesos_por_persona = pesos / cantidad
        dolares_por_persona = dolares / cantidad

        # 3. Generamos un registro individual por cada persona involucrada
        for persona in pagadores:
            registros_divididos.append({
                "Pagador": persona,
                "Comercio": fila["Comercio"],
                "Cuotas": fila["Cuotas"],
                "Pesos": round(pesos_por_persona, 2),
                "Dólares": round(dolares_por_persona, 2)
            })

    # Convertimos a DataFrame detallado y luego agrupamos para ver el total por persona
    df_repartido = pd.DataFrame(registros_divididos)
    resumen_final = df_repartido.groupby("Pagador")[["Pesos", "Dólares"]].sum().reset_index()
    
    return df_repartido, resumen_final


# -------------------------------------------------------------------------
# Aplicamos la limpieza a las columnas correspondientes usando .map()
# -------------------------------------------------------------------------

# Limpiamos la columna de Pesos
print("-> Limpiando montos en Pesos...")
df_final["Pesos"] = df_final["Pesos"].map(limpiar_monto_banco)

# Limpiamos la columna de Dólares
print("-> Limpiando montos en Dólares...")
df_final["Dólares"] = df_final["Dólares"].map(limpiar_monto_banco)

print("\n✅ Transformación completada. Tipos de datos corregidos:")
print(df_final.dtypes) # Esto te va a mostrar en la terminal que ahora son float64
print("\n📊 DataFrame Limpio y listo para operar:")
print(df_final)

# --- Y AL FINAL DE TU SCRIPT, FILTRAMOS SOLO LO QUE TENGA DÓLARES ---
print("\n💵 Verificando consumos en dólares:")
print(df_compras[df_compras["Dólares"] > 0])

# 1. Extraemos y limpiamos cada compra individual
df_compras = extraer_detalles_compras(hoja)
print(f"\n✅ Se extrajeron {len(df_compras)} movimientos individuales.")

# 2. Auditoría: Comprobamos que la suma de compras coincida con los totales del resumen
print("\n⚖️ Auditoría cruzada (Suma de compras vs. Resumen del banco):")
auditoria = df_compras.groupby("Tarjeta")[["Pesos", "Dólares"]].sum().reset_index()
print(auditoria)

df_detalle_final, df_totales_pagar = calcular_saldos_reales(df_compras)

print("\n💰 TOTALES REALES A PAGAR POR PERSONA:")
print(df_totales_pagar)

# Esto es solo para probar la conexion luego si me acuerdo lo saco jajaja Me voy a olvidar seguro
def conectar_mysql():
    try:
        conexion = mysql.connector.connect(
            host=os.getenv("DB_HOST"),
            user=os.getenv("DB_USER"),
            password=os.getenv("DB_PASSWORD"),
            database=os.getenv("DB_NAME")
        )
        if conexion.is_connected():
            print("\n🔌 ¡Conexión exitosa a MySQL!")
            return conexion
    except mysql.connector.Error as err:
        print(f"\n❌ Error al conectar a MySQL: {err}")
        return None

# Prueba rápida
conn = conectar_mysql()
if conn:
    conn.close()


#TOdo lo que sigue es para la carga (Load) -------------------------------

def formatear_fecha_sql(fecha_str):
    # Convierte '24/09/2026' a '2026-09-24' para que MySQL no tire error
    try:
        return datetime.strptime(str(fecha_str).strip(), "%d/%m/%Y").strftime("%Y-%m-%d")
    except ValueError:
        return "2026-01-01" # Fecha de respaldo por si viene algún texto raro

#para evitar problemas de fechas
def extraer_fechas_resumen(hoja):
    filas = list(hoja.iter_rows(values_only=True))
    
    for i, fila in enumerate(filas):
        # Buscamos el encabezado "Fecha de cierre" en la primera columna
        if fila and fila[0] is not None and "Fecha de cierre" in str(fila[0]):
            # Los valores reales siempre están en la fila siguiente (i + 1)
            fila_valores = filas[i + 1]
            cierre = str(fila_valores[0]).strip()
            vencimiento = str(fila_valores[1]).strip()
            return cierre, vencimiento
            
    raise ValueError("No se encontraron las fechas de cierre y vencimiento en el Excel.")

def formatear_fecha_sql(fecha_valor):
    # Si openpyxl ya la leyó como objeto fecha (datetime), la formateamos directo
    if isinstance(fecha_valor, datetime):
        return fecha_valor.strftime("%Y-%m-%d")
    
    # Si vino como texto ('24/09/2026'), la convertimos
    try:
        # Por si viene con hora pegada ('2026-09-24 00:00:00')
        texto_limpio = str(fecha_valor).strip().split(" ")[0]
        if "-" in texto_limpio:
            return texto_limpio
        return datetime.strptime(texto_limpio, "%d/%m/%Y").strftime("%Y-%m-%d")
    except ValueError:
        return "2026-01-01"


def cargar_datos_mysql(df_compras, fecha_cierre, fecha_vencimiento):
    conexion = conectar_mysql()
    if not conexion:
        return

    cursor = conexion.cursor()

    try:
        print("\n💾 Iniciando carga de datos en MySQL...")

        # 1. Mapeamos IDs reales desde la base de datos (Personas y Tarjetas)
        cursor.execute("SELECT id_persona, nombre FROM personas")
        mapa_personas = {nombre.title(): id_p for id_p, nombre in cursor.fetchall()}

        cursor.execute("SELECT id_tarjeta, ultimos_numeros, id_persona FROM tarjetas")
        mapa_tarjetas = {}
        dueno_por_defecto = {}
        for id_t, num, id_p in cursor.fetchall():
            mapa_tarjetas[num] = id_t
            dueno_por_defecto[num] = id_p

        # 2. Insertamos la Factura (Cabecera del mes)
                # --- PASO 1.5: VALIDACIÓN DE IDEMPOTENCIA (Evitar duplicados) ---
        fecha_cierre_sql = formatear_fecha_sql(fecha_cierre)
        
        cursor.execute("SELECT id_factura FROM facturas WHERE fecha_cierre = %s", (fecha_cierre_sql,))
        factura_existente = cursor.fetchone()

        if factura_existente:
            print(f"\n⚠️ AVISO: La factura con cierre {fecha_cierre} ya fue cargada previamente (ID #{factura_existente[0]}).")
            print("🛑 Abortando carga para evitar duplicar datos en la base.")
            return # Corta la ejecución de la función de forma limpia y segura

        sql_factura = "INSERT INTO facturas (fecha_cierre, fecha_vencimiento) VALUES (%s, %s)"
        cursor.execute(sql_factura, (formatear_fecha_sql(fecha_cierre), formatear_fecha_sql(fecha_vencimiento)))
        id_factura_actual = cursor.lastrowid # Capturamos el ID que acaba de crear MySQL

        # 3. Recorremos cada compra limpia para insertarla junto con sus asignaciones
        for _, fila in df_compras.iterrows():
            tarjeta_num = fila["Tarjeta"]
            id_tarjeta = mapa_tarjetas.get(tarjeta_num)
            
            if not id_tarjeta:
                print(f"⚠️ Tarjeta {tarjeta_num} no encontrada en la base. Saltando fila...")
                continue

            # Insertamos en detalles_factura
            sql_detalle = """
                INSERT INTO detalles_factura 
                (id_factura, id_tarjeta, fecha_compra, comercio, cuotas, comprobante, monto_pesos, monto_dolares)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
            """
            valores_detalle = (
                id_factura_actual,
                id_tarjeta,
                formatear_fecha_sql(fila["Fecha"]),
                fila["Comercio"],
                fila["Cuotas"],
                fila["Comprobante"],
                fila["Pesos"],
                fila["Dólares"]
            )
            cursor.execute(sql_detalle, valores_detalle)
            id_detalle_actual = cursor.lastrowid # Capturamos el ID de esta compra

            # 4. Calculamos y guardamos quién paga esta compra en gastos_asignados
            asignacion = fila.get("Asignar_A", "")
            if asignacion != "":
                nombres = [n.strip().title() for n in asignacion.split(",") if n.strip() != ""]
                ids_pagadores = [mapa_personas[n] for n in nombres if n in mapa_personas]
            else:
                # Si la columna G estaba vacía, paga el dueño natural de la tarjeta
                ids_pagadores = [dueno_por_defecto[tarjeta_num]]

            cantidad = len(ids_pagadores)
            if cantidad > 0:
                pesos_div = round(fila["Pesos"] / cantidad, 2)
                dolares_div = round(fila["Dólares"] / cantidad, 2)

                sql_asignado = """
                    INSERT INTO gastos_asignados 
                    (id_detalle, id_persona, monto_pesos_asignado, monto_dolares_asignado)
                    VALUES (%s, %s, %s, %s)
                """
                for id_pagador in ids_pagadores:
                    cursor.execute(sql_asignado, (id_detalle_actual, id_pagador, pesos_div, dolares_div))

        # Confirmamos toda la transacción junta
        conexion.commit()
        print(f"✅ ¡Éxito total! Se guardó la factura #{id_factura_actual} con {len(df_compras)} movimientos y sus divisiones.")

    except mysql.connector.Error as err:
        conexion.rollback() # Si algo falla a mitad de camino, deshace todo para no dejar datos a medias
        print(f"❌ Error durante la carga (se hizo rollback): {err}")
    finally:
        cursor.close()
        conexion.close()

def generar_reportes_whatsapp(fecha_cierre, modo_prueba=True):
    conexion = conectar_mysql()
    if not conexion:
        return

    cursor = conexion.cursor()
    fecha_cierre_sql = formatear_fecha_sql(fecha_cierre)

    try:
        print(f"\n📲 Generando reportes de WhatsApp para el cierre {fecha_cierre}...")

        # Traemos también el teléfono de la tabla personas
        query = """
            SELECT 
                p.nombre,
                p.telefono,
                f.fecha_vencimiento,
                df.comercio,
                df.cuotas,
                ga.monto_pesos_asignado,
                ga.monto_dolares_asignado
            FROM personas p
            INNER JOIN gastos_asignados ga ON p.id_persona = ga.id_persona
            INNER JOIN detalles_factura df ON ga.id_detalle = df.id_detalle
            INNER JOIN facturas f ON df.id_factura = f.id_factura
            WHERE f.fecha_cierre = %s
            ORDER BY p.nombre, df.fecha_compra;
        """
        cursor.execute(query, (fecha_cierre_sql,))
        resultados = cursor.fetchall()

        if not resultados:
            print("⚠️ No se encontraron gastos asignados para esa fecha de cierre.")
            return

        # Agrupamos los resultados en un diccionario por persona
        reportes = {}
        vencimiento_str = ""

        for nombre, telefono, vencimiento, comercio, cuotas, pesos, dolares in resultados:
            if not vencimiento_str:
                vencimiento_str = vencimiento.strftime("%d/%m/%Y")

            if nombre not in reportes:
                reportes[nombre] = {
                    "telefono": telefono,
                    "items": [],
                    "total_pesos": 0.0,
                    "total_dolares": 0.0
                }

            reportes[nombre]["items"].append({
                "comercio": comercio,
                "cuotas": cuotas,
                "pesos": float(pesos),
                "dolares": float(dolares)
            })
            reportes[nombre]["total_pesos"] += float(pesos)
            reportes[nombre]["total_dolares"] += float(dolares)

        # Iteramos cada persona para armar y abrir el mensaje
        for persona, datos in reportes.items():
            # 🔒 SEGURO DE PRUEBA: Si está activado, salta a todos menos a vos
            if modo_prueba and persona.lower() != "leandro":
                continue

            print("\n" + "="*45)
            print(f"📤 PREPARANDO MENSAJE PARA: {persona.upper()}")
            print("="*45)
            
            mensaje = f"📋 *Resumen de Tarjeta - {persona}*\n"
            mensaje += f"📅 *Vencimiento:* {vencimiento_str}\n"
            mensaje += "-----------------------------------\n"
            
            for item in datos["items"]:
                cuota_txt = f" ({item['cuotas']})" if item['cuotas'] and item['cuotas'] != "1 de 1" else ""
                if item["pesos"] != 0:
                    mensaje += f"• {item['comercio']}{cuota_txt}: ${item['pesos']:,.2f}\n"
                if item["dolares"] != 0:
                    mensaje += f"• {item['comercio']}{cuota_txt}: U$S {item['dolares']:,.2f}\n"
            
            mensaje += "-----------------------------------\n"
            mensaje += f"💰 *Total Pesos:* ${datos['total_pesos']:,.2f}\n"
            
            if datos["total_dolares"] > 0:
                mensaje += f"💵 *Total Dólares:* U$S {datos['total_dolares']:,.2f}\n"
                
            print(mensaje)

            # Apertura directa en WhatsApp Desktop
            telefono_destino = datos["telefono"]
            if telefono_destino:
                mensaje_codificado = urllib.parse.quote(mensaje)
                url_desktop = f"whatsapp://send?phone={telefono_destino}&text={mensaje_codificado}"
                
                input(f"👉 Presioná ENTER en la consola para abrir el chat de {persona} en WhatsApp Desktop...")
                webbrowser.open(url_desktop)
            else:
                print(f"⚠️ {persona} no tiene un teléfono cargado en MySQL. No se puede abrir WhatsApp.")

    except mysql.connector.Error as err:
        print(f"❌ Error al generar reportes: {err}")
    finally:
        cursor.close()
        conexion.close()




# -Prueba--
#cargar_datos_mysql(df_compras)


# --- EJECUCIÓN AUTOMÁTICA DE FECHAS Y CARGA ---
#cierre_excel, vencimiento_excel = extraer_fechas_resumen(hoja)
#print(f"\n📅 Fechas detectadas automáticamente -> Cierre: {cierre_excel} | Vencimiento: {vencimiento_excel}")

#cargar_datos_mysql(df_compras, cierre_excel, vencimiento_excel)

# --- Lanzadores que se yo ---
cierre_excel, vencimiento_excel = extraer_fechas_resumen(hoja)
print(f"\n📅 Fechas detectadas -> Cierre: {cierre_excel} | Vencimiento: {vencimiento_excel}")

cargar_datos_mysql(df_compras, cierre_excel, vencimiento_excel)
generar_reportes_whatsapp(cierre_excel, modo_prueba=False)




