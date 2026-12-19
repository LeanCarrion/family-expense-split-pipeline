import openpyxl
import pandas as pd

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