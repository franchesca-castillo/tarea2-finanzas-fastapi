from fastapi import FastAPI
import pandas as pd

# Crear aplicación FastAPI
app = FastAPI()

# Archivo Excel
archivo = "Finanzas.xlsx"

# Columnas originales que tiene el archivo Excel
columnas_excel = [
    "Segmento",
    "Pais",
    "Producto",
    "Rango de descuento",
    "Unidades vendidas",
    "Precio de manufactura",
    "Precio de venta",
    "Venta brutas",
    "Descuentos",
    "Ventas",
    "Costo de bienes vendidos",
    "Beneficio",
    "Fecha",
    "Mes",
    "Nombre Mes",
    "Año",
]


# Leer datos desde Excel
def leer_finanzas():
    df = pd.read_excel(archivo)
    ids = []
    for numero in range(1, len(df) + 1):
        ids.append(numero)
    df["id"] = ids
    return df


# Guardar cambios en Excel
def guardar_finanzas(df):
    columnas_a_guardar = []
    for col in columnas_excel:
        if col in df.columns:
            columnas_a_guardar.append(col)
    tabla_guardar = df[columnas_a_guardar]
    tabla_guardar.to_excel(archivo, index=False) # Guarda los datos en el archivo Excel y evita guardar el índice automático


# 1) Mostrar todos los países
@app.get("/paises")
def mostrar_paises():
    try:
        df = leer_finanzas()
        paises = []
        for i in range(len(df)): 
            pais = df.loc[i, "Pais"] 
            if str(pais) != "nan" and str(pais).strip() != "": 
                texto = str(pais).strip()
                if texto not in paises:
                    paises.append(texto)
        return {"paises": paises}
    except Exception as e:
        return {"error": f"Ocurrió un error al mostrar los países: {e}"}


# 2) Por cada producto, mostrar en qué países se vende
@app.get("/productos/paises")
def productos_por_pais():
    try:
        df = leer_finanzas()
        resultado = {}
        for i in range(len(df)):  
            producto = df.loc[i, "Producto"]
            pais = df.loc[i, "Pais"]
            if str(producto) != "nan" and str(producto).strip() != "":
                nombre_producto = str(producto).strip()
                if nombre_producto not in resultado:
                    resultado[nombre_producto] = []
                if str(pais) != "nan" and str(pais).strip() != "":
                    nombre_pais = str(pais).strip()
                    if nombre_pais not in resultado[nombre_producto]:
                        resultado[nombre_producto].append(nombre_pais)
        return resultado
    except Exception as e:
        return {"error": f"Ocurrió un error al consultar productos por país: {e}"}


# 3) Calcular Beneficio total por País, Segmento o Producto
@app.get("/beneficio")
def beneficio_total(tipo: str, valor: str = ""):
    try:
        df = leer_finanzas()
        tipo_elegido = tipo.strip().lower()

        # Revisamos qué columna corresponde al tipo pedido
        if tipo_elegido == "pais":
            columna = "Pais"
        elif tipo_elegido == "segmento":
            columna = "Segmento"
        elif tipo_elegido == "producto":
            columna = "Producto"
        else:
            return {"error": "Tipo inválido. Use pais, segmento o producto"}
        valor_buscado = valor.strip()

        # Si se envía un valor específico, sumamos el beneficio solo de ese valor
        if valor_buscado != "":
            total = 0.0
            encontrado = False
            for i in range(len(df)):
                dato = str(df.loc[i, columna]).strip()
                if dato.lower() == valor_buscado.lower():
                    total = total + float(df.loc[i, "Beneficio"])
                    encontrado = True
            if not encontrado:
                return {"error": "No se encontraron datos para ese valor"}
            return {columna: valor_buscado, "beneficio_total": round(total, 2)}

        # Si no se envía valor, calculamos el beneficio total de cada elemento
        totales = {}
        for i in range(len(df)):
            dato = df.loc[i, columna]
            if str(dato) != "nan" and str(dato).strip() != "":
                nombre = str(dato).strip()
                if nombre not in totales:
                    totales[nombre] = 0.0
                totales[nombre] = totales[nombre] + float(df.loc[i, "Beneficio"])

        for clave in totales:
            totales[clave] = round(totales[clave], 2)
        return totales
    except Exception as e:
        return {"error": f"Ocurrió un error al calcular el beneficio: {e}"}


# 4) Mostrar las finanzas por fecha ingresada (ej: 2014-01-01)
@app.get("/finanzas/fecha")
def finanzas_por_fecha(fecha: str):
    try:
        fecha_ingresada = fecha.strip()
        # Comprobamos que la fecha tenga formato AAAA-MM-DD y números válidos
        partes = fecha_ingresada.split("-")
        if len(partes) != 3 or len(partes[0]) != 4 or len(partes[1]) != 2 or len(partes[2]) != 2:
            return {"error": "Formato de fecha inválido. Use AAAA-MM-DD (ej: 2014-01-01)"}

        año = int(partes[0])
        mes = int(partes[1])
        dia = int(partes[2])
        if año < 1900 or mes < 1 or mes > 12 or dia < 1 or dia > 31:
            return {"error": "Fecha inválida. Revise el año, mes y día"}

        df = leer_finanzas()
        lista_finanzas = []

        # Buscamos las filas que coincidan con la fecha ingresada
        for i in range(len(df)):
            fecha_fila = str(df.loc[i, "Fecha"])[:10]
            if fecha_fila == fecha_ingresada:
                lista_finanzas.append({
                    "id": int(df.loc[i, "id"]),
                    "Segmento": str(df.loc[i, "Segmento"]),
                    "Pais": str(df.loc[i, "Pais"]),
                    "Producto": str(df.loc[i, "Producto"]),
                    "Ventas": float(df.loc[i, "Ventas"]),
                    "Beneficio": float(df.loc[i, "Beneficio"]),
                    "Fecha": fecha_fila,
                })
        if len(lista_finanzas) == 0:
            return {"mensaje": "No hay finanzas en esa fecha", "finanzas": []}
        return {"finanzas": lista_finanzas}
    except ValueError:
        return {"error": "Fecha inválida. Use solo números en formato AAAA-MM-DD"}
    except Exception as e:
        return {"error": f"Ocurrió un error al buscar por fecha: {e}"}


# 5) Mostrar cuál es la finanza con mayor beneficio y mostrar sus datos
@app.get("/finanzas/mayor-beneficio")
def mayor_beneficio():
    try:
        df = leer_finanzas()
        if len(df) == 0:
            return {"error": "No hay datos en el archivo"}
        mayor_valor = float(df.loc[0, "Beneficio"])
        fila_mayor = 0

        for i in range(1, len(df)):
            beneficio_actual = float(df.loc[i, "Beneficio"])
            if beneficio_actual > mayor_valor:
                mayor_valor = beneficio_actual
                fila_mayor = i

        return {
            "id": int(df.loc[fila_mayor, "id"]),
            "Segmento": str(df.loc[fila_mayor, "Segmento"]),
            "Pais": str(df.loc[fila_mayor, "Pais"]),
            "Producto": str(df.loc[fila_mayor, "Producto"]),
            "Unidades_vendidas": float(df.loc[fila_mayor, "Unidades vendidas"]),
            "Ventas": float(df.loc[fila_mayor, "Ventas"]),
            "Beneficio": float(df.loc[fila_mayor, "Beneficio"]),
            "Fecha": str(df.loc[fila_mayor, "Fecha"])[:10],
        }
    except Exception as e:
        return {"error": f"Ocurrió un error al buscar el mayor beneficio: {e}"}


# 6) Mostrar cuál fue la finanza que obtuvo mayor ingreso por unidades vendidas
@app.get("/finanzas/mayor-ingreso-unidades")
def mayor_ingreso_unidades():
    try:
        df = leer_finanzas()
        if len(df) == 0:
            return {"error": "No hay datos en el archivo"}

        mayor_ingreso = -1.0
        fila_mayor = -1
        for i in range(len(df)):
            unidades = float(df.loc[i, "Unidades vendidas"])
            ventas = float(df.loc[i, "Ventas"])
            if unidades > 0:
                ingreso_unidad = ventas / unidades
                if ingreso_unidad > mayor_ingreso:
                    mayor_ingreso = ingreso_unidad
                    fila_mayor = i

        if fila_mayor == -1:
            return {"error": "No hay filas con unidades vendidas mayores a 0"}

        return {
            "id": int(df.loc[fila_mayor, "id"]),
            "Segmento": str(df.loc[fila_mayor, "Segmento"]),
            "Pais": str(df.loc[fila_mayor, "Pais"]),
            "Producto": str(df.loc[fila_mayor, "Producto"]),
            "Unidades_vendidas": float(df.loc[fila_mayor, "Unidades vendidas"]),
            "Ventas": float(df.loc[fila_mayor, "Ventas"]),
            "Ingreso_por_unidad": round(mayor_ingreso, 2),
            "Fecha": str(df.loc[fila_mayor, "Fecha"])[:10],
        }
    except Exception as e:
        return {"error": f"Ocurrió un error al calcular el mayor ingreso por unidad: {e}"}


# 7) Mostrar el top 5 de los países que más ventas han realizado
@app.get("/paises/top5")
def top5_paises():
    try:
        df = leer_finanzas()
        ventas_por_pais = {}

        # Sumamos las ventas de cada país
        for i in range(len(df)):
            pais = df.loc[i, "Pais"]
            if str(pais) != "nan" and str(pais).strip() != "":
                nombre_pais = str(pais).strip()
                if nombre_pais not in ventas_por_pais:
                    ventas_por_pais[nombre_pais] = 0.0
                ventas_por_pais[nombre_pais] = ventas_por_pais[nombre_pais] + float(df.loc[i, "Ventas"])

        lista_ordenada = []
        for pais in ventas_por_pais:
            lista_ordenada.append([round(ventas_por_pais[pais], 2), pais])
        lista_ordenada.sort(reverse=True)

        top5 = []
        for elemento in lista_ordenada[:5]:
            top5.append({
                "Pais": elemento[1],
                "Ventas_totales": elemento[0],
            })

        return {"top_5": top5}
    except Exception as e:
        return {"error": f"Ocurrió un error al obtener el top 5: {e}"}


# 8) Crear una finanza usando países, segmentos y productos ya ingresados
@app.post("/finanzas")
def crear_finanza(datos: dict):
    try:
        df = leer_finanzas()

        segmento = str(datos["Segmento"]).strip()
        pais = str(datos["Pais"]).strip()
        producto = str(datos["Producto"]).strip()
        fecha = str(datos["Fecha"]).strip()

        # Convertimos a número (si envían letras, pasa a ValueError)
        unidades = float(datos["Unidades vendidas"])
        precio_venta = float(datos["Precio de venta"])
        beneficio = float(datos["Beneficio"])

        if unidades <= 0 or precio_venta < 0:
            return {"error": "Las unidades deben ser mayor a 0 y el precio de venta no puede ser negativo"}

        paises_validos = []
        segmentos_validos = []
        productos_validos = []

        for i in range(len(df)):
            paises_validos.append(str(df.loc[i, "Pais"]).strip().lower())
            segmentos_validos.append(str(df.loc[i, "Segmento"]).strip().lower())
            productos_validos.append(str(df.loc[i, "Producto"]).strip().lower())

        if pais.lower() not in paises_validos:
            return {"error": "El país ingresado no existe"}
        if segmento.lower() not in segmentos_validos:
            return {"error": "El segmento ingresado no existe"}
        if producto.lower() not in productos_validos:
            return {"error": "El producto ingresado no existe"}

        # Revisamos el formato de fecha AAAA-MM-DD
        partes_fecha = fecha.split("-")
        if len(partes_fecha) != 3 or len(partes_fecha[0]) != 4 or len(partes_fecha[1]) != 2 or len(partes_fecha[2]) != 2:
            return {"error": "Formato de fecha inválido. Use AAAA-MM-DD"}

        año = int(partes_fecha[0])
        mes = int(partes_fecha[1])
        dia = int(partes_fecha[2])
        if año < 1900 or mes < 1 or mes > 12 or dia < 1 or dia > 31:
            return {"error": "Fecha inválida"}

        ventas = unidades * precio_venta

        nueva_fila = {
            "Segmento": segmento,
            "Pais": pais,
            "Producto": producto,
            "Rango de descuento": "",
            "Unidades vendidas": unidades,
            "Precio de manufactura": 0,
            "Precio de venta": precio_venta,
            "Venta brutas": ventas,
            "Descuentos": 0,
            "Ventas": ventas,
            "Costo de bienes vendidos": ventas - beneficio,
            "Beneficio": beneficio,
            "Fecha": fecha,
            "Mes": mes,
            "Nombre Mes": "",
            "Año": año,
        }

        # Agregar la nueva fila al final de la tabla
        fila_completa = nueva_fila.copy()
        fila_completa["id"] = len(df) + 1
        df.loc[len(df)] = fila_completa

        guardar_finanzas(df)

        return {
            "mensaje": "Finanza creada correctamente",
            "finanza": {
                "Segmento": segmento,
                "Pais": pais,
                "Producto": producto,
                "Unidades vendidas": unidades,
                "Precio de venta": precio_venta,
                "Ventas": ventas,
                "Beneficio": beneficio,
                "Fecha": fecha,
            }
        }

    except ValueError:
        return {
            "error": "Dato inválido. Revise que los números y la fecha estén bien escritos"
        }

    except Exception as e:
        return {
            "error": f"Ocurrió un error al crear la finanza: {e}"
        }


# 9) Eliminar finanza por id
@app.delete("/finanzas/{finanza_id}")
def eliminar_finanza(finanza_id: int):
    try:
        if finanza_id <= 0:
            return {"error": "El ID debe ser un número mayor que 0"}

        df = leer_finanzas()
        filas_restantes = []
        encontrado = False

        # Recorremos las filas y guardamos todas menos la del ID indicado
        for i in range(len(df)):
            if int(df.loc[i, "id"]) == finanza_id:
                encontrado = True
            else:
                fila_dict = {}
                for col in columnas_excel:
                    if col in df.columns:
                        fila_dict[col] = df.loc[i, col]
                filas_restantes.append(fila_dict)

        if not encontrado:
            return {"error": "No existe una finanza con ese ID"}
        if len(filas_restantes) == 0:
            df_nuevo = pd.DataFrame(columns=columnas_excel)
        else:
            df_nuevo = pd.DataFrame(filas_restantes)

        guardar_finanzas(df_nuevo)
        return {"mensaje": f"Finanza {finanza_id} eliminada correctamente"}
    except Exception as e:
        return {"error": f"Ocurrió un error al eliminar la finanza: {e}"}


# 10) Añadir nuevo País, Segmento o Producto
@app.post("/catalogo")
def agregar_catalogo(datos: dict):
    try:
        df = leer_finanzas()
        tipo = str(datos["tipo"]).strip().lower()
        valor = str(datos["valor"]).strip()

        if valor == "":
            return {"error": "Debe ingresar un valor"}
        if tipo == "pais":
            columna = "Pais"
        elif tipo == "segmento":
            columna = "Segmento"
        elif tipo == "producto":
            columna = "Producto"
        else:
            return {"error": "Tipo inválido. Use pais, segmento o producto"}

        # Revisamos si el valor ya existe para no repetirlo
        for i in range(len(df)):
            existente = str(df.loc[i, columna]).strip()
            if existente.lower() == valor.lower():
                return {"mensaje": f"'{valor}' ya existe en {columna}"}

        nueva_fila = {
            "Segmento": valor if tipo == "segmento" else "Government",
            "Pais": valor if tipo == "pais" else "Canada",
            "Producto": valor if tipo == "producto" else "Paseo",
            "Rango de descuento": "",
            "Unidades vendidas": 0,
            "Precio de manufactura": 0,
            "Precio de venta": 0,
            "Venta brutas": 0,
            "Descuentos": 0,
            "Ventas": 0,
            "Costo de bienes vendidos": 0,
            "Beneficio": 0,
            "Fecha": "2014-01-01",
            "Mes": 1,
            "Nombre Mes": "January",
            "Año": 2014,
        }

        # Agregar la nueva fila al final de la tabla
        fila_completa = nueva_fila.copy()
        fila_completa["id"] = len(df) + 1
        df.loc[len(df)] = fila_completa

        # Guardar cambios
        guardar_finanzas(df)
        return {
            "mensaje": f"Nuevo {tipo} '{valor}' agregado correctamente"
        }

    except Exception as e:
        return {
            "error": f"Ocurrió un error al agregar al catálogo: {e}"
        }