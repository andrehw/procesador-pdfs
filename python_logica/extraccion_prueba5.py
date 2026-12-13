# solucion con match y no match1
import re
import pandas as pd
import pdfplumber

movimientos = []
en_tabla = False
flag = True
bloque_actual = ""
saldo_anterior = None  # Aquí guardaremos el saldo de la fila previa
texto_completo = ""
match1=""
contador=1
# 1. Patrones limpios y sin errores de sintaxis
patron_inicio = re.compile(
    r"FECHA\s+FOLIO\s+DESCRIPCION\s+DEPOSITO\s+RETIRO\s+SALDO",
    re.IGNORECASE,
)

#se agrega esta expresion 

#patron_fila = re.compile(
#    r"^(\d{2}-[A-Z]{3}-\d{4})\s*(\d{7})(.+?)\s+"
#    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})\s+"
#    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})$"
#)
#patron_fila = re.compile(
#    r"^(\d{2}-[A-Z]{3}-\d{4})\s*(\d{7})(.+?)\s+"
#    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})\s+"
#    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})(.*)",
#    re.DOTALL
#)
patron_fila = re.compile(
    r"^(\d{2}-[A-Z]{3}-\d{4})\s*(\d{7})(.+?)\s+"
    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})\s+"
    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})$"
)

patron_final = re.compile(
    r"SALDOFINALDELPERIODO",
    re.IGNORECASE,
)



def limpiar_numero(texto_monto):
    """Convierte '1,593.00' en el número flotante 1593.00"""
    return float(texto_monto.replace(",", ""))

def procesar_bloque(texto_bloque, saldo_prev):
    #match1
    match = patron_fila.match(texto_bloque.strip())
    if not match:
        print(contador)
        contador += 1
        return None, saldo_prev

    fecha, folio, descripcion, monto_str, saldo_str = match.groups()

    monto_num = limpiar_numero(monto_str)
    saldo_num = limpiar_numero(saldo_str)

    deposito = 0.0
    retiro = 0.0

    # Lógica de comparación de saldos
    if saldo_prev is not None:
        if saldo_num > saldo_prev:
            deposito = monto_num
        elif saldo_num < saldo_prev:
            retiro = monto_num
    else:
        # Para el primer movimiento (si aún no hay saldo previo), usamos palabras clave como respaldo
        if re.search(r"\b(ABONO|DEPOSITO)\b", descripcion, re.IGNORECASE):
            deposito = monto_num
        if re.search(r"\b(PAGO|CARGO|VENTA|RETIRO)\b", descripcion, re.IGNORECASE):
            retiro = monto_num
            
    fila = {
        "FECHA": fecha,
        "FOLIO": folio,
        "DESCRIPCION": " ".join(descripcion.split()),  # Quita saltos de línea extra
        "DEPOSITO": deposito,
        "RETIRO": retiro,
        "SALDO": saldo_num,
    }
    return fila, saldo_num

# 2. Lectura del PDF
with pdfplumber.open("Noviembre.pdf") as pdf:
  for pagina in pdf.pages:
    texto = pagina.extract_text() or ""
    en_tabla = False

    if flag: 
      for linea in texto.splitlines():
        linea_limpia = linea.strip()

                    
                    #en_tabla = False
                    #break
        if not en_tabla:            
        # Activa la captura al encontrar las 6 palabras del encabezado
            if patron_inicio.search(linea_limpia):
                en_tabla = True
                continue
        if en_tabla and patron_final.search(linea_limpia):
            flag = False
            en_tabla = False
            break
                    
            # Si ya pasamos el encabezado, intentamos extraer las 6 columnas
        if en_tabla and flag:
            #if saldo_anterior and not patron_fila.search(linea_limpia): 
            #if movimientos and saldo_anterior == movimientos[-1]["SALDO"] and not #patron_fila.search(linea_limpia):
            match1 = patron_fila.match(linea_limpia)

            #if not match1 and movimientos and saldo_anterior == movimientos[-1]["SALDO"]:
                #linea_limpia
                #movimientos[-1]["DESCRIPCION"] += " " + linea_limpia
                #continue

            #match1 = patron_fila.match(linea_limpia)
            #if re.match(r"^\d{2}-[A-Z]{3}-\d{4}\s*\d{7}", linea_limpia): # se agrego
            
            if match1:
                #if bloque_actual:
                #if patron_fila.match(linea_limpia):    
                fila, saldo_anterior = procesar_bloque(linea_limpia, saldo_anterior)
                if fila:
                    
                    movimientos.append(fila)
                #bloque_actual = linea_limpia
            #else:                                                       #seagrego
              #if bloque_actual:
                 #bloque_actual += "\n" + linea_limpia
            elif movimientos:
                movimientos[-1]["DESCRIPCION"] += " " + linea_limpia 

# Procesar el último movimiento que quedó acumulado al terminar el PDF
if bloque_actual:
    fila, saldo_anterior = procesar_bloque(linea_limpia, saldo_anterior)
    if fila:
        movimientos.append(fila)

# 3. Exportar a Excel
df = pd.DataFrame(movimientos)
df.to_excel("movimientos_extraidos_nov5.xlsx", index=False)
print(df.head())