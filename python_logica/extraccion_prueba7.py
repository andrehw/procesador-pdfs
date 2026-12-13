# solucion con match y no match1
import re
import pandas as pd
import pdfplumber
import sqlite3


conexion = sqlite3.connect("finanzas.db")
cursor = conexion.cursor()

movimientos = []
en_tabla = False
flag = True
bloque_actual = ""
saldo_anterior = None  
texto_completo = ""
match1=""


patron_inicio = re.compile(
    r"FECHA\s+FOLIO\s+DESCRIPCION\s+DEPOSITO\s+RETIRO\s+SALDO",
    re.IGNORECASE,
)


patron_fila = re.compile(
    r"^(\d{2}-[A-Z]{3}-\d{4})\s*(\d{7})(.+?)\s+"
    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})\s+"
    r"(\d{1,3},\d{3}\.\d{2}|\d{1,3}\.\d{2}|\.\d{2})$"
)

patron_final = re.compile(
    r"SALDOFINALDELPERIODO",
    re.IGNORECASE,
)

patron_depto = re.compile(
    r"\b(?:depto|departamento)\.?:?\s*-?\s*[1-6]0[1-9]\b|"
    r"\b[1-6]0[1-9]\s*-?\s*(?:depto|departamento)\b|"
    r"\s*B\s*[1-6]0[1-9]\s*|"
    r"\s*[1-6]0[1-9]\s*B\s*|"
    r"\s*B\s*-\s*[1-6]0[1-9]\s*|"
    r"\s*[1-6]0[1-9]\s*-\s*B\s*",
    re.IGNORECASE
)

patron_cajon = re.compile(
    r"\s*CH\s*\d{2}\s*|"
    r"\s*D\s*\d{2}\s*|"
    r"\s*G\s*\d{2}\s*|"
    r"\s*CH\s*-\s*\d{2}\s*|"
    r"\s*D\s*-\s*\d{2}\s*|"
    r"\s*G\s*-\s*\d{2}\s*|"
    r"\s*\d{2}\s*CH\s*|"
    r"\s*\d{2}\s*G\s*|"
    r"\s*\d{2}\s*D\s*|"
    r"\s*\d{2}\s*-\s*CH\s*|"
    r"\s*\d{2}\s*-\s*G\s*|"
    r"\s*\d{2}\s*-\s*D\s*",
    re.IGNORECASE
)


def limpiar_numero(texto_monto):
    """Convierte '1,593.00' en el número flotante 1593.00"""
    return float(texto_monto.replace(",", ""))

def procesar_bloque(texto_bloque, saldo_prev):

    match = patron_fila.match(texto_bloque.strip())

    if not match:
        print(contador)

        return None, saldo_prev

    fecha, folio, descripcion, monto_str, saldo_str = match.groups()

    monto_num = limpiar_numero(monto_str)
    saldo_num = limpiar_numero(saldo_str)

    deposito = 0.0
    retiro = 0.0

    depto = patron_depto.search(descripcion)
    cajon = patron_cajon.search(descripcion)

    if saldo_prev is not None:

        if saldo_num > saldo_prev:
            deposito = monto_num
        elif saldo_num < saldo_prev:
            retiro = monto_num
    else:

        if re.search(r"\b(ABONO|DEPOSITO)\b", descripcion, re.IGNORECASE):
            deposito = monto_num

        if re.search(r"\b(PAGO|CARGO|VENTA|RETIRO)\b", descripcion, re.IGNORECASE):
            retiro = monto_num

        
    fila = {
        "FECHA": fecha,
        "FOLIO": folio,
        "DESCRIPCION": " ".join(descripcion.split()), 
        "DEPOSITO": deposito,
        "RETIRO": retiro,
        "SALDO": saldo_num,
        "DEPTO": depto or " ",
        "CAJON": cajon or " "
    }
    return fila, saldo_num

with pdfplumber.open("Noviembre.pdf") as pdf:
  
  for pagina in pdf.pages:

    texto = pagina.extract_text() or ""
    en_tabla = False

    if flag: 
      
      for linea in texto.splitlines():
        linea_limpia = linea.strip()

        if not en_tabla:            

            if patron_inicio.search(linea_limpia):
                en_tabla = True
                continue

        if en_tabla and patron_final.search(linea_limpia):
            flag = False
            en_tabla = False
            break
                    
        if en_tabla and flag:
            match1 = patron_fila.match(linea_limpia)
            
            if match1:
                fila, saldo_anterior = procesar_bloque(linea_limpia, saldo_anterior)
                if fila:
                    movimientos.append(fila)

            elif movimientos:
                depto = patron_depto.search(linea_limpia)
                cajon = patron_cajon.search(linea_limpia)
                movimientos[-1]["DESCRIPCION"] += " " + linea_limpia 
                if depto:
                    movimientos[-1]["DEPTO"] += " " + depto.group().strip()
                if cajon:
                    movimientos[-1]["CAJON"] += " " + cajon.group().strip()

if bloque_actual:
    fila, saldo_anterior = procesar_bloque(linea_limpia, saldo_anterior)
    if fila:
        movimientos.append(fila)

# 3. Exportar a Excel
df = pd.DataFrame(movimientos)
df.to_excel("movimientos_extraidos_nov6.xlsx", index=False)
print(df.head())



def insertar():
    consulta_insert = """
        INSERT INTO registroDeptos (FECHA, FOLIO, DESCRIPCION, DEPOSITO, RETIRO, SALDO, DEPTO, CAJON)
        VALUES (:FECHA, :FOLIO, :DESCRIPCION, :DEPOSITO, :RETIRO, :SALDO, :DEPTO, :CAJON)
    """
    cursor.executemany(consulta_insert, movimientos)
    conexion.commit()
    conexion.close()