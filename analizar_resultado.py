"""Analisis de resultados de laboratorio: PDFs -> Excel con los resultados a traves del tiempo.
 
La pagina web (app.py) llama a  analizar_usuario(carpeta_persona).
 
Entrada : /mnt/disk/labresults/<persona>/pdfs/*.pdf
Salida  : /mnt/disk/labresults/<persona>/excel/resultados.xlsx  (se sobrescribe en cada analisis)
Necesita: pdfplumber, openpyxl, y el archivo catalogo_pruebas.csv junto a este modulo.
 
Como funciona (cada paso es una funcion de este archivo):
  1. leer_lineas        PDF -> lineas de texto (sin OCR: los PDFs de laboratorio traen texto real).
  2. partir_en_bloques  detecta donde empieza cada resultado; un bloque = un resultado.
  3. fila_numerica /    saca valor, unidad y rango (intervalo = numero-numero, limite = < o >)
     fila_de_texto      o, si es de texto, NEGATIVO / POSITIVO / etc. leer_documento tambien avisa
                        de las lineas con datos que no pudo leer (sin_leer) para encontrar errores.
  4. buscar_fecha       fecha de la muestra, sin depender de palabras del documento.
  5. buscar_prueba      une nombres en espanol e ingles con catalogo_pruebas.csv (GLUCOSA = GLUCOSE)
                        y convierte unidades cuando hace falta.
  6. armar_pruebas      junta todos los documentos: una fila por prueba, una columna por fecha.
  7. crear_excel        escribe el Excel.
 
Formato del Excel (hoja "Resultados"): una fila por prueba y una columna por fecha.
 
  Prueba             | Unidad | Rango mín | Rango máx | 15/01/2025 | 20/07/2025 | 18/12/2025
  Hemoglobina        | g/dL   | 13.5      | 17.5      | 14.2       | 14.8       | 15.0
  Glucosa            | mg/dL  | 70        | 99        | 95         | 104        | 92
 
Las columnas son MESES (mm/aaaa) y se agregan solas, de la mas antigua a la mas reciente.
El rango mín/máx de cada prueba es el del documento mas reciente que traiga rango.
 
Para agregar una prueba o un nombre nuevo, edita catalogo_pruebas.csv (los nombres van separados por |).
"""
import csv
import difflib
import re
import unicodedata
from datetime import date, datetime, time
from pathlib import Path
 
import pdfplumber
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
 
# Modo prueba: True = usar solo el primer documento de la persona; False = todos.
# app.py lee esta constante para avisarlo en la pagina.
SOLO_PRIMERO = False
 
# Columnas fijas del Excel, a la izquierda. Despues va una columna por cada fecha.
# Tambien son las llaves de cada prueba en crear_excel(). Se pueden cambiar.
COLUMNAS = ["Prueba", "Unidad", "Rango mín", "Rango máx"]
ANCHOS = [32, 10, 11, 11]  # ancho de cada columna fija
ANCHO_FECHA = 12
 
# Lista de pruebas (nombres en espanol e ingles, unidad estandar y conversiones).
CATALOGO_CSV = Path(__file__).with_name("catalogo_pruebas.csv")
 
# Un PDF con menos letras que esto se considera sin texto (escaneado) y no se analiza.
MIN_CARACTERES = 40
 
# Que tan parecido (0 a 1) debe ser un nombre para sugerirlo cuando no esta en el catalogo.
PARECIDO_MINIMO = 0.85
 
# ------------------------------------------------------------------ patrones numericos
# Un numero: 8, 8.68 u 8,68
NUMERO_REGEX = r"\d+(?:[.,]\d+)?"
 
# Unidad: "mg/dL", "%", "10^3/uL", "(calc)" o "-" (sin unidad)
UNIDAD_REGEX = r"(?:\d+\^\d+/\S+|[Xx]\s?[uµμ][lL](?=\s|$)|\d+[eE*]\d+/\S+|/\d+\s?[A-Za-z]+|[A-Za-zµμ%]\S*|\(calc\)|-)"
 
# Un simbolo suelto opcional entre el valor y la unidad ((↓), *, ↑...). Se ignora: solo evita que
# estorbe. No depende de ninguna marca en particular; el "fuera de rango" no se usa aqui.
SIMBOLO_SUELTO_REGEX = r"(?:\s*\(?[^\w\s()%/+]{1,3}\)?)?"
 
# Inicio con nombre:  "NEUTRÓFILOS (%) 47.50 (↓) % 50 - 70"  /  "GLUCOSE 84 mg/dL"
INICIO_CON_NOMBRE_REGEX = re.compile(
    rf"^(?P<analito>(?:\d+\s+|%\s*)?[A-Za-zÁ-ú][^:]*?)"  # nombre (sin dos puntos; puede empezar con "25 OH ..." o "% de ...")
    rf"\s+(?P<op>[<>≤≥]=?)?\s*(?P<valor>{NUMERO_REGEX}){SIMBOLO_SUELTO_REGEX}"  # "<10.0" = menor que el limite de deteccion
    rf"\s+(?P<unidad>{UNIDAD_REGEX})(?:\s+(?P<resto>.*))?$"
)
 
# Inicio sin nombre (el nombre quedó en la línea de arriba):  "27.6 pg 27 - 34"
INICIO_SIN_NOMBRE_REGEX = re.compile(
    rf"^(?P<valor>{NUMERO_REGEX}){SIMBOLO_SUELTO_REGEX}\s+(?P<unidad>{UNIDAD_REGEX})(?:\s+(?P<resto>.*))?$"
)
 
# Intervalo: "65-99", "0.7 - 1.3", "100.0 a 125.0"
INTERVALO_REGEX = re.compile(rf"(?P<min>{NUMERO_REGEX})\s*(?:[-–—]|\ba\b|\bto\b)\s*(?P<max>{NUMERO_REGEX})", re.I)
 
# Límite: "< 200", "≥ 60", "Menor a 5.7", "Menos de 5", "less than 5", "More than 10", "Mayor a 3"
LIMITE_REGEX = re.compile(
    rf"(?:(?P<op>[<>≤≥]=?)|"
    rf"(?P<palabra>menor|mayor|menos|m[aá]s|hasta|less|greater|more|under|over|up\s+to)(?:\s+(?:a|que|de|than))?)"
    rf"\s*(?P<n>{NUMERO_REGEX})",
    re.I,
)
PALABRAS_MAXIMO = ("menor", "menos", "hasta", "less", "under", "up to")  # "menor a 5.7" => ref_max = 5.7
 
# Relleno entre el nombre y el valor: "......", "______", ". . . ." (un punto suelto como en "S.G.O.T." no cuenta)
RELLENO_REGEX = r"(?:[._]\s?){2,}"
 
# Etiqueta que a veces precede al rango, sea cual sea la palabra: "Normal: 65-99", "Ref: 65-99"
PREFIJO_REF_REGEX = re.compile(r"^[A-Za-zÁ-ú ]{1,20}:\s*")
 
# ------------------------------------------------------------------ patrones de texto
# Palabras que cuentan como un resultado de texto (las más largas primero: "NO REACTOR" antes que "REACTOR")
NEGACION_REGEX = r"(?:NON|NOT|NO)[\s\-\u2010-\u2015]*"  # "NON-REACTIVE", "Non Reactive", "NOT DETECTED", "NO REACTOR"
TEXTOS_REGEX = (
    rf"{NEGACION_REGEX}(?:REACTOR|REACTIVO|REACTIVE|DETECTED|DETECTADO|PRESENTE|PRESENT)|NO SE OBSERV(?:[OÓ]|AN)|NO APLICA|"
    r"NEGATIVO|NEGATIVE|POSITIVO|POSITIVE|REACTOR|REACTIVO|REACTIVE|DETECTED|"
    r"ANORMAL|NORMAL|AUSENTE|PRESENTE|ABSENT|PRESENT|AMARILLO|CLARO|LIGERAMENTE TURBIO|TURBIO|[ÁA]MBAR|TRAZAS|TRACE|"
    r"ESCAS[AO]S?|MODERAD[AO]S?|ABUNDANTES?|\d\+"
)
 
# Inicio de texto:  "HIV CUALITATIVA (1) NEGATIVO -"  /  "PROTEÍNA NEGATIVO - AUSENTE"
INICIO_TEXTO_REGEX = re.compile(
    rf"^(?P<analito>[A-Za-zÁ-ú][^:]*?)\s+(?P<texto>{TEXTOS_REGEX})(?=\s|$)(?:\s+(?P<resto>.*))?$", re.I
)
 
# Inicio de conteo por campo:  "LEUCOCITOS 1-2 x C"
INICIO_CONTEO_REGEX = re.compile(
    r"^(?P<analito>[A-Za-zÁ-ú][^:]*?)\s+(?P<texto>\d+\s*-\s*\d+)\s+(?P<unidad>x\s*\w+)$", re.I
)
 
# Una linea que termina en verbo antes del resultado es una frase de una nota, no el nombre de una prueba
VERBO_FINAL_REGEX = re.compile(r"\b(?:were|was|is|are|fueron|fue|es|son)$", re.I)
 
# Para decir con claridad Positivo / Negativo sin importar el idioma
NEGATIVOS = {"NEGATIVO", "NEGATIVE", "NO REACTOR", "NO REACTIVO", "NON-REACTIVE", "NOT DETECTED", "AUSENTE", "ABSENT"}
POSITIVOS = {"POSITIVO", "POSITIVE", "REACTOR", "REACTIVO", "REACTIVE", "DETECTED", "PRESENTE", "PRESENT"}
 
# Líneas que NO son resultados (encabezados, pies de página, datos del paciente). Se saltan.
RUIDO_REGEX = re.compile(
    r"^(?:Nombre|Identificaci|M[eé]dico|Registro|Lic\.|Licda|Tecn[oó]logo|Este resultado|"
    r"Patient|DOB|Printed|Received|P[aá]g(?:e|ina)?\b|Hoja|Phone|Fax|Provider|Ins:|ID:|MRN|\d+\s*/\s*\d+$)", re.I
)
 
# Unidades de edad/tiempo: "NIÑOS 4 a 6 AÑOS : < 269" es una banda de referencia por edad, no un resultado
UNIDAD_DE_EDAD_REGEX = re.compile(r"(?:a[ñn]os?|meses|semanas?|d[ií]as?|years?|months?|weeks?|days?)\.?", re.I)
 
# ------------------------------------------------------------------ patrones de fecha
# UNA sola regex para fechas en cualquier idioma:
#   2026-12-16  |  12/11/25  |  27/08/2023  |  Aug 27, 2023  |  27 de agosto de 2023  |  21-Nov-2014  |  11/May/2015
FECHA_REGEX = re.compile(
    r"(?P<y1>\d{4})-(?P<m1>\d{1,2})-(?P<d1>\d{1,2})"
    r"|(?P<a>\d{1,2})/(?P<b>\d{1,2})/(?P<y2>\d{4}|\d{2})\b"
    r"|(?P<mes3>[A-Za-zÁ-ú]{3,})\.?\s+(?P<d3>\d{1,2})(?:st|nd|rd|th)?,?\s+(?P<y3>\d{4})"
    r"|(?P<d4>\d{1,2})[\s\-/]+(?:de\s+)?(?P<mes4>[A-Za-zÁ-ú]{3,})\.?[\s\-/]+(?:de\s+)?(?P<y4>\d{4})"
)
# Hora: "07:52", "3:05am", "4:17pm"
HORA_REGEX = re.compile(r"(\d{1,2}):(\d{2})\s*([ap]m)?", re.I)
 
# Primeras 3 letras del mes (inglés y español) -> número
MESES = {"jan": 1, "ene": 1, "feb": 2, "mar": 3, "apr": 4, "abr": 4, "may": 5, "jun": 6, "jul": 7,
         "aug": 8, "ago": 8, "sep": 9, "set": 9, "oct": 10, "nov": 11, "dec": 12, "dic": 12}
 
# Unidades que se escriben distinto pero son lo mismo (ya sin mayusculas ni espacios, ver normalizar_unidad)
UNIDADES_EQUIVALENTES = {
    "thousand/ul": "10^3/ul", "k/ul": "10^3/ul", "x10^3/ul": "10^3/ul", "10e3/ul": "10^3/ul",
    "x10e3/ul": "10^3/ul", "10*3/ul": "10^3/ul", "10^3/mm3": "10^3/ul", "x10^3/mm3": "10^3/ul",
    "million/ul": "10^6/ul", "m/ul": "10^6/ul", "x10^6/ul": "10^6/ul", "10e6/ul": "10^6/ul",
    "x10e6/ul": "10^6/ul", "10*6/ul": "10^6/ul", "10^6/mm3": "10^6/ul",
    "miu/l": "uiu/ml", "mu/l": "uiu/ml", "mui/l": "uiu/ml", "mui/ml": "miu/ml",
    "millones/mm3": "10^6/ul", "mil/mm3": "10^3/ul",
    "iu/l": "u/l", "ui/l": "u/l", "xul": "cells/ul", "millones": "10^6/ul",
    "ug/l": "ng/ml",
    "mm/hr": "mm/h",
}
 
 
# ================================================================== 1. leer el PDF
def leer_lineas(ruta: Path):
    """Devuelve el texto del PDF como lista de lineas (sin espacios repetidos ni lineas vacias)."""
    with pdfplumber.open(ruta) as pdf:
        texto = "\n".join(p.extract_text() or "" for p in pdf.pages)
    return [re.sub(r"\s+", " ", l).strip() for l in texto.splitlines() if l.strip()]
 
 
# ================================================================== 2. fecha de la muestra
def fecha_de(m, dia_primero=False):
    """Convierte un match de FECHA_REGEX en datetime.date (o None si no es una fecha valida).
 
    En fechas numericas ambiguas (01/04/2014) se usa dia/mes si dia_primero es True, y mes/dia si no.
    Si un numero pasa de 12 no hay duda: 27/08/2023 es dia/mes y 08/27/2023 es mes/dia.
    """
    d = m.groupdict()
    try:
        if d["y1"]:
            return date(int(d["y1"]), int(d["m1"]), int(d["d1"]))
        if d["a"]:
            a, b, anio = int(d["a"]), int(d["b"]), int(d["y2"])
            if anio < 100:
                anio += 2000 if anio < 70 else 1900
            if a > 12 or (b <= 12 and dia_primero):
                return date(anio, b, a)  # dia/mes
            return date(anio, a, b)      # mes/dia
        mes = MESES.get((d["mes3"] or d["mes4"]).lower()[:3])
        if mes:
            return date(int(d["y3"] or d["y4"]), mes, int(d["d3"] or d["d4"]))
    except ValueError:
        pass
    return None
 
 
def votos_formato_fecha(lineas):
    """Cuenta las fechas numericas SIN duda del documento: devuelve (votos_dia_mes, votos_mes_dia).
 
    15/11/2012 solo puede ser dia/mes; 08/27/2023 solo puede ser mes/dia. Las ambiguas no votan.
    """
    dia_mes = mes_dia = 0
    for linea in lineas:
        for m in FECHA_REGEX.finditer(linea):
            if m["a"]:
                a, b = int(m["a"]), int(m["b"])
                dia_mes += a > 12 and b <= 12
                mes_dia += b > 12 and a <= 12
    return dia_mes, mes_dia
 
 
def hora_de(m):
    """Convierte un match de HORA_REGEX ('3:05am', '16:08') en datetime.time."""
    horas, minutos, ampm = int(m[1]), int(m[2]), (m[3] or "").lower()
    if ampm:
        horas = horas % 12 + (12 if ampm == "pm" else 0)
    return time(horas % 24, minutos)
 
 
def buscar_fecha(lineas, dia_primero=None):
    """Fecha de la muestra (datetime.date) sin depender de palabras del documento, o None.
 
    dia_primero: True si las fechas ambiguas (01/04/2014) son dia/mes. Si es None se deduce de las
    fechas sin duda del propio documento (y si no hay ninguna, se asume mes/dia).
 
    Las fechas de muestra, recepcion e impresion llevan HORA; la fecha de nacimiento no.
    Entre las fechas con hora, la mas temprana es la de la muestra (se toma antes de imprimir).
    Si el documento no tiene horas, se usa la fecha que mas se repite.
    """
    if dia_primero is None:
        dia_mes, mes_dia = votos_formato_fecha(lineas)
        dia_primero = dia_mes > mes_dia
    con_hora = []
    for linea in lineas:
        h = HORA_REGEX.search(linea)
        if not h:
            continue
        for m in FECHA_REGEX.finditer(linea):
            f = fecha_de(m, dia_primero)
            if f:
                con_hora.append(datetime.combine(f, hora_de(h)))
    if con_hora:
        return min(con_hora).date()
 
    # Documentos sin horas: la fecha que mas se repite (admision, reporte...); si empatan, la mas antigua
    todas = [f for linea in lineas for m in FECHA_REGEX.finditer(linea) if (f := fecha_de(m, dia_primero))]
    if not todas:
        return None
    veces = {f: todas.count(f) for f in set(todas)}
    return min(veces, key=lambda f: (-veces[f], f))
 
 
# ================================================================== 3. resultados del PDF
def a_numero(texto):
    """'8,68' o '8.68' -> 8.68;  '5,700' (miles con coma) -> 5700."""
    if re.fullmatch(r"[1-9]\d{0,2}(?:,\d{3})+", texto):
        return float(texto.replace(",", ""))
    return float(texto.replace(",", "."))
 
 
def es_parte_de_nombre(linea):
    """True si la linea esta en MAYUSCULAS, sin numeros ni dos puntos (ej. 'HEMOGLOBINA CORPUSCULAR')."""
    return linea.isupper() and not re.search(r"\d", linea) and ":" not in linea
 
 
def clasificar_texto(texto):
    """'NO REACTOR' -> 'Negativo', 'POSITIVE' -> 'Positivo'; None si no es ninguno de los dos."""
    t = texto.strip().upper()
    if re.match(rf"^{NEGACION_REGEX}(?:REACTOR|REACTIVO|REACTIVE|DETECTED|DETECTADO|PRESENTE|PRESENT)$", t):
        return "Negativo"  # una negacion delante de la palabra la invierte
    if t in NEGATIVOS:
        return "Negativo"
    if t in POSITIVOS:
        return "Positivo"
    return None
 
 
def leer_referencia(texto, entre_parentesis=False):
    """Lee un rango al inicio del texto y devuelve (minimo, maximo); None donde no hay limite.
 
    '65-99' -> (65, 99)   |   '≥ 60' -> (60, None)   |   'Menor a 5.7' -> (None, 5.7)
    entre_parentesis=True: el rango viene como lo imprimen algunos laboratorios, '( Hasta.......150 )'
    o '( 12.5-14.8 )' (se quitan el parentesis y los puntos de relleno).
    """
    texto = re.sub(r"^\(calc\)\s*", "", texto.strip())  # "2.4 g/dL (calc)" deja "(calc)" antes del rango
    if entre_parentesis:
        texto = re.sub(RELLENO_REGEX, " ", texto).lstrip("( ")
    texto = PREFIJO_REF_REGEX.sub("", texto)
    texto = re.sub(r"^[A-Za-z*↑↓]{1,3}\s+(?=\d)", "", texto)  # marca suelta antes del rango ("H 4.8 - 10.8", "lk 4.8 - 10.8")
    m = INTERVALO_REGEX.match(texto)
    if m:
        return a_numero(m["min"]), a_numero(m["max"])
    m = LIMITE_REGEX.match(texto)
    if m:
        es_maximo = (m["op"] or "")[:1] in ("<", "≤") or (m["palabra"] or "").lower() in PALABRAS_MAXIMO
        n = a_numero(m["n"])
        return (None, n) if es_maximo else (n, None)
    return None, None
 
 
def partir_en_bloques(lineas):
    """Parte las lineas en bloques; cada bloque = un resultado.
 
    Un bloque empieza en una linea con forma de resultado y sigue con las lineas siguientes
    hasta el proximo inicio. Los encabezados y pies de pagina se saltan pero no cortan el bloque:
    un resultado puede quedar al final de una pagina y su rango al inicio de la siguiente.
    """
    bloques, actual, previa = [], None, ""
    for linea in lineas:
        if RUIDO_REGEX.match(linea):
            if actual is not None and actual["pos_ruido"] is None:
                actual["pos_ruido"] = len(actual["lineas"])  # el nombre partido no puede cruzar esta marca
            previa = ""
            continue
 
        nuevo = None
        m = INICIO_CON_NOMBRE_REGEX.match(linea)
        if m:
            nuevo = {"tipo": "numero", "inicio": m, "nombre_arriba": None, "lineas": [], "pos_ruido": None}
        elif (m := INICIO_SIN_NOMBRE_REGEX.match(linea)) and es_parte_de_nombre(previa):
            if actual and actual["lineas"] and actual["lineas"][-1] == previa:
                actual["lineas"].pop()  # esa linea es el nombre de este resultado, no del anterior
            nuevo = {"tipo": "numero", "inicio": m, "nombre_arriba": previa, "lineas": [], "pos_ruido": None}
        elif ((m := INICIO_TEXTO_REGEX.match(linea)) and not VERBO_FINAL_REGEX.search(m["analito"])) \
                or (m := INICIO_CONTEO_REGEX.match(linea)):
            nuevo = {"tipo": "texto", "inicio": m, "nombre_arriba": None, "lineas": [], "pos_ruido": None}
 
        if nuevo:
            actual = nuevo
            bloques.append(actual)
        elif actual is not None:
            actual["lineas"].append(linea)
        previa = linea
    return bloques
 
 
def nombre_del_bloque(bloque):
    """Nombre de la prueba de un bloque. Junta el nombre cuando venia partido en dos lineas."""
    m, lineas = bloque["inicio"], bloque["lineas"]
    if bloque["nombre_arriba"]:  # nombre partido: "HEMOGLOBINA CORPUSCULAR" + (valor) + "MEDIA"
        partes = [bloque["nombre_arriba"]]
        for l in lineas[: bloque["pos_ruido"]]:
            if not es_parte_de_nombre(l):
                break
            partes.append(l)
        nombre = " ".join(partes)
    else:
        nombre = m["analito"]
    return re.sub(r"\s*\(\d\)\s*", " ", nombre).strip()  # quita notas al pie tipo "(1)"
 
 
def fila_de_texto(bloque):
    """Convierte un bloque de resultado de texto (NEGATIVO, 1+, ...) en un dict con sus datos."""
    datos = bloque["inicio"].groupdict()
    texto = datos["texto"].strip()
    return {"analito": nombre_del_bloque(bloque), "valor": None, "valor_texto": texto,
            "resultado": clasificar_texto(texto), "unidad": datos.get("unidad"),
            "ref_min": None, "ref_max": None}
 
 
def fila_numerica(bloque):
    """Convierte un bloque de resultado numerico en un dict con valor, unidad y rango.
 
    "op" guarda el signo cuando el resultado no es un numero exacto: '<10.0' (bajo el limite de deteccion)
    o 'MAYOR DE 20.0' (sobre el limite de medicion).
    """
    m, lineas = bloque["inicio"], bloque["lineas"]
    siguiente = lineas[0] if lineas else ""
    ref_min, ref_max = leer_referencia(f'{m["resto"] or ""} {siguiente}', entre_parentesis=True)
    nombre = nombre_del_bloque(bloque)
    op = m.groupdict().get("op")
    palabra = re.search(r"\s+(mayor|menor|m[aá]s|menos)\s+de$", nombre, flags=re.I)  # "Acido Folico MAYOR DE 20.0"
    if palabra:
        nombre = nombre[: palabra.start()]
        op = ">" if palabra[1].lower() in ("mayor", "más", "mas") else "<"
    return {"analito": nombre, "valor": a_numero(m["valor"]), "valor_texto": None, "op": op,
            "resultado": None, "unidad": None if m["unidad"] in ("-", "(calc)") else m["unidad"],
            "ref_min": ref_min, "ref_max": ref_max}
 
 
def parece_dato(linea):
    """True si la linea parece traer un dato: tiene un numero suelto (no pegado a letras como 'T4').
 
    Las lineas con dos puntos (notas como 'Diabetes: > 126') solo cuentan si traen un rango
    ('Normal: 6-22'). Las notas al pie '(1). HPLC' no cuentan.
    """
    if re.match(r"\(\d\)", linea) or not re.search(rf"(?<![\w.]){NUMERO_REGEX}(?!\w)", linea):
        return False
    return ":" not in linea or leer_referencia(linea) != (None, None)
 
 
def lineas_sin_leer(bloque, fila):
    """Lineas de un bloque que parecen traer datos pero no se usaron para nada.
 
    Sirven para detectar formatos que el programa no entiende (un laboratorio nuevo):
    en vez de perder resultados en silencio, se avisan. Devuelve una lista de textos.
    """
    if bloque["tipo"] != "numero":
        return []
    lineas = bloque["lineas"]
    if leer_referencia(bloque["inicio"]["resto"] or "", entre_parentesis=True) != (None, None):
        candidatas = lineas  # el rango venia en la misma linea: ninguna linea siguiente se uso
    elif fila["ref_min"] is not None or fila["ref_max"] is not None:
        candidatas = lineas[1:]  # el rango salio de la primera linea siguiente
    else:  # sin rango: solo importa si la primera linea siguiente parece un rango que no se pudo leer
        candidatas = [l for l in lineas[:1] if INTERVALO_REGEX.search(l) or LIMITE_REGEX.search(l)]
    return [l for l in candidatas if parece_dato(l)]
 
 
CLAVE_VALOR_REGEX = re.compile(rf"^(?P<nombre>.*?\S)\s*(?:{RELLENO_REGEX}\s*:|\s:|{RELLENO_REGEX})\s*(?P<resto>\S.*)$")
 
 
def normalizar_linea(linea):
    """Deja una linea en la forma 'Nombre valor unidad rango' para que se lea igual que las demas.
 
    'Hemoglobina..........: 12.4 g/dL ( 12-14 )' -> 'Hemoglobina 12.4 g/dL ( 12-14 )'
    'pH...................: 5.0'                  -> 'pH 5.0 -'          (sin unidad: se marca con '-')
    'Leucocitos...........: 1-3'                  -> 'Leucocitos 1-3 x campo'
    '+ GGT' / '- RDW' (marca de alto o bajo antes del nombre) -> 'GGT' / 'RDW'
    """
    linea = re.sub(r"^[+\-]\s+(?=[A-Za-zÁ-ú])", "", linea.strip())
    solo = re.fullmatch(rf"(?P<nombre>[A-Za-zÁ-ú][A-Za-zÁ-ú#%/()\-]*(?:\s[A-Za-zÁ-ú#%/()\-]+){{0,3}})\s+(?P<n>{NUMERO_REGEX})", linea)
    if solo and not RUIDO_REGEX.match(linea):
        return f'{solo["nombre"]} {solo["n"]} -'  # "FRI 0.39": nombre y numero, sin unidad ni rango
    sin_unidad = re.fullmatch(
        rf"(?P<nombre>[A-Za-zÁ-ú][A-Za-zÁ-ú#%/()\-]*(?:\s[A-Za-zÁ-ú#%/()\-]+){{0,3}})\s+(?P<n>{NUMERO_REGEX})\s+"
        rf"(?P<rango>{NUMERO_REGEX}\s*-\s*{NUMERO_REGEX})", linea)
    if sin_unidad:
        return f'{sin_unidad["nombre"]} {sin_unidad["n"]} - {sin_unidad["rango"]}'  # "FRI 0.39 0.29 - 0.53": resultado y rango, sin unidad
    m = CLAVE_VALOR_REGEX.match(linea)
    if not m:
        return linea
    nombre, resto = m["nombre"], m["resto"].strip()
    if nombre.endswith(":") or nombre.startswith("("):
        return linea  # es una banda de referencia ("Deficiencia:......<10", "(Alto:.....160-189)"), no un resultado
    solo_numero = re.fullmatch(rf"(?P<n>{NUMERO_REGEX})(?P<rango>\s*\(.*\))?", resto)
    if solo_numero:
        return f'{nombre} {solo_numero["n"]} -{solo_numero["rango"] or ""}'
    if re.fullmatch(r"\d+\s*-\s*\d+", resto):
        return f"{nombre} {resto} x campo"
    return f"{nombre} {resto}"
 
 
def leer_documento(lineas):
    """Lee un documento. Devuelve (filas, sin_leer).
 
    filas:    un dict por resultado (ver fila_numerica y fila_de_texto).
    sin_leer: lineas que parecen datos pero no se pudieron leer: [{"despues_de": prueba, "linea": texto}].
    """
    filas, sin_leer = [], []
    for b in partir_en_bloques([normalizar_linea(l) for l in lineas]):
        fila = fila_de_texto(b) if b["tipo"] == "texto" else fila_numerica(b)
        if b["tipo"] == "numero" and fila["unidad"] and UNIDAD_DE_EDAD_REGEX.fullmatch(fila["unidad"]):
            continue  # banda por edad ("4 a 6 AÑOS"), no es un resultado
        if b["tipo"] == "numero" and b["inicio"]["unidad"] == "-" and re.fullmatch(NUMERO_REGEX, (b["inicio"]["resto"] or "").strip()):
            # "MUJER 35 - 105" (valor, "-" y un solo numero mas): rango por sexo o edad, no un resultado. Se avisa como linea sin leer de la prueba anterior.
            if filas:
                sin_leer.append({"despues_de": filas[-1]["analito"], "linea": b["inicio"].string.rsplit(" -", 1)[0] + " - " + b["inicio"]["resto"]})
            continue
        filas.append(fila)
        sin_leer += [{"despues_de": fila["analito"], "linea": l} for l in lineas_sin_leer(b, fila)]
    return filas, sin_leer
 
 
# ================================================================== 4. catalogo de pruebas
def normalizar_nombre(nombre):
    """Nombre comparable: MAYUSCULAS, sin tildes, puntos ni signos. 'Glóbulos Blancos' -> 'GLOBULOS BLANCOS'."""
    t = unicodedata.normalize("NFD", (nombre or "").upper())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    t = t.replace(".", "")  # S.G.O.T. = SGOT, L.H = LH: un punto nunca separa palabras
    return re.sub(r"[^A-Z0-9]+", " ", t).strip()
 
 
def normalizar_unidad(unidad):
    """Unidad comparable: minusculas, sin espacios, µ -> u y sinonimos unificados ('Thousand/uL' -> '10^3/ul')."""
    u = (unidad or "").lower().replace("µ", "u").replace("μ", "u").replace("²", "2").replace("³", "3").replace(",", ".")
    u = re.sub(r"\s+", "", u)
    return UNIDADES_EQUIVALENTES.get(u, u)
 
 
def cargar_catalogo(ruta: Path = CATALOGO_CSV):
    """Lee catalogo_pruebas.csv y devuelve una lista de pruebas (dicts listos para buscar).
 
    Tolera un CSV editado a mano: filas con columnas de menos al final (se toman como vacias),
    lineas en blanco y el BOM que agregan algunos programas (Excel) al guardar.
    """
    catalogo = []
    with open(ruta, encoding="utf-8-sig", newline="") as f:
        for fila in csv.DictReader(f):
            fila = {k: (v or "").strip() for k, v in fila.items() if k}  # None -> "" (columna faltante)
            if not fila.get("prueba"):
                continue
            conversiones = {}
            for par in filter(None, fila.get("conversiones", "").split("|")):
                unidad, factor = par.rsplit("*", 1)
                conversiones[normalizar_unidad(unidad)] = float(factor)
            nombres = [fila["prueba"]] + fila.get("nombres", "").split("|")
            catalogo.append({
                "prueba": fila["prueba"],
                "unidad": fila.get("unidad", ""),
                "unidad_norm": normalizar_unidad(fila.get("unidad", "")),
                "nombres": {normalizar_nombre(n) for n in nombres if n.strip()},
                "cualitativa": fila.get("cualitativa", "").lower() == "si",
                "conversiones": conversiones,  # unidad -> factor para pasar el valor a la unidad estandar
                "acepta_texto": fila.get("acepta_texto", "").lower() == "si",
            })
    return catalogo
 
 
def buscar_prueba(nombre, unidad, es_texto, catalogo):
    """Busca una prueba en el catalogo. Devuelve (prueba, factor, sugerencia).
 
    - Si la encuentra: (prueba, factor para convertir el valor a la unidad estandar, None).
    - Si no: (None, 1.0, sugerencia) donde sugerencia es el nombre de una prueba parecida o None.
 
    El nombre debe coincidir exactamente (ya sin tildes ni mayusculas). La unidad desempata
    cuando un nombre sirve para dos pruebas (NEUTROFILOS: conteo en 10^3/uL o porcentaje en %).
    Los resultados de texto solo se unen a pruebas sin unidad (o marcadas acepta_texto) para que
    GLUCOSA NEGATIVO (orina) no caiga en la glucosa de la sangre.
    """
    nombre_n, unidad_n = normalizar_nombre(nombre), normalizar_unidad(unidad)
 
    def acepta(p):
        if es_texto:
            return p["unidad_norm"] == "" or p["acepta_texto"]
        return p["unidad_norm"] == unidad_n or unidad_n in p["conversiones"]
 
    # "LEUCOCITOS (WBC)" se busca como esta, luego "LEUCOCITOS" y luego "WBC": no hace falta un alias por cada forma
    variantes = [nombre_n]
    entre_parentesis = re.match(r"^(.*?)\s*\((.+?)\)\s*$", nombre or "")
    if entre_parentesis:
        variantes += [normalizar_nombre(entre_parentesis[1]), normalizar_nombre(entre_parentesis[2])]
    variantes += [v.replace(" ", "") for v in variantes]  # "G G T" = "GGT"
    variantes = [v for i, v in enumerate(variantes) if v and v not in variantes[:i]]
 
    primera_con_nombre = None
    for variante in variantes:
        candidatas = [p for p in catalogo if variante in p["nombres"]]
        primera_con_nombre = primera_con_nombre or (candidatas[0] if candidatas else None)
        for p in candidatas:  # primero la unidad estandar, luego una unidad convertible
            if acepta(p) and (es_texto or p["unidad_norm"] == unidad_n):
                return p, 1.0, None
        for p in candidatas:
            if acepta(p):
                return p, (1.0 if es_texto else p["conversiones"][unidad_n]), None
 
    if primera_con_nombre:  # el nombre existe pero la unidad no encaja
        return None, 1.0, f"{primera_con_nombre['prueba']} (unidad distinta)"
 
    mejor, mejor_puntaje = None, PARECIDO_MINIMO  # nombre desconocido: sugerir el mas parecido
    for p in catalogo:
        if not acepta(p):
            continue
        puntaje = max(difflib.SequenceMatcher(None, nombre_n, n).ratio() for n in p["nombres"])
        if puntaje >= mejor_puntaje:
            mejor, mejor_puntaje = p["prueba"], puntaje
    return None, 1.0, mejor
 
 
# ================================================================== 5. juntar los documentos
def redondear(valor, factor):
    """Aplica el factor de conversion y redondea; sin factor deja el numero como esta."""
    if valor is None or factor == 1.0:
        return valor
    return round(valor * factor, 3)
 
 
def parece_unidad(unidad, unidades_conocidas):
    """True si el texto es una unidad de medida de verdad: lleva %, '/' o '^' (g/dL, 10^3/uL, %),
    o es una unidad que ya usa el catalogo (fL, pg...). Asi 'PUNTA' o 'C.C.' de una direccion no cuentan."""
    u = normalizar_unidad(unidad)
    return bool(u) and (bool(re.search(r"[%/^]", u)) or u in unidades_conocidas)
 
 
def armar_pruebas(documentos, catalogo):
    """Junta los resultados de todos los documentos en una lista de pruebas (ver crear_excel).
 
    documentos: lista de (fecha: datetime.date, filas) con las filas de filas_de_lineas().
    Devuelve (pruebas, sin_reconocer):
      pruebas       una entrada por prueba, con sus valores por mes (clave: primer dia del mes); en el orden del catalogo
                    (las pruebas que no estan en el catalogo van al final).
      sin_reconocer pruebas que no estan en el catalogo: [{"nombre", "unidad", "sugerencia", "en_excel", "archivos"}].
                    Una prueba desconocida entra al Excel con su nombre original si trae rango, una
                    unidad de medida (%, g/dL, 10^3/uL...), no trae unidad o es de texto. Solo se deja
                    fuera si su "unidad" no parece una unidad ('PUNTA', 'y': texto de un encabezado).
 
    Los documentos se recorren de el mas antiguo al mas reciente, asi el rango final es el del mas reciente.
    """
    orden_catalogo = {p["prueba"]: i for i, p in enumerate(catalogo)}
    unidades_conocidas = {p["unidad_norm"] for p in catalogo} | {u for p in catalogo for u in p["conversiones"]}
    acumulado, sin_reconocer = {}, {}
 
    for fecha, filas in sorted(documentos, key=lambda d: d[0]):
        mes = fecha.replace(day=1)  # una columna por mes; si hay varias pruebas en un mes, queda la mas reciente
        for f in filas:
            es_texto = f["valor_texto"] is not None
            p, factor, sugerencia = buscar_prueba(f["analito"], f["unidad"], es_texto, catalogo)
            tiene_rango = f["ref_min"] is not None or f["ref_max"] is not None
 
            # Prueba de tipo positivo/negativo que el laboratorio dio en numero (Hepatitis C 0.05, limite "< 1.0"):
            # se compara con el limite de ESA misma fila.
            if p and p["cualitativa"] and not es_texto and f["valor"] is not None and f["ref_max"] is not None:
                f = {**f, "resultado": "Negativo" if f["valor"] < f["ref_max"] else "Positivo"}
                es_texto = True
 
            if p:
                prueba, unidad, orden = p["prueba"], p["unidad"], orden_catalogo[p["prueba"]]
            else:
                en_excel = es_texto or tiene_rango or not f["unidad"] or parece_unidad(f["unidad"], unidades_conocidas)
                clave = (normalizar_nombre(f["analito"]), normalizar_unidad(f["unidad"]))
                entrada = sin_reconocer.setdefault(clave, {"nombre": f["analito"], "unidad": f["unidad"] or "",
                                                           "sugerencia": sugerencia, "en_excel": en_excel,
                                                           "archivos": []})
                if f.get("archivo") and f["archivo"] not in entrada["archivos"]:
                    entrada["archivos"].append(f["archivo"])
                if not en_excel:
                    continue
                prueba, unidad, orden = f["analito"], f["unidad"] or "", 10_000 + len(acumulado)
 
            fila = acumulado.setdefault((prueba, unidad), {
                "Prueba": prueba, "Unidad": unidad, "Rango mín": None, "Rango máx": None,
                "valores": {}, "orden": orden})
 
            if es_texto:  # Positivo / Negativo claros; lo demas tal como lo imprimio el laboratorio
                fila["valores"][mes] = f["resultado"] or f["valor_texto"].capitalize()
            else:
                valor = redondear(f["valor"], factor)
                fila["valores"][mes] = f'{f["op"]}{valor}' if f.get("op") else valor  # "<10.0" queda como texto
            if tiene_rango:
                fila["Rango mín"] = redondear(f["ref_min"], factor)
                fila["Rango máx"] = redondear(f["ref_max"], factor)
 
    pruebas = sorted(acumulado.values(), key=lambda p: p["orden"])
    return pruebas, list(sin_reconocer.values())
 
 
# ================================================================== 6. Excel y carpeta de la persona
def listar_pdfs(carpeta_persona: Path):
    """Devuelve los PDFs de una persona, del primero al ultimo que se subio.
 
    Los nombres en disco empiezan con la fecha y hora de subida, asi que ordenar por nombre
    es ordenar por antiguedad. Devuelve una lista vacia si la persona no tiene PDFs.
    """
    return sorted((carpeta_persona / "pdfs").glob("*.pdf"))
 
 
def crear_excel(destino: Path, pruebas: list = None, sin_leer: list = None, sin_reconocer: list = None) -> Path:
    """Escribe el Excel de resultados a traves del tiempo y devuelve su ruta.
 
    Parametros:
      destino: donde guardar el .xlsx (se sobrescribe; la carpeta se crea si falta).
      pruebas: lista con una entrada por prueba. Cada entrada es un dict con las llaves de
               COLUMNAS y una llave "valores" que mapea cada fecha a su resultado:
                 {"Prueba": "Hemoglobina", "Unidad": "g/dL", "Rango mín": 13.5, "Rango máx": 17.5,
                  "valores": {date(2025, 1, 15): 14.2, date(2025, 7, 20): 14.8}}
               Las fechas deben ser datetime.date. Si es None o esta vacia, el Excel queda
               solo con las columnas fijas (sin filas ni fechas).
 
    Las columnas de fechas salen ordenadas de la mas antigua a la mas reciente; si una prueba
    no se midio en una fecha, esa celda queda vacia.
 
    sin_leer / sin_reconocer: avisos de analizar_usuario. Si traen algo, se agregan como hojas
    "Sin leer" y "Sin reconocer" (si estan vacios no se crea la hoja).
    """
    pruebas = pruebas or []
    fechas = sorted({f for p in pruebas for f in p.get("valores", {})})
 
    wb = Workbook()
    hoja = wb.active
    hoja.title = "Resultados"
    hoja.append(COLUMNAS + fechas)
    for p in pruebas:
        hoja.append([p.get(col) for col in COLUMNAS] + [p.get("valores", {}).get(f) for f in fechas])
 
    # Formato: encabezados en negrita, meses como mm/aaaa, anchos, y fila/columna fijas al desplazarse.
    for celda in hoja[1]:
        celda.font = Font(bold=True)
    for celda in hoja[1][len(COLUMNAS):]:
        celda.number_format = "MM/YYYY"
        celda.alignment = Alignment(horizontal="center")
    for i in range(len(COLUMNAS) + len(fechas)):
        ancho = ANCHOS[i] if i < len(COLUMNAS) else ANCHO_FECHA
        hoja.column_dimensions[get_column_letter(i + 1)].width = ancho
    hoja.freeze_panes = f"{get_column_letter(len(COLUMNAS) + 1)}2"
 
    for fila in hoja.iter_rows(min_row=2, max_col=1):  # nombres de las pruebas en negrita
        fila[0].font = Font(bold=True)
 
    # En rojo: numeros fuera del rango de su fila (rango = el del documento mas reciente) y resultados "Positivo".
    rojo = Font(color="FF0000", bold=True)
    for fila in hoja.iter_rows(min_row=2):
        minimo, maximo = fila[2].value, fila[3].value
        for celda in fila[len(COLUMNAS):]:
            v = celda.value
            if isinstance(v, (int, float)):
                fuera = (minimo is not None and v < minimo) or (maximo is not None and v > maximo)
            else:
                fuera = v == "Positivo"
            if fuera:
                celda.font = rojo
 
    # Hojas de avisos para ajustar el programa o el catalogo (solo si hay algo que avisar).
    if sin_leer:
        avisos = wb.create_sheet("Sin leer")
        avisos.append(["Archivo", "Después de la prueba", "Línea que no se pudo leer"])
        for a in sin_leer:
            avisos.append([a["archivo"], a["despues_de"], a["linea"]])
        for letra, ancho in zip("ABC", (38, 34, 70)):
            avisos.column_dimensions[letra].width = ancho
    if sin_reconocer:
        avisos = wb.create_sheet("Sin reconocer")
        avisos.append(["Nombre en el PDF", "Unidad", "¿Será esta prueba del catálogo?", "¿Está en Resultados?", "Documento(s)"])
        for r in sin_reconocer:
            avisos.append([r["nombre"], r["unidad"], r["sugerencia"], "sí" if r["en_excel"] else "no",
                           ", ".join(r.get("archivos", []))])
        for letra, ancho in zip("ABCDE", (38, 12, 38, 20, 70)):
            avisos.column_dimensions[letra].width = ancho
    for h in wb.worksheets[1:]:
        for celda in h[1]:
            celda.font = Font(bold=True)
 
    # Todo texto se guarda como texto (si empieza con "=" no se vuelve formula) y sin caracteres invalidos.
    for hoja_i in wb.worksheets:
        for fila in hoja_i.iter_rows():
            for celda in fila:
                if isinstance(celda.value, str):
                    celda.value = ILLEGAL_CHARACTERS_RE.sub("", celda.value)
                    celda.data_type = "s"
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino
 
 
def analizar_usuario(carpeta_persona: Path, solo_primero: bool = None):
    """Analiza los resultados de una persona y escribe su Excel. Devuelve un resumen (dict).
 
    Parametros:
      carpeta_persona: carpeta de la persona, por ejemplo /mnt/disk/labresults/mama
      solo_primero:    True = solo el primer documento, False = todos,
                       None = lo que diga SOLO_PRIMERO.
 
    Devuelve un dict con las claves que usa app.py:
      excel         ruta del .xlsx creado
      total         cuantos PDFs tiene la persona
      analizados    cuantos se analizaron (con texto y con fecha)
      solo_primero  el modo que se uso
      sin_texto     nombres de PDFs sin texto (escaneados) o que no se pudieron abrir
    y ademas:
      sin_fecha     nombres de PDFs donde no se encontro la fecha de la muestra (no se analizan,
                    porque sin fecha no se pueden poner en la linea de tiempo)
      sin_reconocer pruebas que no estan en catalogo_pruebas.csv (ver armar_pruebas)
      sin_leer      lineas que parecen datos pero no se pudieron leer, para ajustar el programa con
                    formatos nuevos: [{"archivo", "despues_de", "linea"}]. Tambien salen en el
                    Excel (hojas "Sin leer" y "Sin reconocer") y se imprimen en la consola.
 
    Lanza ValueError si la persona no tiene PDFs.
    """
    if solo_primero is None:
        solo_primero = SOLO_PRIMERO
    pdfs = listar_pdfs(carpeta_persona)
    if not pdfs:
        raise ValueError("Esta persona todavía no tiene PDFs para analizar.")
    elegidos = pdfs[:1] if solo_primero else pdfs
 
    leidos, sin_texto = [], []
    for pdf in elegidos:
        try:
            lineas = leer_lineas(pdf)
        except Exception:  # PDF danado o protegido
            lineas = []
        if len(" ".join(lineas)) < MIN_CARACTERES:
            sin_texto.append(pdf.name)
        else:
            leidos.append((pdf, lineas))
 
    # Formato de las fechas ambiguas (01/04/2014): lo que usan los demas documentos de la persona
    votos = [votos_formato_fecha(lineas) for _, lineas in leidos]
    carpeta_dia_primero = sum(d for d, _ in votos) > sum(m for _, m in votos)
 
    documentos, sin_fecha, sin_leer = [], [], []
    for (pdf, lineas), (dia_mes, mes_dia) in zip(leidos, votos):
        fecha = buscar_fecha(lineas, dia_mes > mes_dia if dia_mes != mes_dia else carpeta_dia_primero)
        if not fecha:
            sin_fecha.append(pdf.name)
            continue
        filas, no_leidas = leer_documento(lineas)
        for fila in filas:
            fila["archivo"] = pdf.name  # para decir en que documento estaba cada prueba
        documentos.append((fecha, filas))
        sin_leer += [{"archivo": pdf.name, **n} for n in no_leidas]
        if no_leidas:
            print(f"[analizar_resultado] {pdf.name}: {len(no_leidas)} linea(s) sin leer")
            for n in no_leidas:
                print(f"    No se agrego al Excel: {n['linea']!r} (debajo de {n['despues_de']!r})")
 
    for nombre in sin_texto:
        print(f"[analizar_resultado] NO ANALIZADO {nombre}: sin texto (escaneado, danado o protegido)")
    for nombre in sin_fecha:
        print(f"[analizar_resultado] NO ANALIZADO {nombre}: no se encontro la fecha de la muestra")
 
    pruebas, sin_reconocer = armar_pruebas(documentos, cargar_catalogo())
    excel = crear_excel(carpeta_persona / "excel" / "resultados.xlsx", pruebas, sin_leer, sin_reconocer)
 
    return {
        "excel": excel,
        "total": len(pdfs),
        "analizados": len(documentos),
        "solo_primero": solo_primero,
        "sin_texto": sin_texto,
        "sin_fecha": sin_fecha,
        "sin_reconocer": sin_reconocer,
        "sin_leer": sin_leer,
    }
 
 
def describir_linea_sin_leer(linea: str) -> str:
    """Dice que parece ser una linea que no se pudo leer: un rango de referencia o un resultado."""
    if INTERVALO_REGEX.search(linea) or LIMITE_REGEX.search(linea):
        return "parece un rango de referencia"
    return "parece un resultado o una nota con numeros"
 
 
def avisos_de(resultado: dict) -> list:
    """Junta todo lo que pudo faltar en el analisis, para mostrarlo en la pagina web.
 
    Devuelve una lista de grupos: [{"titulo": texto, "detalle": [texto, ...]}]. Vacia si todo se leyo bien.
    Los textos son planos (sin HTML): la plantilla se encarga de escaparlos.
    """
    grupos = []
    if resultado.get("sin_texto"):
        grupos.append({"titulo": "PDFs sin texto (escaneados?). No se analizaron:",
                       "detalle": list(resultado["sin_texto"])})
    if resultado.get("sin_fecha"):
        grupos.append({"titulo": "PDFs donde no se encontro la fecha de la muestra. No se analizaron:",
                       "detalle": list(resultado["sin_fecha"])})
    por_archivo = {}
    for n in resultado.get("sin_leer", []):
        por_archivo.setdefault(n["archivo"], []).append(
            f"No se agregó al Excel «{n['linea']}» ({describir_linea_sin_leer(n['linea'])}, estaba debajo de «{n['despues_de']}»)")
    if por_archivo:
        detalle = [f"{archivo}: {linea}" for archivo, lineas in por_archivo.items() for linea in lineas]
        grupos.append({"titulo": "Lineas con datos que no se agregaron al Excel:", "detalle": detalle})
    if resultado.get("sin_reconocer"):
        texto = lambda r: (f"{r['nombre']} ({r['unidad'] or 'sin unidad'})"
                           + (f" - en: {', '.join(r['archivos'])}" if r.get("archivos") else ""))
        en_excel = [texto(r) for r in resultado["sin_reconocer"] if r.get("en_excel")]
        fuera = [texto(r) for r in resultado["sin_reconocer"] if not r.get("en_excel")]
        if en_excel:
            grupos.append({"titulo": "Pruebas que no estan en el catalogo (entraron al Excel con su nombre original):",
                           "detalle": en_excel})
        if fuera:
            grupos.append({"titulo": "Lineas con un numero y una 'unidad' que no parece unidad (no entraron al Excel; seguro texto del encabezado):",
                           "detalle": fuera})
    return grupos
 