"""Analisis de resultados de laboratorio: PDFs -> Excel con los resultados a traves del tiempo.
 
La pagina web (app.py) llama a  analizar_usuario(carpeta_persona).
 
ESTADO ACTUAL: solo crea un Excel de resultados VACIO (solo las columnas fijas). Todavia no
lee los PDFs; eso es lo siguiente. Los parametros ya estan listos para cuando se use.
 
Entrada (futura): /mnt/disk/labresults/<persona>/pdfs/*.pdf
Salida           : /mnt/disk/labresults/<persona>/excel/resultados.xlsx  (se sobrescribe en cada analisis)
 
Formato del Excel (hoja "Resultados"): una fila por prueba y una columna por fecha.
 
  Prueba             | Unidad | Rango mín | Rango máx | 15/01/2025 | 20/07/2025 | 18/12/2025
  Hemoglobina        | g/dL   | 13.5      | 17.5      | 14.2       | 14.8       | 15.0
  Glucosa en ayunas  | mg/dL  | 70        | 99        | 95         | 104        | 92
 
Las columnas de fechas se agregan solas, de la mas antigua a la mas reciente.
El rango mín/máx de cada prueba debe ser el del documento mas reciente.
"""
from datetime import date
from pathlib import Path
 
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
 
# TODO: cuando se lean los PDFs, agregar:  import pdfplumber
 
# Modo prueba: True = usar solo el primer documento de la persona; False = todos.
# app.py lee esta constante para avisarlo en la pagina.
SOLO_PRIMERO = True
 
# Columnas fijas del Excel, a la izquierda. Despues va una columna por cada fecha.
# Tambien son las llaves de cada prueba en crear_excel(). Se pueden cambiar.
COLUMNAS = ["Prueba", "Unidad", "Rango mín", "Rango máx"]
ANCHOS = [32, 10, 11, 11]  # ancho de cada columna fija
ANCHO_FECHA = 12
 
 
def listar_pdfs(carpeta_persona: Path):
    """Devuelve los PDFs de una persona, del primero al ultimo que se subio.
 
    Los nombres en disco empiezan con la fecha y hora de subida, asi que ordenar por nombre
    es ordenar por antiguedad. Devuelve una lista vacia si la persona no tiene PDFs.
    """
    return sorted((carpeta_persona / "pdfs").glob("*.pdf"))
 
 
def crear_excel(destino: Path, pruebas: list = None) -> Path:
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
    """
    pruebas = pruebas or []
    fechas = sorted({f for p in pruebas for f in p.get("valores", {})})
 
    wb = Workbook()
    hoja = wb.active
    hoja.title = "Resultados"
    hoja.append(COLUMNAS + fechas)
    for p in pruebas:
        hoja.append([p.get(col) for col in COLUMNAS] + [p.get("valores", {}).get(f) for f in fechas])
 
    # Formato: encabezados en negrita, fechas como dd/mm/aaaa, anchos, y fila/columna fijas al desplazarse.
    for celda in hoja[1]:
        celda.font = Font(bold=True)
    for celda in hoja[1][len(COLUMNAS):]:
        celda.number_format = "DD/MM/YYYY"
        celda.alignment = Alignment(horizontal="center")
    for i in range(len(COLUMNAS) + len(fechas)):
        ancho = ANCHOS[i] if i < len(COLUMNAS) else ANCHO_FECHA
        hoja.column_dimensions[get_column_letter(i + 1)].width = ancho
    hoja.freeze_panes = f"{get_column_letter(len(COLUMNAS) + 1)}2"
 
    # Todo texto se guarda como texto (si empieza con "=" no se vuelve formula) y sin caracteres invalidos.
    for fila in hoja.iter_rows():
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
      excel        ruta del .xlsx creado
      total        cuantos PDFs tiene la persona
      analizados   cuantos se analizaron (0 por ahora: todavia no se leen los PDFs)
      solo_primero el modo que se uso
      sin_texto    nombres de PDFs sin texto (vacio por ahora)
 
    Lanza ValueError si la persona no tiene PDFs.
    """
    if solo_primero is None:
        solo_primero = SOLO_PRIMERO
    pdfs = listar_pdfs(carpeta_persona)
    if not pdfs:
        raise ValueError("Esta persona todavía no tiene PDFs para analizar.")
    elegidos = pdfs[:1] if solo_primero else pdfs  # documentos que se leeran cuando exista el analisis
 
    # TODO: leer cada PDF de `elegidos`, armar la lista `pruebas` (ver crear_excel) y pasarsela.
    excel = crear_excel(carpeta_persona / "excel" / "resultados.xlsx")
 
    return {
        "excel": excel,
        "total": len(pdfs),
        "analizados": 0,
        "solo_primero": solo_primero,
        "sin_texto": [],
    }
 