"""Pagina basica para subir PDFs de laboratorio.
 
Sin login: se elige el usuario de una lista y cualquiera puede agregar personas nuevas.
Solo se puede abrir desde la red de la casa.
 
Guarda documentos en /mnt/disk/labresults/<usuario>/pdfs/  (cada carpeta dentro de labresults es una persona)
 
Ejecutar:  python3 app.py   y abrir  http://IP-DEL-PI:8000
Cada persona puede guardar su enlace:  http://IP-DEL-PI:8000/?u=mama
 
Rutas:
  GET  /                       pagina principal (elegir persona, subir, ver archivos, analizar)
  POST /agregar                crea una persona nueva
  POST /subir                  sube uno o varios PDFs a la carpeta de la persona
  GET  /archivo/<u>/<nombre>   descarga un PDF
  POST /analizar               analiza los PDFs de la persona y genera el Excel
  GET  /excel/<u>              descarga el Excel del ultimo analisis
 
Nota: en disco cada PDF se guarda con un prefijo de fecha y hora (20261218-144605_nombre.pdf)
para no pisar archivos con el mismo nombre y saber cual se subio primero. En la pagina y al
descargar se muestra el nombre limpio, sin ese prefijo.
"""
import json
import os
import re
import threading
import time
import unicodedata
from pathlib import Path
 
from flask import Flask, redirect, render_template_string, request, send_from_directory, url_for
from werkzeug.utils import secure_filename
 
# El analisis vive en analizar_resultado.py (debe estar en la misma carpeta que este archivo).
# Si faltan librerias (pdfplumber, openpyxl) la pagina sigue funcionando para subir PDFs.
try:
    import analizar_resultado
    ERROR_ANALIZAR = None
except ImportError as e:
    analizar_resultado = None
    ERROR_ANALIZAR = str(e)
analisis_lock = threading.Lock()  # un solo analisis a la vez: el Pi tiene poca memoria
 
# TODO: agregar login (usuario y contrasena por persona) para que cada quien solo vea
# lo suyo. Mientras tanto, cualquiera dentro de la red de la casa puede elegir o agregar
# cualquier usuario y ver sus archivos; la seguridad depende de que la pagina solo se abra
# desde la casa (no abrir el puerto 8000 en el router).
 
BASE = Path(os.environ.get("LABS_DIR", "/mnt/disk"))  # el disco USB/Hard Drive
LABS = BASE / "labresults"  # aqui viven las carpetas de cada persona
LIMITE_GB = 5  # limite de PDFs por persona
LIMITE = LIMITE_GB * 1024**3
 
try:
    LABS.mkdir(parents=True, exist_ok=True)
except OSError as e:
    raise SystemExit(f"No puedo usar {LABS} ({e}). Revisa: df -h {BASE} y sudo chown $USER:$USER {BASE}")
if not os.access(LABS, os.W_OK):
    raise SystemExit(f"Sin permiso para escribir en {LABS}. Ejecuta: sudo chown -R $USER:$USER {LABS}")
if not os.path.ismount(BASE):
    print(f"AVISO: {BASE} no es un disco montado; se guarda en la microSD. Revisa con: df -h {BASE}")
 
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB por envio
 
HTML = """<!DOCTYPE html>
<html lang="es"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Laboratorios</title></head>
<body style="font-family: sans-serif; max-width: 700px; margin: 2rem auto; padding: 0 1rem;">
<h1>Análisis de laboratorio</h1>
{% if msg %}<p><b>{{ msg }}</b></p>{% endif %}
 
{% if usuarios %}
<form action="/" method="get">
  <label>¿Quién eres?
    <select name="u" onchange="this.form.submit()">
      {% for x in usuarios %}<option value="{{ x }}" {% if x == usuario %}selected{% endif %}>{{ x }}</option>{% endfor %}
    </select>
  </label>
  <noscript><button type="submit">Ver</button></noscript>
</form>
{% endif %}
 
<form action="/agregar" method="post">
  <p>¿No estás en la lista? Agrégate:
    <input type="text" name="nombre" placeholder="ej: mama" maxlength="30" required>
    <button type="submit">Agregar persona</button></p>
</form>
 
{% if usuario %}
<hr>
<form action="/subir" method="post" enctype="multipart/form-data">
  <input type="hidden" name="usuario" value="{{ usuario }}">
  <p><input type="file" name="archivos" accept=".pdf" multiple required></p>
  <p><button type="submit">Subir como {{ usuario }}</button></p>
</form>
 
<h2>Archivos de {{ usuario }} ({{ archivos|length }})</h2>
<p>Espacio usado: {{ uso }}</p>
<ul>
{% for real, visible in archivos %}
  <li><a href="/archivo/{{ usuario|urlencode }}/{{ real|urlencode }}">{{ visible }}</a></li>
{% else %}
  <li>Todavía no hay archivos.</li>
{% endfor %}
</ul>
 
{% if archivos %}
<hr>
<form action="/analizar" method="post">
  <input type="hidden" name="usuario" value="{{ usuario }}">
  <button type="submit">Analizar resultados de {{ usuario }}</button>
  {% if modo_prueba %}<br><small>Modo prueba: por ahora solo analiza el primer documento.</small>{% endif %}
</form>
{% endif %}
{% if excel %}<p>Último análisis ({{ excel }}): <a href="/excel/{{ usuario|urlencode }}">Descargar Excel</a></p>{% endif %}
{% if avisos %}
<h3>⚠ Avisos del último análisis</h3>
{% for g in avisos %}
<details {% if loop.index <= 2 %}open{% endif %}><summary><b>{{ g.titulo }}</b> ({{ g.detalle|length }})</summary>
  <ul>{% for d in g.detalle %}<li><small>{{ d }}</small></li>{% endfor %}</ul>
</details>
{% endfor %}
{% endif %}
{% else %}
<p>Todavía no hay personas. Agrega la primera arriba.</p>
{% endif %}
</body></html>"""
 
 
def carpeta(usuario: str) -> Path:
    """Carpeta donde se guardan los PDFs de una persona: /mnt/disk/labresults/<usuario>/pdfs.
 
    No la crea; solo arma la ruta. `usuario` debe venir ya validado (ver listar_usuarios).
    """
    return LABS / usuario / "pdfs"
 
 
def usado(usuario: str) -> int:
    """Devuelve cuantos bytes ocupan en total los PDFs de una persona (para el limite de GB)."""
    return sum(p.stat().st_size for p in carpeta(usuario).glob("*.pdf"))
 
 
def tam_legible(n: int) -> str:
    """Convierte bytes a texto facil de leer: 350000 -> '342 KB', 7340032 -> '7.0 MB', etc."""
    if n < 1024**2:
        return f"{n / 1024:.0f} KB"
    if n < 1024**3:
        return f"{n / 1024**2:.1f} MB"
    return f"{n / 1024**3:.2f} GB"
 
 
def nombre_visible(nombre: str) -> str:
    """Quita el prefijo de fecha y hora que se agrega al guardar.
 
    '20261218-144605_Examen_de_sangre.pdf' -> 'Examen_de_sangre.pdf'.
    Si el nombre no trae prefijo, lo devuelve igual. Solo cambia lo que se muestra;
    el archivo en disco conserva su nombre completo.
    """
    return re.sub(r"^\d{8}-\d{6}(?:-\d+)?_", "", nombre)
 
 
def listar_usuarios():
    """Devuelve la lista (ordenada) de personas: las carpetas que hay dentro de labresults."""
    return sorted(p.name for p in LABS.iterdir() if p.is_dir() and not p.name.startswith("."))
 
 
def limpiar_nombre(texto: str) -> str:
    """Convierte lo que escribe la persona en un nombre de carpeta valido.
 
    'Mamá López' -> 'mama_lopez'. Quita tildes, pasa a minusculas, cambia espacios por '_'
    y borra simbolos. Devuelve '' si el resultado no tiene entre 2 y 30 letras, numeros, '-' o '_'.
    """
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
    texto = re.sub(r"\s+", "_", texto.strip().lower())
    texto = re.sub(r"[^a-z0-9_-]", "", texto)
    if not re.fullmatch(r"[a-z0-9_-]{2,30}", texto):
        return ""
    return texto
 
 
def ruta_avisos(usuario: str) -> Path:
    """Archivo donde se guardan los avisos del ultimo analisis: <persona>/excel/avisos.json."""
    return LABS / usuario / "excel" / "avisos.json"
 
 
def guardar_avisos(usuario: str, resultado: dict) -> None:
    """Guarda los avisos del analisis (PDFs que fallaron, lineas sin leer...) para mostrarlos en la pagina.
 
    Se guardan en disco para que sigan ahi al recargar la pagina. Si no hay avisos, borra el archivo.
    """
    ruta = ruta_avisos(usuario)
    avisos = analizar_resultado.avisos_de(resultado)
    for grupo in avisos:  # mostrar los nombres limpios, sin el prefijo de fecha y hora
        grupo["detalle"] = [re.sub(r"\b\d{8}-\d{6}(?:-\d+)?_", "", d) for d in grupo["detalle"]]
    if avisos:
        ruta.parent.mkdir(parents=True, exist_ok=True)
        ruta.write_text(json.dumps(avisos, ensure_ascii=False), encoding="utf-8")
    else:
        ruta.unlink(missing_ok=True)
 
 
def leer_avisos(usuario: str) -> list:
    """Lee los avisos guardados del ultimo analisis. Devuelve [] si no hay o el archivo esta danado."""
    try:
        return json.loads(ruta_avisos(usuario).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []
 
 
@app.get("/")
def inicio():
    """Pagina principal.
 
    Parametros en la URL: ?u=<persona> (si falta o no existe, usa la primera de la lista)
    y ?msg=<texto> (aviso que se muestra arriba). Muestra los archivos de la persona con su
    nombre limpio (el enlace usa el nombre real), el espacio usado y, si ya hubo un analisis,
    el enlace al Excel.
    """
    usuarios = listar_usuarios()
    usuario = request.args.get("u")
    if usuario not in usuarios:
        usuario = usuarios[0] if usuarios else None
    nombres = sorted((p.name for p in carpeta(usuario).glob("*.pdf")), reverse=True) if usuario else []
    archivos = [(n, nombre_visible(n)) for n in nombres]  # (nombre real en disco, nombre para mostrar)
    uso = f"{tam_legible(usado(usuario))} de {LIMITE_GB} GB" if usuario else ""
    excel = None
    if usuario:
        ruta_excel = LABS / usuario / "excel" / "resultados.xlsx"
        if ruta_excel.is_file():
            excel = time.strftime("%Y-%m-%d %H:%M", time.localtime(ruta_excel.stat().st_mtime))
    modo_prueba = analizar_resultado.SOLO_PRIMERO if analizar_resultado else True
    return render_template_string(
        HTML, usuarios=usuarios, usuario=usuario, archivos=archivos, uso=uso, excel=excel,
        modo_prueba=modo_prueba, msg=request.args.get("msg"),
        avisos=leer_avisos(usuario) if usuario else [],
    )
 
 
@app.post("/agregar")
def agregar():
    """Crea una persona nueva a partir del nombre escrito en el formulario.
 
    Crea /mnt/disk/labresults/<nombre>/pdfs. Si el nombre no sirve, vuelve a la pagina con un aviso.
    """
    nombre = limpiar_nombre(request.form.get("nombre", ""))
    if not nombre:
        return redirect(url_for("inicio", msg="Nombre no válido: usa 2-30 letras o números."))
    carpeta(nombre).mkdir(parents=True, exist_ok=True)
    return redirect(url_for("inicio", u=nombre, msg=f"Persona agregada: {nombre}"))
 
 
@app.post("/subir")
def subir():
    """Guarda los PDFs enviados en la carpeta de la persona elegida.
 
    Solo acepta archivos que terminen en .pdf y empiecen con la firma de PDF. Rechaza los que
    harian pasar a la persona del limite de LIMITE_GB. En disco el archivo queda como
    'AAAAMMDD-HHMMSS_nombre.pdf' (ver nota al inicio del archivo).
    """
    usuario = request.form.get("usuario", "")
    if usuario not in listar_usuarios():
        return redirect(url_for("inicio", msg="Elige una persona de la lista."))
    destino = carpeta(usuario)
    ocupado = usado(usuario)
    ok = bad = lleno = 0
    for f in request.files.getlist("archivos"):
        nombre = secure_filename(f.filename or "")
        if not nombre.lower().endswith(".pdf") or f.stream.read(5) != b"%PDF-":
            bad += 1
            continue
        f.stream.seek(0, os.SEEK_END)
        tam = f.stream.tell()
        f.stream.seek(0)
        if ocupado + tam > LIMITE:  # pasaria el limite por persona
            lleno += 1
            continue
        f.save(destino / f"{time.strftime('%Y%m%d-%H%M%S')}_{nombre}")
        ocupado += tam
        ok += 1
    msg = f"Subidos: {ok}. Rechazados (no son PDF): {bad}."
    if lleno:
        msg += f" Sin espacio (límite de {LIMITE_GB} GB por persona): {lleno}."
    return redirect(url_for("inicio", u=usuario, msg=msg))
 
 
@app.get("/archivo/<usuario>/<nombre>")
def archivo(usuario, nombre):
    """Descarga un PDF de una persona. `nombre` es el nombre real en disco (con prefijo).
 
    El archivo se descarga con el nombre limpio, sin el prefijo de fecha.
    """
    if usuario not in listar_usuarios():
        return redirect(url_for("inicio"))
    return send_from_directory(
        carpeta(usuario), nombre, as_attachment=True, download_name=nombre_visible(nombre)
    )
 
 
@app.post("/analizar")
def analizar_resultados():
    """Boton 'Analizar resultados': corre analizar_resultado.analizar_usuario() para la persona.
 
    Genera /mnt/disk/labresults/<usuario>/excel/resultados.xlsx. Solo permite un analisis a la vez
    (analisis_lock). Siempre vuelve a la pagina principal con un mensaje del resultado o del error.
    """
    usuario = request.form.get("usuario", "")
    if usuario not in listar_usuarios():
        return redirect(url_for("inicio", msg="Elige una persona de la lista."))
    if analizar_resultado is None:
        return redirect(url_for("inicio", u=usuario, msg=(
            f"Faltan librerías ({ERROR_ANALIZAR}). En el Pi: pip install pdfplumber openpyxl --break-system-packages"
        )))
    if not analisis_lock.acquire(blocking=False):
        return redirect(url_for("inicio", u=usuario, msg="Ya hay un análisis en curso; espera a que termine."))
    try:
        # TODO: con todos los documentos puede tardar: correrlo en segundo plano y avisar cuando termine.
        r = analizar_resultado.analizar_usuario(LABS / usuario)
        guardar_avisos(usuario, r)
        msg = f"Análisis listo: {r['analizados']} de {r['total']} documento(s)."
        if r["solo_primero"] and r["total"] > 1:
            msg += " (Modo prueba: solo el primero.)"
        if r["sin_texto"] or r["sin_fecha"]:
            msg += f" No se pudieron analizar: {len(r['sin_texto']) + len(r['sin_fecha'])} (detalle abajo)."
    except ValueError as e:
        msg = str(e)
    except Exception:
        app.logger.exception("Error al analizar")
        msg = "Error al analizar; mira la terminal del Pi para ver el detalle."
    finally:
        analisis_lock.release()
    return redirect(url_for("inicio", u=usuario, msg=msg))
 
 
@app.get("/excel/<usuario>")
def descargar_excel(usuario):
    """Descarga el Excel del ultimo analisis de una persona (resultados.xlsx)."""
    if usuario not in listar_usuarios():
        return redirect(url_for("inicio"))
    return send_from_directory(LABS / usuario / "excel", "resultados.xlsx", as_attachment=True)
 
 
@app.errorhandler(413)
def muy_grande(_):
    """Se ejecuta cuando un envio pasa de 100 MB: vuelve a la pagina principal con un aviso."""
    return redirect(url_for("inicio", msg="El envío es demasiado grande (máximo 100 MB por vez)."))
 
 
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000)
 