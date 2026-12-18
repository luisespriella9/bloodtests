"""Pagina basica para subir PDFs de laboratorio.
 
Sin login: se elige el usuario de una lista y cualquiera puede agregar personas nuevas.
Solo se puede abrir desde la red de la casa.
Guarda en /mnt/disk/<usuario>/laboratorios/pdfs/  (cada carpeta con "laboratorios" es un usuario)
Ejecutar:  python3 app.py   y abrir  http://IP-DEL-PI:8000
Cada persona puede guardar su enlace:  http://IP-DEL-PI:8000/?u=mama
"""
import os
import re
import time
import unicodedata
from pathlib import Path
 
from flask import Flask, redirect, render_template_string, request, send_from_directory, url_for
from werkzeug.utils import secure_filename
 
# TODO: agregar login (usuario y contrasena por persona) para que cada quien solo vea
# lo suyo. Mientras tanto, cualquiera dentro de la red de la casa puede elegir o agregar
# cualquier usuario y ver sus archivos; la seguridad depende de que la pagina solo se abra
# desde la casa (no abrir el puerto 8000 en el router).
 
RESERVADOS = {"photos", "fotos", "labresults", "laboratorios", "config"}  # no se pueden usar como usuario
BASE = Path(os.environ.get("LABS_DIR", "/mnt/disk"))
LIMITE_GB = 5  # limite de PDFs por persona; cambia este numero si hace falta
LIMITE = LIMITE_GB * 1024**3
 
try:
    BASE.mkdir(parents=True, exist_ok=True)
except OSError as e:
    raise SystemExit(f"No puedo usar {BASE} ({e}). Revisa: df -h {BASE}")
if not os.access(BASE, os.W_OK):
    raise SystemExit(f"Sin permiso para escribir en {BASE}. Ejecuta: sudo chown $USER:$USER {BASE}")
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
    <input type="text" name="nombre" placeholder="ej: papa" maxlength="30" required>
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
{% for n in archivos %}
  <li><a href="/archivo/{{ usuario|urlencode }}/{{ n|urlencode }}">{{ n }}</a></li>
{% else %}
  <li>Todavía no hay archivos.</li>
{% endfor %}
</ul>
{% else %}
<p>Todavía no hay personas. Agrega la primera arriba.</p>
{% endif %}
</body></html>"""
 
 
def carpeta(usuario: str) -> Path:
    return BASE / usuario / "laboratorios" / "pdfs"
 
 
def usado(usuario: str) -> int:
    return sum(p.stat().st_size for p in carpeta(usuario).glob("*.pdf"))
 
 
def tam_legible(n: int) -> str:
    if n < 1024**2:
        return f"{n / 1024:.0f} KB"
    if n < 1024**3:
        return f"{n / 1024**2:.1f} MB"
    return f"{n / 1024**3:.2f} GB"
 
 
def listar_usuarios():
    return sorted(p.parent.name for p in BASE.glob("*/laboratorios") if p.is_dir())
 
 
def limpiar_nombre(texto: str) -> str:
    """'Mamá López' -> 'mama_lopez'. Devuelve '' si no sirve."""
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
    texto = re.sub(r"\s+", "_", texto.strip().lower())
    texto = re.sub(r"[^a-z0-9_-]", "", texto)
    if not re.fullmatch(r"[a-z0-9_-]{2,30}", texto) or texto in RESERVADOS:
        return ""
    return texto
 
 
@app.get("/")
def inicio():
    usuarios = listar_usuarios()
    usuario = request.args.get("u")
    if usuario not in usuarios:
        usuario = usuarios[0] if usuarios else None
    archivos = sorted((p.name for p in carpeta(usuario).glob("*.pdf")), reverse=True) if usuario else []
    uso = f"{tam_legible(usado(usuario))} de {LIMITE_GB} GB" if usuario else ""
    return render_template_string(
        HTML, usuarios=usuarios, usuario=usuario, archivos=archivos, uso=uso, msg=request.args.get("msg")
    )
 
 
@app.post("/agregar")
def agregar():
    nombre = limpiar_nombre(request.form.get("nombre", ""))
    if not nombre:
        return redirect(url_for("inicio", msg="Nombre no válido: usa 2-30 letras o números."))
    carpeta(nombre).mkdir(parents=True, exist_ok=True)
    return redirect(url_for("inicio", u=nombre, msg=f"Persona agregada: {nombre}"))
 
 
@app.post("/subir")
def subir():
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
    if usuario not in listar_usuarios():
        return redirect(url_for("inicio"))
    return send_from_directory(carpeta(usuario), nombre, as_attachment=True)
 
 
@app.errorhandler(413)
def muy_grande(_):
    return redirect(url_for("inicio", msg="El envío es demasiado grande (máximo 100 MB por vez)."))
 
 
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000)
 