"""Pagina basica para subir PDFs de laboratorio. Sin login y sin separar por persona.
 
Todo se guarda en /mnt/disk/<USUARIO>/laboratorios/pdfs/
Ejecutar:  python3 app.py   y abrir  http://IP-DEL-PI:8000
"""
import os
import time
from pathlib import Path
 
from flask import Flask, redirect, render_template_string, request, send_from_directory
from werkzeug.utils import secure_filename
 
# TODO: separar por persona (un usuario por familiar, con su propia carpeta y login).
# Por ahora todos usan este mismo usuario/carpeta.
USUARIO = "general"
 
BASE = Path(os.environ.get("LABS_DIR", "/mnt/disk"))
CARPETA = BASE / USUARIO / "labresults"
 
try:
    CARPETA.mkdir(parents=True, exist_ok=True)
except PermissionError:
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
<h1>Subir resultados de laboratorio</h1>
{% if msg %}<p><b>{{ msg }}</b></p>{% endif %}
<form action="/subir" method="post" enctype="multipart/form-data">
  <p><input type="file" name="archivos" accept=".pdf" multiple required></p>
  <p><button type="submit">Subir</button></p>
</form>
<h2>Archivos ({{ archivos|length }})</h2>
<ul>
{% for n in archivos %}
  <li><a href="/archivo/{{ n|urlencode }}">{{ n }}</a></li>
{% else %}
  <li>Todavía no hay archivos.</li>
{% endfor %}
</ul>
</body></html>"""
 
 
@app.get("/")
def inicio():
    archivos = sorted((p.name for p in CARPETA.glob("*.pdf")), reverse=True)
    return render_template_string(HTML, archivos=archivos, msg=request.args.get("msg"))
 
 
@app.post("/subir")
def subir():
    ok = bad = 0
    for f in request.files.getlist("archivos"):
        nombre = secure_filename(f.filename or "")
        if not nombre.lower().endswith(".pdf") or f.stream.read(5) != b"%PDF-":
            bad += 1
            continue
        f.stream.seek(0)
        f.save(CARPETA / f"{time.strftime('%Y%m%d-%H%M%S')}_{nombre}")
        ok += 1
    return redirect(f"/?msg=Subidos: {ok}. Rechazados: {bad}.")
 
 
@app.get("/archivo/<nombre>")
def archivo(nombre):
    return send_from_directory(CARPETA, nombre, as_attachment=True)
 
 
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000)
 