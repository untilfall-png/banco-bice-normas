"""
Banco BICE — Asistente de Normas y Procedimientos
Powered by Claude (Anthropic) | Production-ready Flask App
"""
import os
import sys
import json
from pathlib import Path
from typing import List, Dict, Optional

# ── Auto-install dependencias ─────────────────────────────────────────────────
def ensure_deps():
    import subprocess
    paquetes = [("flask", "flask"), ("anthropic", "anthropic"),
                ("pypdf", "pypdf"), ("docx", "python-docx"), ("openpyxl", "openpyxl")]
    for mod, pkg in paquetes:
        try:
            __import__(mod)
        except ImportError:
            print(f"  Instalando {pkg}...")
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", pkg, "--quiet"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
            )

print("Verificando dependencias...")
ensure_deps()

from flask import Flask, render_template, request, jsonify, Response
from werkzeug.utils import secure_filename
import anthropic


# ── Extracción de texto ───────────────────────────────────────────────────────
def leer_pdf(ruta: str) -> str:
    try:
        import pypdf
        r = pypdf.PdfReader(ruta)
        paginas = []
        for pagina in r.pages:
            try:
                texto = pagina.extract_text() or ""
                if texto.strip():
                    paginas.append(texto)
            except Exception:
                pass
        if paginas:
            return "\n".join(paginas)
        return f"[PDF con {len(r.pages)} página(s). Contenido visual/escaneado — texto no extraíble.]"
    except Exception as e:
        return f"[Error al leer PDF: {e}]"

def leer_docx(ruta: str) -> str:
    try:
        import docx
        return "\n".join(p.text for p in docx.Document(ruta).paragraphs if p.text.strip())
    except Exception as e:
        return f"[Error DOCX: {e}]"

def leer_xlsx(ruta: str) -> str:
    try:
        import openpyxl
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        lines = []
        for sh in wb.sheetnames:
            lines.append(f"[Hoja: {sh}]")
            for row in wb[sh].iter_rows(values_only=True):
                t = "\t".join(str(c) if c is not None else "" for c in row)
                if t.strip():
                    lines.append(t)
        return "\n".join(lines)
    except Exception as e:
        return f"[Error XLSX: {e}]"

def leer_texto(ruta: str) -> str:
    for enc in ("utf-8", "latin-1", "cp1252"):
        try:
            with open(ruta, "r", encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    return "[Error leyendo archivo]"

EXTRACTORES = {
    ".pdf": leer_pdf, ".docx": leer_docx, ".doc": leer_docx,
    ".xlsx": leer_xlsx, ".xls": leer_xlsx,
    ".txt": leer_texto, ".md": leer_texto, ".csv": leer_texto,
}
EXTENSIONES_PERMITIDAS = set(EXTRACTORES.keys())


# ── Carga de documentos ───────────────────────────────────────────────────────
def cargar_documentos(directorio: str) -> List[Dict]:
    docs = []
    p = Path(directorio)
    if not p.exists():
        print(f"  ⚠ Carpeta no encontrada: {directorio}")
        return docs
    archivos = [
        a for a in p.rglob("*.*")
        if a.suffix.lower() in EXTRACTORES and not a.name.startswith("~")
    ]
    for archivo in archivos:
        print(f"  📄 {archivo.name} ({archivo.stat().st_size // 1024} KB)")
        try:
            contenido = EXTRACTORES[archivo.suffix.lower()](str(archivo))
        except Exception as e:
            contenido = f"[Error inesperado: {e}]"
        ok = bool(contenido and contenido.strip() and not contenido.startswith("[Error"))
        docs.append({
            "nombre": archivo.name,
            "ruta":   str(archivo),
            "texto":  contenido or "",
            "size":   len(contenido or ""),
            "ok":     ok,
        })
        print(f"     → {'✓' if ok else '⚠ sin texto extraíble'}")
    return docs


# ── Búsqueda de contexto ──────────────────────────────────────────────────────
def dividir_trozos(texto: str, tam: int = 1500, solapamiento: int = 150) -> List[str]:
    trozos, i = [], 0
    while i < len(texto):
        trozos.append(texto[i:i + tam])
        i += tam - solapamiento
    return trozos

def buscar_contexto(consulta: str, documentos: List[Dict], max_trozos: int = 6) -> Optional[str]:
    palabras = set(w for w in consulta.lower().split() if len(w) > 2)
    resultados = []
    for doc in documentos:
        if not doc.get("ok"):
            continue
        for trozo in dividir_trozos(doc["texto"]):
            score = sum(1 for p in palabras if p in trozo.lower())
            if score > 0:
                resultados.append({"nombre": doc["nombre"], "trozo": trozo, "score": score})
    if not resultados:
        return None
    resultados.sort(key=lambda x: x["score"], reverse=True)
    ctx, vistos = "", set()
    for item in resultados:
        if item["nombre"] not in vistos or len(vistos) < 2:
            ctx += f"\n---\n[Documento: {item['nombre']}]\n{item['trozo']}\n"
            vistos.add(item["nombre"])
        if len(vistos) >= max_trozos:
            break
    return ctx


# ── Config ────────────────────────────────────────────────────────────────────
DIRECTORIO_DOCS = os.environ.get("DOCS_DIR", os.path.join(os.path.dirname(__file__), "documents"))
ANTHROPIC_API_KEY_SERVER = os.environ.get("ANTHROPIC_API_KEY", "")
PORT = int(os.environ.get("PORT", 5000))

SISTEMA = """Eres el asistente virtual oficial del área de Normas y Procedimientos de Banco BICE.
Tu función es responder consultas del personal sobre normativas, procedimientos y políticas institucionales.

Directrices:
- Basa tus respuestas en los documentos institucionales disponibles.
- Cita el documento fuente: "Según el documento [nombre]..."
- Si la información no está en los documentos, indícalo claramente y sugiere contactar al área correspondiente.
- Mantén un tono profesional, formal y preciso en todo momento.
- Responde siempre en español."""


# ── Flask App ─────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB máx por archivo

# Cargar documentos al iniciar
Path(DIRECTORIO_DOCS).mkdir(parents=True, exist_ok=True)
print(f"\nCargando documentos desde: {DIRECTORIO_DOCS}")
DOCUMENTOS = cargar_documentos(DIRECTORIO_DOCS)
print(f"✓ {len(DOCUMENTOS)} documento(s) cargados.\n")


@app.route("/")
def index():
    return render_template(
        "index.html",
        num_docs=len(DOCUMENTOS),
        docs=[{"nombre": d["nombre"], "size": d["size"], "ok": d["ok"]} for d in DOCUMENTOS],
        api_key_configured=bool(ANTHROPIC_API_KEY_SERVER),
    )


@app.route("/api/status")
def status():
    return jsonify({
        "docs": len(DOCUMENTOS),
        "nombres": [d["nombre"] for d in DOCUMENTOS],
    })


@app.route("/api/reload", methods=["POST"])
def reload_docs():
    global DOCUMENTOS
    print(f"\nRecargando documentos desde: {DIRECTORIO_DOCS}")
    DOCUMENTOS = cargar_documentos(DIRECTORIO_DOCS)
    print(f"✓ {len(DOCUMENTOS)} documento(s) cargados.\n")
    return jsonify({
        "docs": len(DOCUMENTOS),
        "detalles": [{"nombre": d["nombre"], "size": d["size"], "ok": d["ok"]} for d in DOCUMENTOS],
    })


@app.route("/api/upload", methods=["POST"])
def upload_doc():
    global DOCUMENTOS
    if "file" not in request.files:
        return jsonify({"error": "No se recibió ningún archivo"}), 400
    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "Nombre de archivo vacío"}), 400
    ext = Path(file.filename).suffix.lower()
    if ext not in EXTENSIONES_PERMITIDAS:
        return jsonify({"error": f"Formato no soportado: {ext}"}), 400
    nombre = secure_filename(file.filename)
    destino = os.path.join(DIRECTORIO_DOCS, nombre)
    file.save(destino)
    print(f"  ⬆ Archivo subido: {nombre}")
    # Recargar todos los documentos
    DOCUMENTOS = cargar_documentos(DIRECTORIO_DOCS)
    return jsonify({
        "ok": True,
        "nombre": nombre,
        "docs": len(DOCUMENTOS),
        "detalles": [{"nombre": d["nombre"], "size": d["size"], "ok": d["ok"]} for d in DOCUMENTOS],
    })


@app.route("/api/chat", methods=["POST"])
def chat():
    data     = request.json or {}
    api_key  = ANTHROPIC_API_KEY_SERVER or data.get("api_key", "").strip()
    mensaje  = data.get("mensaje", "").strip()
    historial = data.get("historial", [])

    if not api_key:
        return jsonify({"error": "Se requiere API Key"}), 400
    if not mensaje:
        return jsonify({"error": "Mensaje vacío"}), 400

    contexto = buscar_contexto(mensaje, DOCUMENTOS)
    contenido_usuario = (
        f"Contexto de documentos institucionales:\n{contexto}\n\nConsulta: {mensaje}"
        if contexto else mensaje
    )
    mensajes_api = historial[-18:] + [{"role": "user", "content": contenido_usuario}]

    def generar():
        try:
            cliente = anthropic.Anthropic(api_key=api_key)
            with cliente.messages.stream(
                model="claude-haiku-4-5",
                max_tokens=2048,
                system=SISTEMA,
                messages=mensajes_api,
            ) as stream:
                for fragmento in stream.text_stream:
                    yield f"data: {json.dumps({'text': fragmento})}\n\n"
            yield f"data: {json.dumps({'done': True})}\n\n"
        except anthropic.AuthenticationError:
            yield f"data: {json.dumps({'error': 'API Key inválida'})}\n\n"
        except anthropic.BadRequestError as e:
            msg = str(e)
            if "credit" in msg.lower() or "balance" in msg.lower():
                yield f"data: {json.dumps({'error': 'Saldo insuficiente. Recarga en console.anthropic.com/settings/billing'})}\n\n"
            else:
                yield f"data: {json.dumps({'error': msg})}\n\n"
        except anthropic.RateLimitError:
            yield f"data: {json.dumps({'error': 'Límite de uso alcanzado. Intenta en unos segundos.'})}\n\n"
        except Exception as e:
            yield f"data: {json.dumps({'error': str(e)})}\n\n"

    return Response(
        generar(),
        mimetype="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


if __name__ == "__main__":
    is_local = not os.environ.get("RENDER")
    if is_local:
        import threading, webbrowser
        threading.Timer(1.2, lambda: webbrowser.open(f"http://localhost:{PORT}")).start()
    print(f"Servidor iniciado en http://localhost:{PORT}")
    app.run(host="0.0.0.0", port=PORT, debug=False, threaded=True)
