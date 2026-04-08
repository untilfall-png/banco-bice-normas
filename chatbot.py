"""
Chatbot con documentos locales — Powered by Claude (Anthropic)
Carpeta de documentos: C:\Claude\Agente 1\
"""

import os
import sys
import glob
from pathlib import Path
from typing import List, Dict, Optional

# ─── Instalación automática de dependencias ────────────────────────────────────
def instalar_dependencias():
    import subprocess
    paquetes = [
        ("anthropic", "anthropic"),
        ("pypdf", "pypdf"),
        ("docx", "python-docx"),
        ("openpyxl", "openpyxl"),
    ]
    for modulo, paquete in paquetes:
        try:
            __import__(modulo)
        except ImportError:
            print(f"  Instalando {paquete}...")
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", paquete, "--quiet"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )

print("Verificando dependencias...")
instalar_dependencias()

import anthropic  # noqa: E402 (import after install)


# ─── Extracción de texto por tipo de archivo ───────────────────────────────────
def leer_pdf(ruta: str) -> str:
    try:
        import pypdf
        lector = pypdf.PdfReader(ruta)
        return "\n".join(
            pagina.extract_text() or "" for pagina in lector.pages
        )
    except Exception as e:
        return f"[Error leyendo PDF: {e}]"


def leer_docx(ruta: str) -> str:
    try:
        import docx
        doc = docx.Document(ruta)
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    except Exception as e:
        return f"[Error leyendo DOCX: {e}]"


def leer_xlsx(ruta: str) -> str:
    try:
        import openpyxl
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        partes = []
        for nombre_hoja in wb.sheetnames:
            hoja = wb[nombre_hoja]
            partes.append(f"[Hoja: {nombre_hoja}]")
            for fila in hoja.iter_rows(values_only=True):
                fila_texto = "\t".join(
                    str(celda) if celda is not None else "" for celda in fila
                )
                if fila_texto.strip():
                    partes.append(fila_texto)
        return "\n".join(partes)
    except Exception as e:
        return f"[Error leyendo XLSX: {e}]"


def leer_texto(ruta: str) -> str:
    for enc in ("utf-8", "latin-1", "cp1252"):
        try:
            with open(ruta, "r", encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    return "[Error: no se pudo leer el archivo]"


EXTRACTORES = {
    ".pdf":  leer_pdf,
    ".docx": leer_docx,
    ".doc":  leer_docx,
    ".xlsx": leer_xlsx,
    ".xls":  leer_xlsx,
    ".txt":  leer_texto,
    ".md":   leer_texto,
    ".csv":  leer_texto,
}


# ─── Carga de documentos ───────────────────────────────────────────────────────
def cargar_documentos(directorio: str) -> List[Dict]:
    documentos = []
    directorio_path = Path(directorio)

    if not directorio_path.exists():
        print(f"  ⚠ La carpeta '{directorio}' no existe todavía.")
        print(f"  Créala y coloca tus archivos ahí.")
        return documentos

    archivos_encontrados = list(directorio_path.rglob("*.*"))
    archivos_soportados = [
        a for a in archivos_encontrados
        if a.suffix.lower() in EXTRACTORES
        and not a.name.startswith("~")  # ignora temporales de Office
    ]

    for archivo in archivos_soportados:
        extension = archivo.suffix.lower()
        extractor = EXTRACTORES[extension]
        print(f"  📄 {archivo.name}")
        contenido = extractor(str(archivo))
        if contenido and not contenido.startswith("[Error"):
            documentos.append({
                "nombre": archivo.name,
                "ruta":   str(archivo),
                "texto":  contenido,
            })

    return documentos


# ─── Búsqueda de contexto relevante ───────────────────────────────────────────
def dividir_en_trozos(texto: str, tam: int = 1500, solapamiento: int = 150) -> List[str]:
    trozos = []
    inicio = 0
    while inicio < len(texto):
        fin = min(inicio + tam, len(texto))
        trozos.append(texto[inicio:fin])
        inicio += tam - solapamiento
    return trozos


def buscar_contexto(consulta: str, documentos: List[Dict], max_trozos: int = 6) -> Optional[str]:
    palabras_clave = set(consulta.lower().split())
    resultados = []

    for doc in documentos:
        for trozo in dividir_en_trozos(doc["texto"]):
            trozo_lower = trozo.lower()
            puntuacion = sum(1 for p in palabras_clave if p in trozo_lower)
            if puntuacion > 0:
                resultados.append({
                    "nombre":     doc["nombre"],
                    "trozo":      trozo,
                    "puntuacion": puntuacion,
                })

    if not resultados:
        return None

    resultados.sort(key=lambda x: x["puntuacion"], reverse=True)
    top = resultados[:max_trozos]

    contexto = ""
    for item in top:
        contexto += f"\n---\n[Documento: {item['nombre']}]\n{item['trozo']}\n"

    return contexto


# ─── Interfaz de chat ──────────────────────────────────────────────────────────
SISTEMA = """Eres un asistente inteligente que responde preguntas basándote en los documentos del usuario.

Reglas:
- Basa tus respuestas principalmente en el contexto de los documentos proporcionados.
- Indica el documento fuente cuando sea relevante (ej: "Según [nombre del archivo]...").
- Si la información no está en los documentos, dilo claramente y ofrece lo que sabes.
- Responde en el mismo idioma que el usuario (español si el usuario escribe en español).
- Sé conciso, preciso y útil."""


def main():
    # Banner
    print()
    print("╔══════════════════════════════════════════════════════╗")
    print("║      CHATBOT CON DOCUMENTOS LOCALES                  ║")
    print("║      Powered by Claude (Anthropic)                   ║")
    print("╚══════════════════════════════════════════════════════╝")
    print()

    # ── API Key ──
    api_key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
    if not api_key:
        print("🔑 Ingresa tu Anthropic API Key:")
        api_key = input("   > ").strip()
    if not api_key:
        print("❌ Se requiere una API Key para continuar.")
        sys.exit(1)

    # ── Directorio de documentos ──
    directorio_default = r"C:\Claude\Agente 1"
    print()
    print(f"📁 Directorio de documentos: {directorio_default}")
    print(f"   (Presiona Enter para usar este directorio o escribe otro)")
    respuesta = input("   > ").strip()
    directorio = respuesta if respuesta else directorio_default
    print()

    # ── Cargar documentos ──
    print(f"Cargando documentos desde: {directorio}")
    documentos = cargar_documentos(directorio)

    if not documentos:
        print()
        print("⚠  No se encontraron documentos compatibles.")
        print("   Formatos soportados: PDF, DOCX, XLSX, TXT, CSV, MD")
        print(f"   Coloca tus archivos en: {directorio}")
        print()
        print("   Puedo seguir respondiendo preguntas generales sin documentos.")
    else:
        print()
        print(f"✅ {len(documentos)} documento(s) cargado(s) exitosamente.")

    # ── Inicializar cliente Claude ──
    try:
        cliente = anthropic.Anthropic(api_key=api_key)
        # Verificación rápida de la API key
        cliente.models.list()
    except anthropic.AuthenticationError:
        print("❌ API Key inválida. Verifica tu clave en console.anthropic.com")
        sys.exit(1)
    except Exception:
        # Si falla la verificación por otro motivo, continuar de todas formas
        cliente = anthropic.Anthropic(api_key=api_key)

    historial: List[Dict] = []

    print()
    print("─" * 54)
    print("  Chat listo. Comandos: 'salir' | 'limpiar' | 'docs'")
    print("─" * 54)

    while True:
        print()
        try:
            entrada = input("Tú: ").strip()
        except (KeyboardInterrupt, EOFError):
            print("\n¡Hasta luego!")
            break

        if not entrada:
            continue

        # Comandos especiales
        if entrada.lower() in ("salir", "exit", "quit"):
            print("¡Hasta luego!")
            break

        if entrada.lower() == "limpiar":
            historial.clear()
            print("🗑  Historial de conversación borrado.")
            continue

        if entrada.lower() == "docs":
            if documentos:
                print("📂 Documentos cargados:")
                for d in documentos:
                    print(f"   • {d['nombre']}")
            else:
                print("⚠  No hay documentos cargados.")
            continue

        # Buscar contexto relevante
        contexto = buscar_contexto(entrada, documentos) if documentos else None

        # Construir mensaje con contexto
        if contexto:
            contenido_usuario = (
                f"Contexto extraído de los documentos:\n{contexto}\n\n"
                f"Pregunta: {entrada}"
            )
        else:
            contenido_usuario = entrada

        historial.append({"role": "user", "content": contenido_usuario})

        # Limitar historial para no exceder contexto (últimas 10 interacciones)
        if len(historial) > 20:
            historial = historial[-20:]

        # Llamada a Claude con streaming
        print()
        print("Asistente: ", end="", flush=True)

        try:
            respuesta_texto = ""
            with cliente.messages.stream(
                model="claude-haiku-4-5",
                max_tokens=2048,
                system=SISTEMA,
                messages=historial,
            ) as stream:
                for fragmento in stream.text_stream:
                    print(fragmento, end="", flush=True)
                    respuesta_texto += fragmento

            # Guardar solo el texto en el historial para evitar bloques de thinking
            historial.append({"role": "assistant", "content": respuesta_texto})
            print()

        except anthropic.AuthenticationError:
            print("\n❌ API Key inválida. Verifica tu clave en console.anthropic.com")
            break
        except anthropic.RateLimitError:
            print("\n⚠  Límite de uso alcanzado. Espera un momento e intenta de nuevo.")
        except anthropic.BadRequestError as e:
            mensaje = str(e)
            if "credit balance is too low" in mensaje or "too low" in mensaje:
                print("\n❌ Saldo insuficiente en tu cuenta Anthropic.")
                print("   Agrega créditos en: console.anthropic.com/settings/billing")
                break
            print(f"\n⚠  Error en la solicitud: {e}")
        except Exception as e:
            print(f"\n⚠  Error inesperado: {e}")


if __name__ == "__main__":
    main()
