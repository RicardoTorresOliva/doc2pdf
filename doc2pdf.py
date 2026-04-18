#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
doc2pdf.py — Inserta logo en encabezado, convierte a PDF y sube a Google Drive.

Uso:
    python doc2pdf.py /ruta/al/documento.docx
"""

import argparse
import os
import sys
import json
import subprocess
import tempfile
import shutil
from pathlib import Path


# ---------------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------------

LOGO_PATH = (
    "/Users/ricardotorresoliva/Documents/BizPart/1. SLG Agency/Marketing/"
    "Logotipo Softlanding Global/Con tagline/SLG-Horizontal-Tagline-2023.png"
)
LOGO_ANCHO_CM = 4.8  # 20% más grande; centrado en el encabezado

# Carpeta por defecto en la raíz de Drive donde se subirán los PDFs.
# Si no existe, el script la crea automáticamente.
CARPETA_DEFAULT = "doc2pdf"

SCRIPT_DIR = Path(__file__).parent
CREDENTIALS_FILE = SCRIPT_DIR / "credentials.json"
TOKEN_FILE = SCRIPT_DIR / "token.json"
PREFS_FILE = SCRIPT_DIR / "doc2pdf_prefs.json"

SCOPES = ["https://www.googleapis.com/auth/drive"]

LIBREOFFICE_PATHS = [
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
    "/snap/bin/libreoffice",
]


# ---------------------------------------------------------------------------
# Utilidades generales
# ---------------------------------------------------------------------------

def separador(titulo=""):
    linea = "=" * 60
    if titulo:
        print(f"\n{linea}")
        print(f"  {titulo}")
        print(linea)
    else:
        print(linea)


def verificar_dependencias():
    """Verifica que las librerías necesarias estén instaladas antes de importarlas."""
    modulos = [
        ("docx", "python-docx"),
        ("google.oauth2", "google-auth"),
        ("google_auth_oauthlib", "google-auth-oauthlib"),
        ("googleapiclient", "google-api-python-client"),
    ]
    faltantes = []
    for modulo, paquete in modulos:
        try:
            __import__(modulo)
        except ImportError:
            faltantes.append(paquete)

    if faltantes:
        print("\n❌  Faltan dependencias de Python:")
        for p in faltantes:
            print(f"    - {p}")
        print("\nInstálalas ejecutando:")
        print("    pip install -r requirements.txt\n")
        sys.exit(1)


# ---------------------------------------------------------------------------
# 1. Insertar logo en encabezados
# ---------------------------------------------------------------------------

def preparar_logo_hd(logo_path: str) -> tuple[str, bool]:
    """
    Pre-procesa el logo con Pillow: fondo blanco (elimina transparencia),
    alta resolución a 300 DPI. Devuelve (ruta_a_usar, es_temporal).
    """
    try:
        from PIL import Image

        img = Image.open(logo_path).convert("RGBA")

        # Componer sobre fondo blanco para eliminar transparencia
        # (LibreOffice pinta el canal alfa en negro si no se hace esto)
        fondo = Image.new("RGB", img.size, (255, 255, 255))
        fondo.paste(img, mask=img.split()[3])
        img = fondo

        # Escalar a resolución objetivo: LOGO_ANCHO_CM a 300 DPI
        target_w = int(LOGO_ANCHO_CM / 2.54 * 300)
        orig_w, orig_h = img.size
        target_h = int(orig_h * target_w / orig_w)
        img = img.resize((target_w, target_h), Image.LANCZOS)

        tmp = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
        tmp.close()
        img.save(tmp.name, "PNG", dpi=(300, 300))
        return tmp.name, True

    except ImportError:
        return logo_path, False
    except Exception:
        return logo_path, False


def insertar_logo_en_encabezados(docx_path: Path, logo_path: str, output_path: Path) -> bool:
    """
    Abre el .docx, inserta el logo centrado con ancho LOGO_ANCHO_CM
    en el encabezado de cada sección y guarda en output_path.
    No modifica el archivo original.
    Devuelve True si el logo se insertó, False si no se encontró el logo.
    """
    from docx import Document
    from docx.shared import Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    print(f"\n📄  Abriendo documento: {docx_path.name}")

    if not Path(logo_path).exists():
        print(f"⚠️   No se encontró el logo en:\n    {logo_path}")
        print("    El documento se procesará sin logo.")
        shutil.copy2(str(docx_path), str(output_path))
        return False

    # Pre-procesar logo para máxima calidad
    logo_hd, es_temp = preparar_logo_hd(logo_path)

    doc = Document(str(docx_path))
    print("🖼️   Insertando logo en encabezados...")

    secciones_con_logo = 0
    try:
        for seccion in doc.sections:
            encabezado = seccion.header

            if encabezado.paragraphs:
                parrafo = encabezado.paragraphs[0]
                parrafo.clear()
            else:
                parrafo = encabezado.add_paragraph()

            parrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = parrafo.add_run()
            run.add_picture(logo_hd, width=Cm(LOGO_ANCHO_CM))
            secciones_con_logo += 1
    finally:
        if es_temp:
            try:
                os.unlink(logo_hd)
            except Exception:
                pass

    doc.save(str(output_path))
    print(f"    ✅  Logo insertado en {secciones_con_logo} sección(es).")
    return True


# ---------------------------------------------------------------------------
# 2. Convertir a PDF con LibreOffice
# ---------------------------------------------------------------------------

def encontrar_libreoffice() -> str | None:
    """Devuelve la ruta al ejecutable de LibreOffice o None si no está instalado."""
    for ruta in LIBREOFFICE_PATHS:
        if os.path.isfile(ruta):
            return ruta
    return shutil.which("soffice")


def mostrar_instrucciones_libreoffice():
    separador("❌  LibreOffice no está instalado")
    print("""
Para convertir documentos a PDF necesitas LibreOffice.

Opción 1 — Homebrew (recomendado):
  1. Instala Homebrew si no lo tienes:
       /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
  2. Luego ejecuta:
       brew install --cask libreoffice

Opción 2 — Descarga directa:
  1. Ve a:  https://www.libreoffice.org/download/download-libreoffice/
  2. Descarga la versión para macOS (Apple Silicon o Intel según tu Mac).
  3. Abre el archivo .dmg y arrastra LibreOffice a la carpeta Aplicaciones.

Después de instalar, vuelve a ejecutar el script.
""")


def convertir_a_pdf(docx_path: Path, output_dir: Path) -> Path:
    """Convierte el .docx a PDF usando LibreOffice headless. Devuelve la ruta al PDF."""
    soffice = encontrar_libreoffice()

    if not soffice:
        mostrar_instrucciones_libreoffice()
        sys.exit(1)

    print(f"\n🔄  Convirtiendo a PDF...")
    print(f"    LibreOffice: {soffice}")

    try:
        resultado = subprocess.run(
            [
                soffice,
                "--headless",
                "--norestore",
                "--nofirststartwizard",
                "--convert-to", "pdf",
                "--outdir", str(output_dir),
                str(docx_path),
            ],
            capture_output=True,
            text=True,
            timeout=120,
        )
    except FileNotFoundError:
        print("\n❌  No se pudo ejecutar LibreOffice. Verifica que esté correctamente instalado.")
        mostrar_instrucciones_libreoffice()
        sys.exit(1)
    except subprocess.TimeoutExpired:
        print("\n❌  LibreOffice tardó demasiado. Cierra otras instancias de LibreOffice e intenta de nuevo.")
        sys.exit(1)

    if resultado.returncode != 0:
        salida = resultado.stderr or resultado.stdout
        print(f"\n❌  Error al convertir a PDF:\n    {salida.strip()}")
        print("\nPosibles causas:")
        print("  • LibreOffice está abierto — ciérralo e intenta de nuevo.")
        print("  • El documento está protegido con contraseña.")
        print("  • El archivo .docx está dañado.")
        sys.exit(1)

    pdf_path = output_dir / f"{docx_path.stem}.pdf"
    if not pdf_path.exists():
        print(f"\n❌  LibreOffice terminó sin error pero no se encontró el PDF en:\n    {pdf_path}")
        sys.exit(1)

    print(f"    ✅  PDF generado: {pdf_path.name}")
    return pdf_path


# ---------------------------------------------------------------------------
# 3. Autenticación con Google Drive
# ---------------------------------------------------------------------------

def autenticar_drive():
    """Autentica con OAuth2. Abre el navegador la primera vez; después usa token.json."""
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from google.auth.transport.requests import Request
    from googleapiclient.discovery import build

    print("\n🔐  Autenticando con Google Drive...")

    if not CREDENTIALS_FILE.exists():
        separador("❌  Falta el archivo credentials.json")
        print(f"""
El archivo de credenciales no se encontró en:
    {CREDENTIALS_FILE}

Sigue estos pasos para obtenerlo:
  1. Ve a:  https://console.cloud.google.com/
  2. Crea un proyecto (o selecciona uno existente).
  3. En el menú izquierdo: APIs y servicios → Biblioteca.
  4. Busca "Google Drive API" y haz clic en Habilitar.
  5. Ve a APIs y servicios → Credenciales.
  6. Clic en "Crear credenciales" → "ID de cliente OAuth 2.0".
  7. Tipo de aplicación: "Aplicación de escritorio". Ponle un nombre.
  8. Descarga el archivo JSON y renómbralo como credentials.json.
  9. Colócalo en la misma carpeta que este script:
       {SCRIPT_DIR}

Consulta el README.md para ver capturas de pantalla y más detalles.
""")
        sys.exit(1)

    creds = None

    if TOKEN_FILE.exists():
        try:
            from google.oauth2.credentials import Credentials as Creds
            creds = Creds.from_authorized_user_file(str(TOKEN_FILE), SCOPES)
        except Exception:
            creds = None

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                print("    Renovando token de acceso...")
                creds.refresh(Request())
            except Exception:
                creds = None

        if not creds:
            print("    Abriendo navegador para autorización de Google...")
            print("    (Si no se abre automáticamente, copia la URL que aparece en pantalla.)")
            try:
                flow = InstalledAppFlow.from_client_secrets_file(str(CREDENTIALS_FILE), SCOPES)
                creds = flow.run_local_server(port=0)
            except Exception as e:
                print(f"\n❌  Error al autenticar con Google:\n    {e}")
                print("\nVerifica que credentials.json sea válido y que la API de Drive esté habilitada.")
                sys.exit(1)

        with open(TOKEN_FILE, "w", encoding="utf-8") as f:
            f.write(creds.to_json())
        print(f"    ✅  Token guardado en: {TOKEN_FILE.name}")
    else:
        print("    ✅  Sesión activa (token válido).")

    service = build("drive", "v3", credentials=creds)
    return service


# ---------------------------------------------------------------------------
# 4. Listar carpetas y construir rutas jerárquicas
# ---------------------------------------------------------------------------

def listar_carpetas(service) -> list[dict]:
    """Obtiene todas las carpetas no eliminadas del Drive del usuario."""
    print("\n📂  Obteniendo lista de carpetas de Drive...")
    carpetas = []
    page_token = None

    try:
        while True:
            resp = service.files().list(
                q="mimeType='application/vnd.google-apps.folder' and trashed=false",
                spaces="drive",
                fields="nextPageToken, files(id, name, parents)",
                pageToken=page_token,
                pageSize=1000,
            ).execute()
            carpetas.extend(resp.get("files", []))
            page_token = resp.get("nextPageToken")
            if not page_token:
                break
    except Exception as e:
        print(f"\n❌  Error al obtener carpetas de Drive:\n    {e}")
        print("\nVerifica tu conexión a internet y que la autenticación sea correcta.")
        sys.exit(1)

    print(f"    ✅  {len(carpetas)} carpeta(s) encontrada(s).")
    return carpetas


def construir_rutas(carpetas: list[dict]) -> list[dict]:
    """Construye rutas jerárquicas 'Padre / Hijo / Nieto' para cada carpeta."""
    mapa = {c["id"]: c for c in carpetas}

    def ruta(carpeta_id: str, visitados: set | None = None) -> str:
        if visitados is None:
            visitados = set()
        if carpeta_id in visitados:
            return ""
        visitados.add(carpeta_id)
        carpeta = mapa.get(carpeta_id)
        if not carpeta:
            return ""
        padres = carpeta.get("parents", [])
        if padres and padres[0] in mapa:
            ruta_padre = ruta(padres[0], visitados)
            if ruta_padre:
                return f"{ruta_padre} / {carpeta['name']}"
        return carpeta["name"]

    resultado = [
        {"id": c["id"], "name": c["name"], "ruta": ruta(c["id"])}
        for c in carpetas
    ]
    resultado.sort(key=lambda x: x["ruta"].lower())
    return resultado


def mostrar_menu_carpetas(carpetas_con_ruta: list[dict]) -> dict:
    """Muestra el menú numerado y espera que el usuario elija."""
    separador("📁  Selecciona la carpeta de destino en Google Drive")
    for i, c in enumerate(carpetas_con_ruta, 1):
        print(f"  [{i:3d}] {c['ruta']}")
    separador()

    while True:
        try:
            entrada = input(f"\nEscribe el número (1–{len(carpetas_con_ruta)}): ").strip()
            num = int(entrada)
            if 1 <= num <= len(carpetas_con_ruta):
                return carpetas_con_ruta[num - 1]
            print(f"    ⚠️   Escribe un número entre 1 y {len(carpetas_con_ruta)}.")
        except ValueError:
            print("    ⚠️   Ingresa solo el número, sin texto adicional.")
        except KeyboardInterrupt:
            print("\n\nOperación cancelada por el usuario.")
            sys.exit(0)


# ---------------------------------------------------------------------------
# 5. Preferencias de carpetas
# ---------------------------------------------------------------------------

def cargar_preferencias() -> dict:
    if not PREFS_FILE.exists():
        return {}
    try:
        with open(PREFS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data.get("preferencias", {})
    except Exception:
        return {}


def buscar_preferencia(nombre_archivo: str, preferencias: dict):
    """
    Busca si el nombre del archivo coincide con alguna clave de preferencias.
    La clave puede ser una palabra o varias separadas por coma (todas deben aparecer).
    Devuelve (clave, configuración) o (None, None).
    """
    nombre_lower = nombre_archivo.lower()
    for clave, config in preferencias.items():
        if clave.startswith("_"):
            continue
        palabras = [p.strip().lower() for p in clave.split(",")]
        if all(p in nombre_lower for p in palabras):
            return clave, config
    return None, None


def obtener_o_crear_carpeta_default(service) -> dict:
    """Busca la carpeta CARPETA_DEFAULT en la raíz de Drive. Si no existe, la crea."""
    print(f"\n📂  Buscando carpeta '{CARPETA_DEFAULT}' en la raíz de Drive...")

    try:
        query = (
            f"mimeType='application/vnd.google-apps.folder' "
            f"and name='{CARPETA_DEFAULT}' "
            f"and 'root' in parents "
            f"and trashed=false"
        )
        resp = service.files().list(
            q=query,
            spaces="drive",
            fields="files(id, name)",
            pageSize=10,
        ).execute()
        carpetas = resp.get("files", [])

        if carpetas:
            carpeta = carpetas[0]
            print(f"    ✅  Carpeta encontrada.")
            return {"id": carpeta["id"], "name": carpeta["name"], "ruta": carpeta["name"]}

        print(f"    ℹ️   No existe, creándola...")
        metadata = {
            "name": CARPETA_DEFAULT,
            "mimeType": "application/vnd.google-apps.folder",
            "parents": ["root"],
        }
        nueva = service.files().create(body=metadata, fields="id, name").execute()
        print(f"    ✅  Carpeta '{CARPETA_DEFAULT}' creada en la raíz de Drive.")
        return {"id": nueva["id"], "name": nueva["name"], "ruta": nueva["name"]}

    except Exception as e:
        print(f"\n❌  Error al obtener o crear la carpeta '{CARPETA_DEFAULT}':\n    {e}")
        print("\nVerifica tu conexión a internet y los permisos de Drive.")
        sys.exit(1)


def seleccionar_carpeta_destino(nombre_pdf: str, service) -> dict:
    """
    Selecciona la carpeta de destino:
    - Si alguna preferencia coincide con el nombre del archivo, la usa.
    - Si no, usa (o crea) la carpeta CARPETA_DEFAULT en la raíz de Drive.
    """
    preferencias = cargar_preferencias()
    clave, config = buscar_preferencia(nombre_pdf, preferencias)

    if clave and config and config.get("folder_id", "").strip() and not config["folder_id"].startswith("REEMPLAZA"):
        print(f"\n💡  Preferencia aplicada automáticamente:")
        print(f"    Palabras clave : '{clave}'")
        print(f"    Carpeta        : '{config.get('nombre_carpeta', 'Sin nombre')}'")
        return {
            "id": config["folder_id"],
            "name": config.get("nombre_carpeta", "Carpeta preferida"),
            "ruta": config.get("nombre_carpeta", "Carpeta preferida"),
        }

    return obtener_o_crear_carpeta_default(service)


# ---------------------------------------------------------------------------
# 6. Subir PDF a Drive
# ---------------------------------------------------------------------------

def subir_pdf(service, pdf_path: Path, carpeta: dict) -> dict:
    """Sube el PDF a la carpeta elegida y devuelve la metadata del archivo creado."""
    from googleapiclient.http import MediaFileUpload

    nombre = pdf_path.name
    print(f"\n☁️   Subiendo '{nombre}' a Drive...")
    print(f"    Carpeta: {carpeta['ruta']}")

    metadata = {"name": nombre, "parents": [carpeta["id"]]}
    media = MediaFileUpload(str(pdf_path), mimetype="application/pdf", resumable=True)

    try:
        archivo = service.files().create(
            body=metadata,
            media_body=media,
            fields="id, name, webViewLink",
        ).execute()
        return archivo
    except Exception as e:
        print(f"\n❌  Error al subir el archivo a Drive:\n    {e}")
        print("\nVerifica tu conexión a internet y los permisos de la carpeta.")
        sys.exit(1)


# ---------------------------------------------------------------------------
# Punto de entrada
# ---------------------------------------------------------------------------

def main():
    verificar_dependencias()

    parser = argparse.ArgumentParser(
        description="Inserta logo, convierte a PDF y sube a Google Drive."
    )
    parser.add_argument("docx_path", help="Ruta al archivo .docx que deseas procesar.")
    args = parser.parse_args()

    docx_path = Path(args.docx_path).resolve()

    # Validaciones
    if not docx_path.exists():
        print(f"\n❌  No se encontró el archivo:\n    {docx_path}")
        sys.exit(1)
    if docx_path.suffix.lower() != ".docx":
        print(f"\n❌  El archivo debe tener extensión .docx (recibí '{docx_path.suffix}').")
        sys.exit(1)

    separador("doc2pdf — Procesador de documentos")
    print(f"  Archivo: {docx_path.name}")
    print(f"  Ruta:    {docx_path.parent}")

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp_dir = Path(tmp_str)

        # Paso 1 — Insertar logo
        docx_con_logo = tmp_dir / f"{docx_path.stem}_logo.docx"
        insertar_logo_en_encabezados(docx_path, LOGO_PATH, docx_con_logo)

        # Paso 2 — Convertir a PDF
        pdf_tmp = convertir_a_pdf(docx_con_logo, tmp_dir)

        # Copiar PDF junto al .docx original para referencia local
        pdf_local = docx_path.parent / pdf_tmp.name
        shutil.copy2(str(pdf_tmp), str(pdf_local))
        print(f"    📁  Copia local del PDF guardada en:\n        {pdf_local}")

        # Paso 3 — Google Drive
        service = autenticar_drive()
        carpeta = seleccionar_carpeta_destino(pdf_tmp.name, service)
        archivo_drive = subir_pdf(service, pdf_local, carpeta)

    link = archivo_drive.get("webViewLink", "")

    # Resumen final en Terminal
    separador("✅  ¡Proceso completado con éxito!")
    print(f"  Archivo subido  : {archivo_drive['name']}")
    print(f"  Carpeta destino : {carpeta['ruta']}")
    print(f"  Link de Drive   : {link}")
    separador()

    # Notificación macOS (si está disponible)
    if sys.platform == "darwin":
        try:
            nombre_archivo = archivo_drive["name"]
            ruta_carpeta = carpeta["ruta"]
            subprocess.run(
                ["osascript", "-e",
                 f'display notification "Subido a Drive: {ruta_carpeta}" '
                 f'with title "doc2pdf \u2705" subtitle "{nombre_archivo}"'],
                capture_output=True, timeout=5,
            )
        except Exception:
            pass


if __name__ == "__main__":
    main()
