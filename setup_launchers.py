#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
setup_launchers.py — Instala los accesos directos visuales para doc2pdf en macOS.

Corre UNA SOLA VEZ:
    python3 setup_launchers.py

Crea:
  • ~/Applications/doc2pdf.app   → arrástralo al Dock; arrastra un .docx sobre él
  • ~/Library/Services/Procesar con doc2pdf.workflow  → click derecho en Finder
"""

import os
import subprocess
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).parent.resolve()
HOME = Path.home()
APP_DIR = HOME / "Applications"
SERVICES_DIR = HOME / "Library" / "Services"


# ---------------------------------------------------------------------------
# Contenido del .app
# ---------------------------------------------------------------------------

INFO_PLIST = """\
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
    "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleExecutable</key>    <string>launcher</string>
    <key>CFBundleIdentifier</key>   <string>com.slg.doc2pdf</string>
    <key>CFBundleName</key>         <string>doc2pdf</string>
    <key>CFBundleDisplayName</key>  <string>doc2pdf</string>
    <key>CFBundleVersion</key>      <string>1.0</string>
    <key>CFBundleShortVersionString</key> <string>1.0</string>
    <key>CFBundlePackageType</key>  <string>APPL</string>
    <key>NSHighResolutionCapable</key> <true/>
    <key>CFBundleDocumentTypes</key>
    <array>
        <dict>
            <key>CFBundleTypeExtensions</key>
            <array><string>docx</string></array>
            <key>CFBundleTypeName</key>   <string>Word Document</string>
            <key>CFBundleTypeRole</key>   <string>Viewer</string>
            <key>LSHandlerRank</key>      <string>Alternate</string>
        </dict>
    </array>
</dict>
</plist>
"""


def launcher_script(script_dir: str) -> str:
    return f"""\
#!/bin/bash
# Lanzador del .app doc2pdf.
# Recibe archivos .docx arrastrados sobre el ícono del Dock,
# o muestra un selector de archivos si se abre sin argumentos.

SCRIPT_DIR="{script_dir}"

run_for_file() {{
    local FILE="$1"
    # Escribe un .command temporal para abrir en Terminal sin problemas de comillas
    local TMP
    TMP=$(mktemp /tmp/doc2pdf_XXXXXX.command)
    printf '#!/bin/bash\\ncd "%s"\\npython3 doc2pdf.py "$1"\\n' "$SCRIPT_DIR" > "$TMP"
    # Sobreescribir con el archivo concreto interpolado
    printf '#!/bin/bash\\ncd "%s"\\npython3 doc2pdf.py "%s"\\n' "$SCRIPT_DIR" "$FILE" > "$TMP"
    chmod +x "$TMP"
    open -a Terminal "$TMP"
}}

if [ $# -eq 0 ]; then
    # Sin argumentos: mostrar selector de archivo
    FILE=$(osascript -e \\
        'POSIX path of (choose file with prompt "Selecciona el archivo .docx:" \\
        of type {{"org.openxmlformats.wordprocessingml.document", "docx"}})' 2>/dev/null)
    [ -z "$FILE" ] && exit 0
    run_for_file "$FILE"
else
    for FILE in "$@"; do
        run_for_file "$FILE"
    done
fi
"""


# ---------------------------------------------------------------------------
# Contenido del Quick Action (Finder Service)
# ---------------------------------------------------------------------------

def document_wflow(script_dir: str) -> str:
    nl = "\n"
    shell_cmd = (
        "SCRIPT_DIR=" + '"' + script_dir + '"' + nl
        + "for f in \"$@\"" + nl
        + "do" + nl
        + "  TMP=$(mktemp /tmp/doc2pdf_XXXXXX.command)" + nl
        + "  printf '#!/bin/bash\\ncd \"" + script_dir + "\"\\npython3 doc2pdf.py \"%s\"\\n' \"$f\" > \"$TMP\"" + nl
        + "  chmod +x \"$TMP\"" + nl
        + "  open -a Terminal \"$TMP\"" + nl
        + "done"
    )

    return f"""\
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
    "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>AMApplicationBuild</key>   <string>521</string>
    <key>AMApplicationVersion</key> <string>2.10</string>
    <key>AMDocumentVersion</key>    <string>2</string>
    <key>actions</key>
    <array>
        <dict>
            <key>action</key>
            <dict>
                <key>AMAccepts</key>
                <dict>
                    <key>Container</key> <string>List</string>
                    <key>Optional</key>  <true/>
                    <key>Types</key>
                    <array><string>com.apple.cocoa.path</string></array>
                </dict>
                <key>AMActionVersion</key> <string>2.0.3</string>
                <key>AMApplication</key>
                <array><string>Finder</string></array>
                <key>AMParameterProperties</key>
                <dict>
                    <key>COMMAND_STRING</key>         <dict/>
                    <key>CheckedForUserDefaultShell</key> <dict/>
                    <key>inputMethod</key>            <dict/>
                    <key>shell</key>                  <dict/>
                    <key>source</key>                 <dict/>
                </dict>
                <key>AMProvides</key>
                <dict>
                    <key>Container</key> <string>List</string>
                    <key>Types</key>
                    <array><string>com.apple.cocoa.path</string></array>
                </dict>
                <key>ActionBundlePath</key>
                <string>/System/Library/Automator/Run Shell Script.action</string>
                <key>ActionName</key>
                <string>Ejecutar Script de Shell</string>
                <key>ActionParameters</key>
                <dict>
                    <key>COMMAND_STRING</key>
                    <string>{shell_cmd}</string>
                    <key>CheckedForUserDefaultShell</key> <true/>
                    <key>inputMethod</key>  <integer>1</integer>
                    <key>shell</key>        <string>/bin/bash</string>
                    <key>source</key>       <string></string>
                </dict>
                <key>BundleIdentifier</key>
                <string>com.apple.automator.shell</string>
                <key>CFBundleVersion</key>    <string>2.0.3</string>
                <key>CanShowSelectedItemsWhenRun</key> <false/>
                <key>CanShowWhenRun</key>     <true/>
                <key>Category</key>
                <array><string>AMCategoryUtilities</string></array>
                <key>Class Name</key>         <string>RunShellScriptAction</string>
                <key>InputUUID</key>
                <string>F85F9B17-8F6F-4B10-B27A-8F73A72EC27B</string>
                <key>Keywords</key>
                <array><string>Shell</string></array>
                <key>OutputUUID</key>
                <string>C8E8E6DC-3E87-4D8B-B98F-4F4B3B1A2A3C</string>
                <key>UUID</key>
                <string>A7D8E9F0-1234-5678-9ABC-DEF012345678</string>
                <key>UnlocalizedApplications</key>
                <array><string>Automator</string></array>
                <key>arguments</key>    <dict/>
                <key>isViewVisible</key><true/>
                <key>location</key>     <string>309.000000:253.000000</string>
                <key>nibName</key>      <string>RunShellScriptView</string>
                <key>variableName</key> <string>result</string>
            </dict>
        </dict>
    </array>
    <key>connectors</key>
    <dict/>
    <key>workflowMetaData</key>
    <dict>
        <key>serviceInputTypeIdentifier</key>
        <string>com.apple.Automator.fileSystemObject</string>
        <key>serviceOutputTypeIdentifier</key>
        <string>com.apple.Automator.nothing</string>
        <key>serviceProcessesInput</key>  <integer>0</integer>
        <key>systemImageName</key>        <string>NSActionTemplate</string>
        <key>useAutomaticInputType</key>  <false/>
        <key>workflowTypeIdentifier</key>
        <string>com.apple.Automator.servicesMenu</string>
    </dict>
</dict>
</plist>
"""


SERVICE_INFO_PLIST = """\
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
    "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>NSServices</key>
    <array>
        <dict>
            <key>NSMenuItem</key>
            <dict><key>default</key><string>Procesar con doc2pdf</string></dict>
            <key>NSMessage</key>
            <string>runWorkflowAsService</string>
            <key>NSSendFileTypes</key>
            <array>
                <string>org.openxmlformats.wordprocessingml.document</string>
            </array>
        </dict>
    </array>
</dict>
</plist>
"""


# ---------------------------------------------------------------------------
# Instalación
# ---------------------------------------------------------------------------

def sep(titulo=""):
    linea = "=" * 55
    print(f"\n{linea}" + (f"\n  {titulo}" if titulo else "") + f"\n{linea}")


def instalar_app(script_dir: str):
    app_path = APP_DIR / "doc2pdf.app"
    macos_dir = app_path / "Contents" / "MacOS"
    macos_dir.mkdir(parents=True, exist_ok=True)
    (app_path / "Contents" / "Resources").mkdir(exist_ok=True)

    (app_path / "Contents" / "Info.plist").write_text(INFO_PLIST)

    launcher = macos_dir / "launcher"
    launcher.write_text(launcher_script(script_dir))
    launcher.chmod(0o755)

    print(f"✅  doc2pdf.app instalada en:\n    {app_path}")
    return app_path


def instalar_quick_action(script_dir: str):
    svc_dir = SERVICES_DIR / "Procesar con doc2pdf.workflow" / "Contents"
    svc_dir.mkdir(parents=True, exist_ok=True)

    (svc_dir / "document.wflow").write_text(document_wflow(script_dir))
    (svc_dir / "Info.plist").write_text(SERVICE_INFO_PLIST)

    print(f"✅  Quick Action instalada en:\n    {svc_dir.parent}")


def refrescar_servicios():
    print("\n🔄  Registrando servicios del sistema...")
    subprocess.run(["/System/Library/CoreServices/pbs", "-update"],
                   capture_output=True)
    subprocess.run(["killall", "cfprefsd"], capture_output=True)
    subprocess.run(["killall", "Finder"], capture_output=True)


def main():
    if sys.platform != "darwin":
        print("⚠️  Este script es solo para macOS.")
        sys.exit(1)

    sep("Instalando lanzadores para doc2pdf")
    script_dir = str(SCRIPT_DIR)

    APP_DIR.mkdir(parents=True, exist_ok=True)
    SERVICES_DIR.mkdir(parents=True, exist_ok=True)

    instalar_app(script_dir)
    instalar_quick_action(script_dir)
    refrescar_servicios()

    sep("✅  ¡Instalación completa!")
    print("""
OPCIÓN A — Ícono en el Dock (arrastrar y soltar)
  1. Abre Finder → ve a tu carpeta "Aplicaciones" del usuario.
     (Finder → menú Ir → Inicio → carpeta Applications)
  2. Arrastra "doc2pdf.app" al Dock.
  3. Para procesar: arrastra un .docx directamente sobre ese ícono.
     O doble-clic en el ícono para elegir el archivo con un selector.

OPCIÓN B — Click derecho en cualquier .docx del Finder
  1. Click derecho sobre un archivo .docx.
  2. Servicios → "Procesar con doc2pdf".
  Si no aparece en el menú:
    → Ajustes del sistema → Teclado → Atajos de teclado
    → Servicios → busca "Procesar con doc2pdf" y actívalo.

En ambos casos se abrirá una ventana de Terminal
mostrando el progreso, y recibirás una notificación
de macOS cuando el PDF ya esté en Drive.
""")


if __name__ == "__main__":
    main()
