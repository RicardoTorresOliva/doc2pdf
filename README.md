# doc2pdf — Automatizador de documentos

Inserta tu logo en el encabezado de un `.docx`, lo convierte a PDF con LibreOffice y lo sube directamente a la carpeta de Google Drive que elijas.

---

## Tabla de contenidos

1. [Requisitos](#1-requisitos)
2. [Instalar dependencias de Python](#2-instalar-dependencias-de-python)
3. [Instalar LibreOffice](#3-instalar-libreoffice)
4. [Obtener credentials.json de Google](#4-obtener-credentialsjson-de-google)
5. [Cómo correr el script](#5-cómo-correr-el-script)
6. [Agregar preferencias de carpetas](#6-agregar-preferencias-de-carpetas)
7. [Estructura de archivos](#7-estructura-de-archivos)
8. [Solución de problemas frecuentes](#8-solución-de-problemas-frecuentes)

---

## 1. Requisitos

| Requisito | Versión mínima |
|-----------|---------------|
| Python | 3.11 o superior |
| LibreOffice | 7.x o superior |
| macOS | Ventura o superior (también funciona en Sonoma/Sequoia) |
| Cuenta de Google | Con acceso a Google Drive |

---

## 2. Instalar dependencias de Python

Abre la Terminal y navega a la carpeta del script:

```bash
cd /Users/ricardotorresoliva/Documents/doc2pdf
```

Instala todas las dependencias de una vez:

```bash
pip install -r requirements.txt
```

> **Nota:** Si tienes varias versiones de Python, usa `pip3` en lugar de `pip`.

Para verificar que todo quedó instalado:

```bash
pip show python-docx google-api-python-client
```

---

## 3. Instalar LibreOffice

El script usa LibreOffice para convertir `.docx` a PDF. Si no lo tienes instalado,
el script te lo indicará con instrucciones. Aquí el resumen:

### Opción A — Homebrew (recomendado)

```bash
# Instalar Homebrew si no lo tienes
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"

# Instalar LibreOffice
brew install --cask libreoffice
```

### Opción B — Descarga directa

1. Ve a <https://www.libreoffice.org/download/download-libreoffice/>
2. Selecciona la versión para **macOS**.
   - Si tu Mac tiene chip Apple Silicon (M1/M2/M3/M4): descarga la versión **aarch64**.
   - Si tu Mac tiene Intel: descarga la versión **x86_64**.
3. Abre el archivo `.dmg`.
4. Arrastra el ícono de LibreOffice a la carpeta **Aplicaciones**.

---

## 4. Obtener credentials.json de Google

Este es el paso más largo. Sigue cada paso con cuidado — solo necesitas hacerlo **una vez**.

### Paso 1 — Crear un proyecto en Google Cloud

1. Abre <https://console.cloud.google.com/> en tu navegador.
2. Inicia sesión con tu cuenta de Google.
3. En la barra superior, haz clic en el selector de proyectos (junto al logo de Google Cloud).
4. Clic en **"Nuevo proyecto"**.
5. Ponle un nombre (por ejemplo: `doc2pdf`) y haz clic en **Crear**.
6. Asegúrate de que ese proyecto quede seleccionado en el selector.

### Paso 2 — Habilitar la API de Google Drive

1. En el menú izquierdo: **APIs y servicios → Biblioteca**.
2. En el buscador escribe: `Google Drive API`.
3. Haz clic en el resultado **"Google Drive API"**.
4. Clic en el botón azul **"Habilitar"**.

### Paso 3 — Configurar la pantalla de consentimiento OAuth

1. En el menú izquierdo: **APIs y servicios → Pantalla de consentimiento de OAuth**.
2. Elige **"Externo"** y haz clic en **Crear**.
3. Rellena:
   - **Nombre de la aplicación:** `doc2pdf`
   - **Correo electrónico de asistencia al usuario:** tu correo de Google
   - **Correo electrónico de contacto del desarrollador:** tu correo de Google
4. Haz clic en **Guardar y continuar** tres veces (las secciones de permisos y usuarios
   de prueba las puedes dejar vacías por ahora).
5. En la última pantalla, haz clic en **Volver al panel**.
6. En la sección **"Usuarios de prueba"**, haz clic en **"+ Agregar usuarios"** y agrega
   tu correo de Google. Guarda.

> **Importante:** Mientras la app esté en modo de prueba (no publicada), solo los usuarios
> de prueba pueden autorizar. Con agregar tu propio correo es suficiente.

### Paso 4 — Crear las credenciales OAuth 2.0

1. En el menú izquierdo: **APIs y servicios → Credenciales**.
2. Clic en **"+ Crear credenciales"** → **"ID de cliente OAuth 2.0"**.
3. En **Tipo de aplicación** selecciona: **"Aplicación de escritorio"**.
4. Nombre: `doc2pdf-desktop` (o el que prefieras).
5. Clic en **Crear**.
6. En el diálogo que aparece, haz clic en **"Descargar JSON"**.
7. Guarda el archivo descargado como **`credentials.json`** en la carpeta del script:
   ```
   /Users/ricardotorresoliva/Documents/doc2pdf/credentials.json
   ```

### Paso 5 — Primera autorización (automática al correr el script)

La primera vez que corras el script, se abrirá tu navegador con una pantalla de Google.

1. Elige tu cuenta de Google.
2. Verás un aviso de que la app "no está verificada" — haz clic en **"Avanzado"** →
   **"Ir a doc2pdf (no seguro)"**.
3. Revisa los permisos y haz clic en **Permitir**.
4. El navegador mostrará: `The authentication flow has completed`.
5. Cierra esa pestaña y vuelve a la Terminal.

A partir de ese momento, el script guarda el token en `token.json` y no volverá a
pedir autorización (hasta que el token expire o lo elimines manualmente).

---

## 5. Cómo correr el script

### Uso básico

```bash
python doc2pdf.py /ruta/completa/al/documento.docx
```

### Ejemplos reales

```bash
# Documento en el Escritorio
python doc2pdf.py /Users/ricardotorresoliva/Desktop/Propuesta-SLG-Mayo.docx

# Documento en Documentos
python doc2pdf.py /Users/ricardotorresoliva/Documents/Contratos/Contrato-JJC-2025.docx

# Con ruta relativa desde la carpeta del script
cd /Users/ricardotorresoliva/Documents/doc2pdf
python doc2pdf.py ~/Desktop/Informe-Mensual.docx
```

### Flujo completo de cada ejecución

```
1. Inserta el logo en el encabezado del .docx  (sin tocar el original)
2. Convierte el .docx modificado a PDF con LibreOffice
3. Guarda una copia del PDF junto al .docx original
4. Se autentica con Google Drive (o renueva el token si ya existe)
5. Elige la carpeta de destino:
   - Si hay una preferencia configurada que coincida → usa esa carpeta.
   - Si no → sube a la carpeta "doc2pdf" en la raíz de tu Drive
     (la crea automáticamente la primera vez).
6. Muestra el nombre, carpeta y link directo del archivo subido.
```

> **Tip:** después de ejecutar, puedes mover el PDF dentro de Drive desde el navegador
> si quieres organizarlo en otra carpeta. El script no sobrescribe archivos: si ya existe
> uno con el mismo nombre, crea una versión nueva al lado.

---

## 6. Agregar preferencias de carpetas

Edita el archivo `doc2pdf_prefs.json` con cualquier editor de texto (TextEdit, VS Code, etc.).

### Cómo obtener el ID de una carpeta de Drive

1. Abre Google Drive en el navegador (<https://drive.google.com>).
2. Navega hasta la carpeta que quieres usar como destino.
3. Copia la URL de la barra de dirección. Tendrá este formato:
   ```
   https://drive.google.com/drive/folders/1ABC123def456GHI789jkl
   ```
4. El **folder_id** es todo lo que viene después de `/folders/`:
   ```
   1ABC123def456GHI789jkl
   ```

### Ejemplo de preferencias configuradas

```json
{
  "preferencias": {
    "slg,reporte": {
      "folder_id": "1ABC123def456GHI789jkl",
      "nombre_carpeta": "Documentos SLG / Reportes"
    },
    "contrato": {
      "folder_id": "2XYZ789abc123DEF456ghi",
      "nombre_carpeta": "Contratos Generales"
    },
    "jjc,informe": {
      "folder_id": "3MNO456pqr789STU012vwx",
      "nombre_carpeta": "JJC / Reportes"
    }
  }
}
```

### Cómo funcionan las palabras clave

| Clave en JSON | Aplica cuando el nombre del PDF contiene... |
|---------------|---------------------------------------------|
| `"slg,reporte"` | **ambas** palabras `slg` y `reporte` |
| `"contrato"` | la palabra `contrato` |
| `"jjc,informe"` | **ambas** palabras `jjc` e `informe` |

La comparación no distingue entre mayúsculas y minúsculas.

**Ejemplos:**
- `Reporte-SLG-Abril.pdf` → aplica `"slg,reporte"` ✅
- `Contrato-Empresa.pdf` → aplica `"contrato"` ✅
- `Propuesta-JJC.pdf` → no aplica ninguna (muestra menú) ℹ️

---

## 7. Estructura de archivos

```
/Users/ricardotorresoliva/Documents/doc2pdf/
├── doc2pdf.py          # Script principal
├── requirements.txt    # Dependencias de Python
├── doc2pdf_prefs.json  # Preferencias de carpetas (editable por ti)
├── README.md           # Este archivo
├── credentials.json    # TUS credenciales de Google (NO compartir)
└── token.json          # Token de acceso (se crea automáticamente)
```

> **Seguridad:** No compartas `credentials.json` ni `token.json` con nadie.
> Si alguien los obtiene, puede acceder a tu Google Drive.

---

## 8. Solución de problemas frecuentes

### "No se encontró el archivo credentials.json"
Sigue la sección [4. Obtener credentials.json de Google](#4-obtener-credentialsjson-de-google).

### "LibreOffice no está instalado"
Sigue la sección [3. Instalar LibreOffice](#3-instalar-libreoffice).

### "Error al autenticar con Google"
- Verifica que `credentials.json` sea válido (no esté vacío ni dañado).
- Asegúrate de haber habilitado la **Google Drive API** (Paso 2 de la sección 4).
- Comprueba que tu correo esté en la lista de **usuarios de prueba** (Paso 3 de la sección 4).
- Elimina `token.json` y vuelve a correr el script para re-autorizar desde cero.

### "No se encontraron carpetas en Drive"
- Verifica tu conexión a internet.
- Crea al menos una carpeta en Google Drive desde el navegador y vuelve a intentar.

### El PDF no tiene el logo
- Verifica que la ruta del logo en `doc2pdf.py` (variable `LOGO_PATH`) apunte al archivo correcto.
- Comprueba que el archivo de imagen exista en esa ruta exacta.

### LibreOffice falla con "Error al convertir a PDF"
- Asegúrate de que LibreOffice no esté abierto. Ciérralo completamente y vuelve a intentar.
- Si el documento está protegido con contraseña, ábrelo en Word, quita la protección y vuelve a intentar.

### "Token expirado" o errores de autenticación después de varios días
Elimina el archivo `token.json` y vuelve a correr el script. Se abrirá el navegador
para re-autorizar y se generará un nuevo token automáticamente.
