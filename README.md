# Creador de Presentaciones Automático

Este repositorio contiene una pequeña aplicación en Python (`index.py`) que genera presentaciones PowerPoint a partir de una plantilla y un archivo Excel, convierte cada presentación a PDF y elimina los archivos `.pptx` sólo si la conversión a PDF fue exitosa.

## Flujo del programa

1. El usuario abre la aplicación (`index.py`) y desde la interfaz selecciona:
   - Un archivo Excel (`.xlsx`) con los datos.
   - Una plantilla PowerPoint (`.pptx`) que contiene marcadores de texto como `{{A}}`, `{{B}}`, `{{C}}...` que serán reemplazados por los valores de cada fila.
   - Una carpeta de salida donde se guardarán los archivos generados.
2. El programa lee el Excel y toma sólo las filas de datos (salta la fila 1 que se considera encabezado).
3. Para cada fila de datos:
   - Crea una copia de la plantilla y reemplaza los marcadores `{{A}}`, `{{B}}`, ... por los valores de las columnas.
   - Guarda la presentación en la carpeta de salida como `NOMBRE_GENERADO.pptx`.
4. Conversión a PDF:
   - Para cada `.pptx` generado se intenta convertir a PDF.
   - En Windows se intentará primero usar PowerPoint vía COM (si tenés Microsoft Office instalado y `pywin32` o `comtypes` disponible).
   - Si la conversión vía PowerPoint no está disponible o falla, se usa LibreOffice (`soffice`) como *fallback*.
5. Eliminación de `.pptx`:
   - Sólo se borra el archivo `.pptx` si existe el PDF resultante después de la conversión.
   - Si la conversión falla o el PDF no se encuentra, el `.pptx` se conserva y el programa mostrará una advertencia.

## Requisitos

- Windows, macOS o Linux (la conversión via PowerPoint COM sólo aplica en Windows con MS Office instalado).
- Python 3.8+ (recomendado 3.10+).
- Tkinter (incluido con la mayoría de instalaciones de Python en escritorio).

Paquetes Python requeridos (instalación recomendada):

```powershell
pip install python-pptx pandas
# Para usar conversión vía PowerPoint en Windows (opcional, requiere MS Office instalado):
pip install pywin32 comtypes
# Herramientas útiles para empaquetar y debug:
pip install pyinstaller
```

El proyecto también usa módulos estándar: os, sys, threading, subprocess, shutil, platform, webbrowser, tkinter.

## Cómo ejecutar en desarrollo

1. Crear/activar un virtualenv (recomendado).
2. Instalar dependencias (PowerShell):

```powershell
python -m pip install -r requirements.txt
```

3. Ejecutar la aplicación desde la carpeta del proyecto (para ver errores en consola):

```powershell
python .\index.py
```

Nota: cuando pruebes por primera vez, ejecuta desde la terminal para ver trazas y errores (no con doble clic).

## Construir un ejecutable con PyInstaller

Recomendación: primero generar con consola visible para depurar; después crear la versión sin consola.

Comando sugerido (Windows — añade icono y datos):

```powershell
# Probar con consola (útil para ver errores)
pyinstaller --onefile --add-data "icono.ico;." --hidden-import=win32com --hidden-import=comtypes index.py

# Cuando esté listo, crear sin consola
pyinstaller --noconsole --onefile --add-data "icono.ico;." --hidden-import=win32com --hidden-import=comtypes --icon=icono.ico index.py
```

Notas:
- El separador en --add-data en Windows es `;` (en macOS/Linux es `:`).
- Agregar `--hidden-import=win32com` y `--hidden-import=comtypes` evita que PyInstaller omita imports dinámicos usados por COM.
- Para incluir plantillas u otros recursos (p. ej. `plantilla.pptx`), añadir `--add-data "ruta\plantilla.pptx;."`.

Uso de resource_path():
- El código incluye un helper resource_path(relative_path) que localiza recursos tanto en desarrollo como cuando la app está empaquetada por PyInstaller (sys._MEIPASS). Asegurate de cargar iconos/plantillas usando resource_path("icono.ico") o de incluirlos con --add-data al empaquetar.

## Interfaz y comportamiento

- La app ejecuta la generación y conversión en un hilo separado y actualiza una barra de progreso en la UI (por eso requerimos tkinter y threading).
- La conversión por PowerPoint usa pywin32/comtypes y requiere que PowerPoint esté instalado y accesible.
- La conversión por LibreOffice requiere que `soffice` esté instalado y accesible en el PATH (o usar ruta absoluta).

## Troubleshooting rápido

- Pylance/VSCode marca import missing para `pptx` o `comtypes`: instalá las dependencias en el intérprete que usa VS Code (Python: Select Interpreter).
- Si la app no inicia: ejecutá `python index.py` en terminal y pegá el traceback.
- Si PowerPoint COM falla: instalá `pywin32` y reiniciá el intérprete; como fallback usa LibreOffice.
- Si LibreOffice no convierte: comprobá que `soffice` está en PATH o que la ruta usada es correcta. Para diagnóstico, ejecutá `soffice --version` en terminal.
- Al empaquetar con PyInstaller, probar primero sin `--noconsole` y revisar la salida/traza.

## Buenas prácticas al publicar en GitHub

- No subir carpetas generadas por PyInstaller (`dist/`, `build/`) ni binarios al tree principal. Usar GitHub Releases para distribuir ejecutables.
- Añadir `.gitignore` (ya incluido).
- Añadir `LICENSE` (p. ej. MIT) y `requirements.txt`.
- No incluir datos sensibles ni rutas absolutas en el repo.

## Posibles mejoras (ya listadas en el código)

- Añadir opción UI para elegir método de conversión (PowerPoint / LibreOffice / automático).
- Guardar logs en archivo con detalle de conversiones y eliminaciones.
- Soporte para paralelizar conversiones si el volumen es grande.
- Validaciones adicionales en nombres y contenido del Excel.

## Contribuciones

Pull requests y issues son bienvenidos. Incluí trazas y pasos para reproducir cualquier bug.

## Licencia

Este proyecto se distribuye con licencia MIT (adaptá según necesites).
