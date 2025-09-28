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
- Python 3.8+ (se recomienda 3.10+).

Paquetes Python requeridos (instalación recomendada):

```powershell
pip install python-pptx pandas
# Para usar conversión vía PowerPoint en Windows (opcional, requiere MS Office instalado):
pip install pywin32
# Alternativa a pywin32 si preferís comtypes:
pip install comtypes
```

Para la conversión por LibreOffice, instalá LibreOffice y asegurate de que `soffice` esté en el PATH del sistema.

Enlace de descarga de LibreOffice:

- Página oficial: https://www.libreoffice.org/download/download/

En Windows típicamente la ruta al ejecutable es:

```
C:\Program Files\LibreOffice\program\soffice.exe
```

Si no está en el PATH, añadí la carpeta `...\LibreOffice\program` al PATH o usá la ruta completa en el sistema.

## Cómo ejecutar

1. Instalar dependencias (PowerShell):

```powershell
pip install python-pptx pandas
# Si usarás PowerPoint COM (Windows):
pip install pywin32
```

2. Iniciar la aplicación (desde la carpeta del proyecto):

```powershell
python .\index.py
```

3. En la GUI: seleccionar Excel, plantilla PPTX y carpeta de salida. Pulsar "Generar presentaciones".

## Notas y recomendaciones

- Asegurate de que los encabezados en el Excel estén en la primera fila, y los datos comiencen en la fila 2.
- Evitá caracteres inválidos en el nombre del archivo (el programa filtra automáticamente los caracteres prohibidos de Windows como `\\/:*?"<>|`).
- Si hay muchas presentaciones, la conversión puede tardar (especialmente si se usa PowerPoint COM, porque abre PowerPoint por cada archivo). Si necesitás rendimiento, puedo agregar ejecución en paralelo o mejorar la estrategia de conversión.
- Si LibreOffice no está instalado o `soffice` no está en el PATH, la conversión por ese método fallará; en ese caso el programa mostrará una advertencia y conservará los `.pptx` que no se pudieron convertir.

## Mensajes y errores comunes

- "No se pudo leer el Excel": Revisa que el archivo esté bien formado y en formato `.xlsx`.
- "No se pudo convertir ... a PDF": Puede faltar LibreOffice o PowerPoint no disponible; revisá que `soffice` esté en PATH o instalá `pywin32` si tenés Office.
- "No se pudo eliminar ...": Problema de permisos o el archivo está abierto por otro proceso. Cerrá PowerPoint/visor de PDFs y volvé a intentar.

## Posibles mejoras

- Agregar una opción en la UI para elegir el método de conversión (PowerPoint / LibreOffice / automático).
- Añadir un log (archivo) con detalle de cada conversión y eliminación.
- Paralelizar conversiones para acelerar el proceso en máquinas con múltiples núcleos.

## Contribuciones

Pull requests bienvenidas. Abre un issue si encontrás un bug o querés una mejora.

## Licencia

Este proyecto se distribuye con licencia MIT (adaptá según necesites).
