import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.ttk as ttk
import pandas as pd
from pptx import Presentation
import subprocess # Añadimos esta importación
import platform
import shutil
import webbrowser

def resource_path(relative_path):
    """
    Devuelve la ruta absoluta a un recurso, funcionando tanto en desarrollo
    como cuando la aplicación está "frozen" por PyInstaller.
    Uso: resource_path("icono.ico") o resource_path("data/plantilla.pptx")
    """
    try:
        base_path = sys._MEIPASS  # type: ignore[attr-defined]
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

class GeneradorPresentaciones:
    def __init__(self, root):
        self.root = root
        self.root.title("Generador de Presentaciones Automático")
        # Ventana más grande para que todos los controles sean visibles
        self.root.geometry("650x550")
        self.root.configure(bg="#1e1e1e")
        # Permitir redimensionar para mayor flexibilidad
        self.root.resizable(True, True)

        self.excel_path = ""
        self.pptx_path = ""
        self.carpeta_salida = ""

        # === ESTILOS ===
        self.estilo_label = {"bg": "#1e1e1e", "fg": "white"}
        self.estilo_entry = {"width": 50, "font": ("Arial", 10)}
        self.estilo_btn = {
            "bg": "#2a2a2a", "activebackground": "#d17d1d",
            "fg": "white", "padx": 10, "pady": 6,
            "activeforeground": "white", "font": ("Arial", 9, "bold")
        }
        self.estilo_labelframe = {"bg": "#1e1e1e", "fg": "white", "font": ("Arial", 11, "bold")}

        self.progress_var = tk.IntVar(value=0)
        self.progress_max = 100

        self.setup_ui()

    def setup_ui(self):
        # === Frame de archivos ===
        frame_archivos = tk.LabelFrame(self.root, text="📁 Archivos necesarios", **self.estilo_labelframe)
        frame_archivos.pack(fill="x", padx=20, pady=(20, 10))

        tk.Button(frame_archivos, text="Seleccionar Excel", command=self.cargar_excel, **self.estilo_btn) \
            .grid(row=0, column=0, padx=10, pady=8, sticky="w")
        self.lbl_excel = tk.Label(frame_archivos, text="Ningún archivo seleccionado", **self.estilo_label)
        self.lbl_excel.grid(row=0, column=1, padx=10, sticky="w")

        tk.Button(frame_archivos, text="Seleccionar plantilla PPTX", command=self.cargar_pptx, **self.estilo_btn) \
            .grid(row=1, column=0, padx=10, pady=8, sticky="w")
        self.lbl_pptx = tk.Label(frame_archivos, text="Ningún archivo seleccionado", **self.estilo_label)
        self.lbl_pptx.grid(row=1, column=1, padx=10, sticky="w")

        tk.Button(frame_archivos, text="Seleccionar carpeta de salida", command=self.cargar_salida, **self.estilo_btn) \
            .grid(row=2, column=0, padx=10, pady=8, sticky="w")
        self.lbl_salida = tk.Label(frame_archivos, text="Ninguna carpeta seleccionada", **self.estilo_label)
        self.lbl_salida.grid(row=2, column=1, padx=10, sticky="w")

        # Botón para abrir la página de descarga de LibreOffice
        tk.Button(frame_archivos, text="Descargar LibreOffice", command=self.abrir_libreoffice, **self.estilo_btn) \
            .grid(row=3, column=0, padx=10, pady=8, sticky="w")
        tk.Label(frame_archivos, text="(Necesario si no tenés PowerPoint)", **self.estilo_label).grid(row=3, column=1, padx=10, sticky="w")

        # === Nombre del archivo ===
        frame_nombre = tk.LabelFrame(self.root, text="📝 Formato del nombre de archivo", **self.estilo_labelframe)
        frame_nombre.pack(fill="x", padx=20, pady=(10, 10))

        tk.Label(frame_nombre,
                text="Usá {{A}}, {{B}}, {{C}}… para reemplazar con valores, ignora fila 1(Encabezados)",
                 **self.estilo_label).pack(pady=(5, 0))
        self.nombre_archivo_entry = tk.Entry(frame_nombre, **self.estilo_entry)
        self.nombre_archivo_entry.insert(0, "Presentación_{{A}}_{{B}}")
        self.nombre_archivo_entry.pack(pady=8)

        # === Barra de progreso y estado ===
        frame_estado = tk.Frame(self.root, bg="#1e1e1e")
        frame_estado.pack(fill="x", padx=20, pady=(0, 10))
        tk.Label(frame_estado, text="Progreso:", **self.estilo_label).grid(row=0, column=0, sticky="w")
        self.progressbar = ttk.Progressbar(frame_estado, maximum=self.progress_max, variable=self.progress_var, length=420, mode="determinate")
        self.progressbar.grid(row=0, column=1, padx=10, sticky="w")
        self.lbl_estado = tk.Label(frame_estado, text="", **self.estilo_label)
        self.lbl_estado.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6,0))

        # === Botón de generar ===
        self.btn_generar = tk.Button(
            self.root, text="▶ Generar presentaciones",
            bg="#d17d1d", fg="white", font=("Arial", 11, "bold"),
            padx=20, pady=10, command=self.generar_presentaciones
        )
        self.btn_generar.pack(pady=(10, 20))
        self.btn_generar.bind("<Enter>", lambda e: self.btn_generar.config(bg="#ff8800"))
        self.btn_generar.bind("<Leave>", lambda e: self.btn_generar.config(bg="#d17d1d"))

    def cargar_excel(self):
        ruta = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if ruta:
            self.excel_path = ruta
            try:
                df = pd.read_excel(ruta)
                filas = len(df) - 1
                self.lbl_excel.config(text=f"✅ {os.path.basename(ruta)} ({filas} filas)", fg="#00ff00")
            except:
                self.lbl_excel.config(text=f"✅ {os.path.basename(ruta)}", fg="#00ff00")

    def cargar_pptx(self):
        ruta = filedialog.askopenfilename(filetypes=[("PowerPoint files", "*.pptx")])
        if ruta:
            self.pptx_path = ruta
            self.lbl_pptx.config(text=f"✅ {os.path.basename(ruta)}", fg="#00ff00")

    def cargar_salida(self):
        carpeta = filedialog.askdirectory()
        if carpeta:
            self.carpeta_salida = carpeta
            self.lbl_salida.config(text=f"✅ {carpeta}", fg="#00ff00")

    def abrir_libreoffice(self):
        """
        Abre la página de descarga de LibreOffice en el navegador.
        Llamado desde el botón "Descargar LibreOffice".
        """
        try:
            webbrowser.open("https://es.libreoffice.org/descarga/")
            messagebox.showinfo("LibreOffice", "Se abrió la página de descarga de LibreOffice en tu navegador.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el navegador:\n{e}")

    def generar_presentaciones(self):
        # Lanzar el trabajo en un hilo para no bloquear la UI
        if not all([self.excel_path, self.pptx_path, self.carpeta_salida]):
            messagebox.showwarning("Advertencia", "Debés cargar Excel, PPTX y carpeta de salida.")
            return

        nombre_plantilla = self.nombre_archivo_entry.get().strip()
        if not nombre_plantilla:
            messagebox.showwarning("Advertencia", "Definí un formato para el nombre del archivo.")
            return

        # Desactivar botón y poner barra a 0 desde el hilo principal
        self.btn_generar.config(state="disabled")
        self.root.after(0, lambda: self.progress_var.set(0))
        self.root.after(0, lambda: self.lbl_estado.config(text="Iniciando generación..."))

        # Iniciar hilo de trabajo
        worker = threading.Thread(target=self._generar_worker, args=(nombre_plantilla,), daemon=True)
        worker.start()

    def _generar_worker(self, nombre_plantilla):
        """
        Lógica que antes estaba en generar_presentaciones().
        Ejecutada en un hilo separado; todas las actualizaciones de UI se hacen con root.after().
        """
        try:
            try:
                df = pd.read_excel(self.excel_path, dtype=str)
            except Exception as e:
                self.root.after(0, lambda: messagebox.showerror("Error", f"No se pudo leer el Excel:\n{e}"))
                return

            df = df.iloc[1:].reset_index(drop=True)
            total_items = max(1, len(df))
            # Definimos progreso como 50% generación PPTX + 50% conversión
            pasos_por_item = 2
            total_pasos = total_items * pasos_por_item
            paso_actual = 0

            letras = [chr(65 + i) for i in range(len(df.columns))]
            pptx_generados = []

            for idx, fila in df.iterrows():
                prs = Presentation(self.pptx_path)

                # Reemplazo {{A}}, {{B}}, …
                for slide in prs.slides:
                    for shape in slide.shapes:
                        if not shape.has_text_frame:
                            continue
                        for paragraph in shape.text_frame.paragraphs:
                            for run in paragraph.runs:
                                text = run.text
                                for i, col in enumerate(df.columns):
                                    marcador = f"{{{{{letras[i]}}}}}"
                                    valor = str(fila[col])
                                    text = text.replace(marcador, valor)
                                run.text = text

                # Nombre dinámico
                nombre_archivo = nombre_plantilla
                for i, col in enumerate(df.columns):
                    marcador = f"{{{{{letras[i]}}}}}"
                    valor = str(fila[col])
                    nombre_archivo = nombre_archivo.replace(marcador, valor)
                nombre_archivo = "".join(c for c in nombre_archivo if c not in "\\/:*?\"<>|")

                pptx_out = os.path.join(self.carpeta_salida, f"{nombre_archivo}.pptx")
                prs.save(pptx_out)
                pptx_generados.append(pptx_out)

                # Actualizar progreso (después de generar PPTX)
                paso_actual += 1
                porcentaje = int(paso_actual / total_pasos * self.progress_max)
                self.root.after(0, lambda p=porcentaje: self.progress_var.set(p))
                self.root.after(0, lambda t=f"Generados {len(pptx_generados)}/{total_items} PPTX...": self.lbl_estado.config(text=t))

            # Convertir y actualizar progreso vía callback
            def progreso_conversion():
                nonlocal paso_actual
                paso_actual += 1
                porcentaje = int(paso_actual / total_pasos * self.progress_max)
                self.root.after(0, lambda p=porcentaje: self.progress_var.set(p))

            self.root.after(0, lambda: self.lbl_estado.config(text="Convirtiendo PPTX a PDF..."))
            self.convertir_a_pdf_en_lote(pptx_generados, self.carpeta_salida, progress_callback=progreso_conversion)

            # Finalizar: habilitar botón y mostrar info
            self.root.after(0, lambda: self.lbl_estado.config(text="Listo"))
            self.root.after(0, lambda: messagebox.showinfo("Listo ✅", f"Se generaron {len(df)} presentaciones y se eliminaron los PPTX en:\n{self.carpeta_salida}"))
        finally:
            self.root.after(0, lambda: self.btn_generar.config(state="normal"))

    def convertir_a_pdf_en_lote(self, rutas_pptx, carpeta_salida, progress_callback=None):
        """
        Convierte cada archivo PPTX a PDF.
        Se admite progress_callback() que se ejecuta después de procesar cada archivo (puede llamarse desde thread).
        """

        def convertir_con_powerpoint(pptx_path, pdf_path):
            # Intentar usar win32com (pywin32) o comtypes si están instalados
            try:
                # Preferir win32com si está disponible
                try:
                    from win32com.client import Dispatch
                    ppt_app = Dispatch("PowerPoint.Application")
                    presentation = ppt_app.Presentations.Open(pptx_path, WithWindow=False)
                    presentation.SaveAs(pdf_path, 32)  # 32 = ppSaveAsPDF
                    presentation.Close()
                    ppt_app.Quit()
                    return True
                except Exception:
                    # Intentar con comtypes
                    import comtypes.client
                    powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
                    presentation = powerpoint.Presentations.Open(pptx_path, 0, 0, 0)
                    presentation.SaveAs(pdf_path, 32)
                    presentation.Close()
                    powerpoint.Quit()
                    return True
            except Exception:
                return False

        def convertir_con_soffice(pptx_path, pdf_path):
            # Usar LibreOffice (soffice) como fallback
            try:
                soffice_exe = shutil.which("soffice") or shutil.which("soffice.exe")
                if not soffice_exe:
                    return False

                comando = [soffice_exe, "--headless", "--convert-to", "pdf", pptx_path, "--outdir", os.path.dirname(pdf_path)]
                resultado = subprocess.run(comando, capture_output=True, text=True)
                # Comprobar si el PDF fue creado
                if os.path.exists(pdf_path):
                    return True
                # A veces LibreOffice crea el PDF con el nombre base del PPTX; verificar
                posible = os.path.splitext(pptx_path)[0] + ".pdf"
                return os.path.exists(posible)
            except Exception:
                return False

        errores = []
        for ruta in rutas_pptx:
            pdf_esperado = os.path.splitext(ruta)[0] + ".pdf"
            convertido = False

            if platform.system().lower().startswith("win"):
                convertido = convertir_con_powerpoint(ruta, pdf_esperado)

            if not convertido:
                convertido = convertir_con_soffice(ruta, pdf_esperado)

            if convertido:
                if not os.path.exists(pdf_esperado):
                    posible = os.path.splitext(ruta)[0] + ".pdf"
                    if os.path.exists(posible):
                        pdf_esperado = posible

                if os.path.exists(pdf_esperado):
                    try:
                        os.remove(ruta)
                    except OSError as e:
                        errores.append(f"No se pudo eliminar {ruta}: {e}")
                else:
                    errores.append(f"Conversión reportada pero no se encontró el PDF para {ruta}")
            else:
                errores.append(f"No se pudo convertir {ruta} a PDF (PowerPoint/LibreOffice no disponibles o error).")

            # Llamar al callback de progreso (si se proporcionó)
            if progress_callback:
                try:
                    progress_callback()
                except Exception:
                    pass

        # Mostrar resumen de errores (si hubo)
        if errores:
            mensaje = "\n".join(errores[:10])
            if len(errores) > 10:
                mensaje += f"\n...y {len(errores)-10} errores más"
            self.root.after(0, lambda: messagebox.showwarning("Conversión parcial", f"Algunos archivos no se convirtieron/ eliminaron correctamente:\n{mensaje}"))
        else:
            # Actualizar estado si no hubo errores
            self.root.after(0, lambda: self.lbl_estado.config(text="Conversión completada sin errores"))

if __name__ == "__main__":
    import traceback
    root = tk.Tk()
    try:
        app = GeneradorPresentaciones(root)

        # Intentar cargar icono empacado con PyInstaller (si existe)
        try:
            icon_path = resource_path("icono.ico")
            if os.path.exists(icon_path):
                root.iconbitmap(icon_path)
        except Exception:
            # ignorar si falla el icono
            pass

        root.mainloop()
    except Exception as e:
        # Mostrar traza en consola y un messagebox para diagnóstico
        traceback.print_exc()
        try:
            messagebox.showerror("Error al iniciar", f"Ocurrió un error al iniciar la aplicación:\n{e}")
        except Exception:
            pass