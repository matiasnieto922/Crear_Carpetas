# ---------------------------
# Instalar las funciones qrcode y shutil
# pip install qrcode[pil] python-docx pillow
# ---------------------------
import os
import re
import qrcode
import shutil
import tkinter as tk
from tkinter import ttk, messagebox
from docx import Document
from datetime import datetime
import threading
import sys
from PIL import Image, ImageTk
import webbrowser
import urllib.parse
import unicodedata

# Variables globales para la fecha
fecha_actual = datetime.now()
dia_hoy = fecha_actual.strftime('%d')
año = str(fecha_actual.year)
meses = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
]
mes = meses[fecha_actual.month - 1]

# ---------------------------
# Funciones para trabajar en el WORD y reemplazar
# ---------------------------
def replace_text_preserve_format(paragraph, key, replacement):
    full_text = "".join(run.text for run in paragraph.runs)
    while key in full_text:
        start_idx = full_text.find(key)
        end_idx = start_idx + len(key)
        current_index = 0
        replaced = False
        for run in paragraph.runs:
            run_text = run.text
            run_len = len(run_text)
            run_start = current_index
            run_end = current_index + run_len
            if run_end <= start_idx or run_start >= end_idx:
                current_index += run_len
                continue
            new_run_text = ""
            for i, char in enumerate(run_text):
                global_index = current_index + i
                if start_idx <= global_index < end_idx:
                    if global_index == start_idx and not replaced:
                        new_run_text += replacement
                        replaced = True
                else:
                    new_run_text += char
            run.text = new_run_text
            current_index += run_len
        full_text = "".join(run.text for run in paragraph.runs)

def replace_text_in_paragraphs_with_format(paragraphs, replacements):
    problem_keys = {"<<Titular Mayúscula>>", "<<Fecha número>>", "<<Titular Nombre Propio>>",
                    "<<Localidad_M>>", "<<Ubicacion>>", "<<Ubicacion_M>>", "<<Numero de Padron>>"}
    for para in paragraphs:
        for key, val in replacements.items():
            if key in para.text:
                if key in problem_keys:
                    replace_text_preserve_format(para, key, val)
                else:
                    for run in para.runs:
                        run.text = run.text.replace(key, val)

def replace_text_in_tables_with_format(tables, replacements):
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                replace_text_in_paragraphs_with_format(cell.paragraphs, replacements)
                if cell.tables:
                    replace_text_in_tables_with_format(cell.tables, replacements)

def replace_text_in_doc_with_format(doc, replacements):
    replace_text_in_paragraphs_with_format(doc.paragraphs, replacements)
    replace_text_in_tables_with_format(doc.tables, replacements)
    for section in doc.sections:
        replace_text_in_paragraphs_with_format(section.header.paragraphs, replacements)
        replace_text_in_tables_with_format(section.header.tables, replacements)
        replace_text_in_paragraphs_with_format(section.footer.paragraphs, replacements)
        replace_text_in_tables_with_format(section.footer.tables, replacements)

def normalizar_texto(texto):
    """Normaliza texto para comparación: minúsculas, sin acentos, sin espacios extra"""
    if not texto:
        return ""
    # Remover acentos
    texto = ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )
    return texto.lower().strip()

# ---------------------------
# NUEVA SECCIÓN: VALIDACIÓN DE TRABAJOS EXISTENTES (OPTIMIZADO)
# ---------------------------

def listar_trabajos_existentes():
    """
    Lista todas las carpetas de trabajos existentes en la carpeta base.
    Retorna una lista de tuplas (nombre_completo, numero_trabajo)
    """
    try:
        user_home = os.path.expanduser("~")
        base_folder_trabajos = os.path.join(user_home, "OneDrive", "Trabajos Para hacer")

        if not os.path.exists(base_folder_trabajos):
            return []

        trabajos = []
        patron = re.compile(r'^(\d{2})\.\s+(.+)$')

        for item in os.listdir(base_folder_trabajos):
            ruta_item = os.path.join(base_folder_trabajos, item)
            if os.path.isdir(ruta_item):
                match = patron.match(item)
                if match:
                    trabajos.append((item, int(match.group(1))))

        # Ordenar por número de trabajo (descendente - más recientes primero)
        trabajos.sort(key=lambda x: x[1], reverse=True)
        return [t[0] for t in trabajos]

    except Exception as e:
        print(f"Error listando trabajos: {e}")
        return []

def leer_datos_memoria_tecnica(ruta_trabajo):
    """
    Lee los datos del archivo Memoria Técnica.docx dentro del trabajo seleccionado.
    Retorna un diccionario con los datos encontrados usando la lógica robusta optimizada.
    """
    try:
        carpeta_notas = os.path.join(ruta_trabajo, "01. Notas Iniciales")

        if not os.path.exists(carpeta_notas):
            return None

        # Buscar archivo que termine en "Memoria Tecnica.docx"
        archivo_memoria = None
        for file in os.listdir(carpeta_notas):
            if file.endswith("Memoria Tecnica.docx"):
                archivo_memoria = os.path.join(carpeta_notas, file)
                break

        if not archivo_memoria or not os.path.exists(archivo_memoria):
            return None

        # Leer documento
        doc = Document(archivo_memoria)
        texto_completo = "\n".join([para.text for para in doc.paragraphs])

        # Extraer datos clave con Regex robusto
        datos = {}
        flags = re.IGNORECASE | re.DOTALL

        # Tipo de trabajo: Entre "Plano de:" y "Padrón:"
        match_tipo = re.search(r'Plano de:\s*(.+?)\s*Padr[óo]n:', texto_completo, flags)
        if match_tipo:
            datos['tipo_trabajo'] = match_tipo.group(1).strip()

        # Padrón: Entre "Padrón:" y "Posesión de:" / "Titular:"
        match_padron = re.search(r'Padr[óo]n[:\s]+(?:N°?)?\s*([\d.]+)\s*(?:Posesi[óo]n de|Titular(?:es)?):', texto_completo, flags)
        if not match_padron:
             match_padron = re.search(r'Padr[óo]n[:\s]+(?:N°?)?\s*([\d.]+)', texto_completo, flags)
        if match_padron:
            datos['padron'] = match_padron.group(1).strip()

        # Titular / Poseedor: Entre etiqueta y "Ubicación del Inmueble:"
        match_titular = re.search(r'(?:Posesi[óo]n de|Titular(?:es)?):\s*(.+?)\s*Ubicaci[óo]n del Inmueble:', texto_completo, flags)
        if match_titular:
            datos['titular'] = match_titular.group(1).strip()

        # Ubicación: Desde "Ubicación del Inmueble:" hasta el final del match o párrafo
        # Se usa non-greedy (.+?) y se detiene en doble salto de línea (fin del bloque de encabezado) o fin de texto
        match_ubicacion = re.search(r'Ubicaci[óo]n del Inmueble:\s*(.+?)(?:\n\s*\n|\Z)', texto_completo, flags)
        if match_ubicacion:
            datos['ubicacion'] = match_ubicacion.group(1).strip()

        return datos

    except Exception as e:
        print(f"Error leyendo Memoria Técnica: {e}")
        return None

def validar_archivos_trabajo(ruta_trabajo, tipo_trabajo=""):
    """
    Valida la existencia de archivos requeridos en el trabajo.
    Retorna un diccionario con el estado de cada ítem.
    Optimizado para identificar archivos por palabras clave específicas.
    """
    validacion = {
        'dwg': {'encontrado': False, 'cantidad': 0},
        'plano_pdf': {'encontrado': False, 'cantidad': 0},
        'plano_final_obra': {'encontrado': False, 'cantidad': 0, 'visible': False},
        'plano_municipalidad': {'encontrado': False, 'cantidad': 0},
        'apm': {'encontrado': False, 'cantidad': 0},
        'memoria_tecnica': {'encontrado': False, 'cantidad': 0},
        'cuil_cuit': {'encontrado': False, 'cantidad': 0},
        'ddjj_fiscal': {'encontrado': False, 'cantidad': 0},
        'ddjj_valuatoria': {'encontrado': False, 'cantidad': 0},
        'informe_registro': {'encontrado': False, 'cantidad': 0},
        'fotos': {'encontrado': False, 'cantidad': 0},
        'cartas_documento': {'encontrado': False, 'cantidad': 0, 'visible': False},
        'declaratoria_herederos': {'encontrado': False, 'cantidad': 0, 'visible': False},
        'libre_deuda': {'encontrado': False, 'cantidad': 0}
    }

    try:
        tipo_normalizado = normalizar_texto(tipo_trabajo)

        # Determinar visibilidad de ítems condicionales
        validacion['plano_final_obra']['visible'] = 'propiedad horizontal' in tipo_normalizado
        validacion['cartas_documento']['visible'] = 'prescripcion' in tipo_normalizado
        validacion['declaratoria_herederos']['visible'] = 'hijuela' in tipo_normalizado

        # Carpeta principal de validación
        carpeta_catastro = os.path.join(ruta_trabajo, "03. Presentacion", "02. Catastro")
        carpeta_firmados = os.path.join(carpeta_catastro, "01. Firmados")
        carpeta_fotos = os.path.join(ruta_trabajo, "02. Relevamiento", "01. Fotos")
        carpeta_antecedentes = os.path.join(ruta_trabajo, "02. Relevamiento", "03. Antecedentes")

        # Validar en carpeta Catastro
        if os.path.exists(carpeta_catastro):
            for file in os.listdir(carpeta_catastro):
                file_lower = normalizar_texto(file)

                # APM
                if 'apm' in file_lower:
                    validacion['apm']['encontrado'] = True
                    validacion['apm']['cantidad'] += 1

                # Carta Documento
                if 'carta doc' in file_lower or 'carta documento' in file_lower:
                    validacion['cartas_documento']['encontrado'] = True
                    validacion['cartas_documento']['cantidad'] += 1

                # CUIL/CUIT
                if 'cuil' in file_lower or 'cuit' in file_lower:
                    validacion['cuil_cuit']['encontrado'] = True
                    validacion['cuil_cuit']['cantidad'] += 1

                # DDJJ Fiscal
                if 'ddjj' in file_lower and ('fiscal' in file_lower or file_lower.endswith('.pdf')):
                    # Evitar contar E1/E2 como fiscal
                    if not ('e1' in file_lower or 'e2' in file_lower):
                        validacion['ddjj_fiscal']['encontrado'] = True
                        validacion['ddjj_fiscal']['cantidad'] += 1

                # DDJJ Valuatoria
                if 'e1' in file_lower or 'e2' in file_lower:
                    validacion['ddjj_valuatoria']['encontrado'] = True
                    validacion['ddjj_valuatoria']['cantidad'] += 1
                    continue

                # Memoria Técnica
                if 'memoria tecnica' in file_lower or 'informe tecnico' in file_lower:
                    validacion['memoria_tecnica']['encontrado'] = True
                    validacion['memoria_tecnica']['cantidad'] += 1

                # Plano Municipalidad
                if 'municipalidad' in file_lower:
                    validacion['plano_municipalidad']['encontrado'] = True
                    validacion['plano_municipalidad']['cantidad'] += 1

                # Declaratoria Herederos
                if 'herederos' in file_lower:
                    validacion['declaratoria_herederos']['encontrado'] = True
                    validacion['declaratoria_herederos']['cantidad'] += 1

                # Final de Obra
                if 'final de obra' in file_lower or 'final obra' in file_lower:
                    validacion['plano_final_obra']['encontrado'] = True
                    validacion['plano_final_obra']['cantidad'] += 1

                # Libre Deuda
                if 'libre deuda' in file_lower:
                    validacion['libre_deuda']['encontrado'] = True
                    validacion['libre_deuda']['cantidad'] += 1

                # Plano PDF (Debe contener 'plano')
                if 'plano' in file_lower and file.endswith('.pdf'):
                    validacion['plano_pdf']['encontrado'] = True
                    validacion['plano_pdf']['cantidad'] += 1

        # Validar en carpeta Firmados
        if os.path.exists(carpeta_firmados):
            for file in os.listdir(carpeta_firmados):
                file_lower = normalizar_texto(file)

                # DWG con "Escala Real"
                if file.endswith('.dwg') and 'escala real' in file_lower:
                    validacion['dwg']['encontrado'] = True
                    validacion['dwg']['cantidad'] += 1

        # Validar Fotos
        if os.path.exists(carpeta_fotos):
            archivos_fotos = [f for f in os.listdir(carpeta_fotos)
                            if os.path.isfile(os.path.join(carpeta_fotos, f))]
            if archivos_fotos:
                validacion['fotos']['encontrado'] = True
                validacion['fotos']['cantidad'] = len(archivos_fotos)

        # Validar Informe Registro
        if os.path.exists(carpeta_antecedentes):
            for file in os.listdir(carpeta_antecedentes):
                file_lower = normalizar_texto(file)
                if 'registro inmobiliario' in file_lower and file.endswith('.pdf'):
                    validacion['informe_registro']['encontrado'] = True
                    validacion['informe_registro']['cantidad'] += 1

        return validacion

    except Exception as e:
        print(f"Error validando archivos: {e}")
        return validacion

# ---------------------------
# Función principal de creación de estructura (Sin Cambios)
# ---------------------------
def crear_estructura(datos, progress_callback=None):
    try:
        user_home = os.path.expanduser("~")
        base_folder_trabajos = os.path.join(user_home, "OneDrive", "Trabajos Para hacer")

        if not os.path.exists(base_folder_trabajos):
            os.makedirs(base_folder_trabajos)

        if progress_callback:
            progress_callback(10, "Iniciando proceso...")

        # Buscar carpetas existentes
        folder_numbers = []
        patron = re.compile(r'^(\d{2})\.\s')
        for item in os.listdir(base_folder_trabajos):
            ruta_item = os.path.join(base_folder_trabajos, item)
            if os.path.isdir(ruta_item):
                match = patron.match(item)
                if match:
                    folder_numbers.append(int(match.group(1)))

        siguiente_numero = max(folder_numbers) + 1 if folder_numbers else 1
        numero_str = f"{siguiente_numero:02d}"

        # Extraer datos
        padron_with_dot = datos['padron']
        localidad = datos['localidad']
        trabajo_input = f"{padron_with_dot} - {localidad}"

        Titular_Mayus = datos['titular'].upper()
        Titular_Nombre_Propio = datos['titular'].title()
        DNI = datos['dni']
        UBICACION = datos['ubicacion']
        DEPTO = datos['depto']
        link = datos['link']

        padron_without_dot = padron_with_dot.replace(".", "")

        nombre_trabajo = f"{numero_str}. {trabajo_input}"
        ruta_trabajo = os.path.join(base_folder_trabajos, nombre_trabajo)

        # Crear carpeta del trabajo
        os.mkdir(ruta_trabajo)

        if progress_callback:
            progress_callback(20, "Creando estructura de carpetas...")

        # Crear subcarpetas principales
        carpeta_notas = os.path.join(ruta_trabajo, "01. Notas Iniciales")
        carpeta_pdf = os.path.join(carpeta_notas, "01. PDF")
        carpeta_relevamiento = os.path.join(ruta_trabajo, "02. Relevamiento")
        carpeta_presentacion = os.path.join(ruta_trabajo, "03. Presentacion")
        os.mkdir(carpeta_notas)
        os.mkdir(carpeta_pdf)
        os.mkdir(carpeta_relevamiento)
        os.mkdir(carpeta_presentacion)

        if progress_callback:
            progress_callback(30, "Organizando subcarpetas...")

        # Subcarpetas en "02. Relevamiento"
        carpeta_fotos = os.path.join(carpeta_relevamiento, "01. Fotos")
        carpeta_crudos = os.path.join(carpeta_relevamiento, "02. Crudos")
        carpeta_antecedentes = os.path.join(carpeta_relevamiento, "03. Antecedentes")
        carpeta_procesamiento = os.path.join(carpeta_relevamiento, "04. Procesamiento")
        os.mkdir(carpeta_fotos)
        os.mkdir(carpeta_crudos)
        os.mkdir(carpeta_antecedentes)
        os.mkdir(carpeta_procesamiento)

        # Subcarpetas en "03. Presentacion"
        carpeta_municipalidad = os.path.join(carpeta_presentacion, "01. Municipalidad")
        carpeta_catastro = os.path.join(carpeta_presentacion, "02. Catastro")
        carpeta_firmados = os.path.join(carpeta_catastro, "01. Firmados")
        os.mkdir(carpeta_municipalidad)
        os.mkdir(carpeta_catastro)
        os.mkdir(carpeta_firmados)

        if progress_callback:
            progress_callback(40, "Copiando archivo DWG...")

        # Copiar y renombrar archivo DWG
        dwg_source = os.path.join(user_home, "OneDrive", "Autocad", "matias_agrimensura3_dwg_2010.dwg")
        if os.path.exists(dwg_source):
            dwg_dest_filename = f"NietoR_{padron_without_dot}.dwg"
            dwg_dest = os.path.join(carpeta_procesamiento, dwg_dest_filename)
            shutil.copy(dwg_source, dwg_dest)
        else:
            print(f"Advertencia: No se encontró el archivo DWG en {dwg_source}")

        if progress_callback:
            progress_callback(50, "Generando código QR...")

        # Generar QR
        qr_img = qrcode.make(link)
        qr_filename = f"QR - {trabajo_input}.jpg"
        qr_img_path = os.path.join(carpeta_presentacion, qr_filename)
        qr_img.save(qr_img_path)

        # Crear archivo TXT con el link
        txt_filename = f"Link QR - {trabajo_input}.txt"
        txt_path = os.path.join(carpeta_presentacion, txt_filename)
        with open(txt_path, 'w', encoding='utf-8') as archivo:
            archivo.write(link)

        if progress_callback:
            progress_callback(60, "Procesando documentos Word...")

        # Procesar modelos Word
        repo_modelos = os.path.join(user_home, "OneDrive", "Agrimensura", "Modelos Notas Agrimensura PY")

        modelos = [
            ("Modelo Nota Municipalidad.docx", f"NietoR_{{padron}} - Nota Municipalidad.docx"),
            ("Modelo APM.docx", f"NietoR_{{padron}} - APM.docx"),
            ("Modelo Memoria Tecnica.docx", f"NietoR_{{padron}} - Memoria Tecnica.docx"),
            ("Modelo Carta Documento.docx", f"NietoR_{{padron}} - Cartas Documentos.docx")
        ]

        replacements = {
            "<<Numero de Padron>>": padron_with_dot,
            "<<Localidad>>": localidad.title(),
            "<<Localidad_M>>": localidad.upper(),
            "<<Titular Mayúscula>>": Titular_Mayus,
            "<<DNI>>": DNI,
            "<<Fecha número>>": dia_hoy,
            "<<Mes>>": mes,
            "<<Año>>": año,
            "<<Titular Nombre Propio>>": Titular_Nombre_Propio,
            "<<Ubicacion>>": UBICACION.title(),
            "<<Ubicacion_M>>": UBICACION.upper(),
            "<<Departamento>>": DEPTO,
            "<<Tipo de Trabajo>>": datos.get('tipo_trabajo', 'Mensura')
        }

        progress_step = 35 / len(modelos)
        for i, (modelo_filename, dest_template) in enumerate(modelos):
            source_file = os.path.join(repo_modelos, modelo_filename)
            dest_filename = dest_template.replace("{padron}", padron_without_dot)
            dest_file = os.path.join(carpeta_notas, dest_filename)

            shutil.copy(source_file, dest_file)

            doc = Document(dest_file)
            replace_text_in_doc_with_format(doc, replacements)
            doc.save(dest_file)

            if progress_callback:
                progress_callback(60 + int((i + 1) * progress_step), f"Procesando documento {i+1}/{len(modelos)}...")

        if progress_callback:
            progress_callback(100, "¡Completado!")

        return ruta_trabajo

    except Exception as e:
        raise e

# ---------------------------
# Interfaz Gráfica (Splash Screen)
# ---------------------------
class SplashScreen:
    def __init__(self, root, duracion=5000):
        self.root = root
        self.duracion = duracion

        # Configurar ventana splash
        self.splash = tk.Toplevel()
        self.splash.title("RMNG Topografía Legal")

        # Obtener dimensiones de la pantalla
        screen_width = self.splash.winfo_screenwidth()
        screen_height = self.splash.winfo_screenheight()

        # Tamaño de la ventana splash
        splash_width = 700
        splash_height = 930

        # Calcular posición central
        x = (screen_width - splash_width) // 2
        y = (screen_height - splash_height) // 2

        self.splash.geometry(f"{splash_width}x{splash_height}+{x}+{y}")
        self.splash.overrideredirect(True)  # Sin bordes
        self.splash.configure(bg='#0b1a33')

        # Frame principal
        main_frame = tk.Frame(self.splash, bg='#0b1a33')
        main_frame.pack(expand=True, fill='both', padx=40, pady=40)

        # Cargar y mostrar logo (reutilizando lógica del script original)
        logo_cargado = False
        try:
            rutas_logo = [
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo.png",
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo con eslogan.png",
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo sin eslogan.png"
            ]

            for logo_path in rutas_logo:
                if os.path.exists(logo_path):
                    logo_image = Image.open(logo_path)
                    logo_image = logo_image.convert("RGBA")
                    pixels = logo_image.load()
                    width, height = logo_image.size
                    color_original = (11, 26, 51)
                    color_nuevo = (255, 255, 255)
                    for y in range(height):
                        for x in range(width):
                            r, g, b, a = pixels[x, y]
                            if a > 0:
                                if (abs(r - color_original[0]) <= 30 and
                                    abs(g - color_original[1]) <= 30 and
                                    abs(b - color_original[2]) <= 30):
                                    pixels[x, y] = (*color_nuevo, a)
                    logo_image.thumbnail((450, 450), Image.Resampling.LANCZOS)
                    logo_photo = ImageTk.PhotoImage(logo_image)
                    logo_label = tk.Label(main_frame, image=logo_photo, bg='#0b1a33')
                    logo_label.image = logo_photo
                    logo_label.pack(pady=(20, 30))
                    logo_cargado = True
                    break

            if not logo_cargado:
                canvas_logo = tk.Canvas(main_frame, width=200, height=200, bg='#0b1a33', highlightthickness=0)
                canvas_logo.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
                canvas_logo.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
                canvas_logo.pack(pady=(20, 30))

        except Exception:
            canvas_logo = tk.Canvas(main_frame, width=200, height=200, bg='#0b1a33', highlightthickness=0)
            canvas_logo.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
            canvas_logo.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
            canvas_logo.pack(pady=(20, 30))

        tk.Label(main_frame, text="RMNG TOPOGRAFÍA LEGAL", font=('Montserrat', 32, 'bold'), bg='#0b1a33', fg='#e8eef5').pack(pady=(0, 15))
        tk.Label(main_frame, text="Medimos con precisión, proyectamos con confianza", font=('Montserrat', 13), bg='#0b1a33', fg='#e8eef5').pack(pady=(0, 30))

        tk.Frame(main_frame, height=2, bg='#2d5f8d', bd=0).pack(fill='x', pady=(10, 20))

        progress_frame = tk.Frame(main_frame, bg='#0b1a33')
        progress_frame.pack(fill='x', pady=(0, 10))

        self.progress_bar = ttk.Progressbar(progress_frame, length=400, mode='indeterminate', style='Splash.Horizontal.TProgressbar')
        self.progress_bar.pack()

        style = ttk.Style()
        style.configure('Splash.Horizontal.TProgressbar', background='#4a9eff', troughcolor='#1e3a5f', borderwidth=0, thickness=3)

        tk.Label(main_frame, text="Iniciando sistema...", font=('Segoe UI', 11, 'italic'), bg='#0b1a33', fg='#9db4cc').pack(pady=(10, 0))

        self.progress_bar.start(10)
        self.splash.update_idletasks()
        self.splash.after(self.duracion, self.cerrar_splash)

    def cerrar_splash(self):
        self.progress_bar.stop()
        self.splash.destroy()
        self.root.deiconify()

# ---------------------------
# Aplicación Principal y Vistas
# ---------------------------
class MainApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("RMNG Topografía Legal")
        self.withdraw() # Ocultar inicialmente

        # Configurar ventana principal
        self.update_idletasks()
        ancho_ventana = 650
        alto_ventana = 915
        ancho_pantalla = self.winfo_screenwidth()
        alto_pantalla = self.winfo_screenheight()
        x = (ancho_pantalla - ancho_ventana) // 2
        y = (alto_pantalla - alto_ventana) // 2
        self.geometry(f"{ancho_ventana}x{alto_ventana}+{x}+{y}")
        self.minsize(700, 700)

        # Colores
        self.color_primary = "#0b1a33"
        self.color_secondary = "#1e3a5f"
        self.color_accent = "#4a9eff"
        self.color_success = "#28a745"
        self.color_bg = "#f8f9fa"
        self.color_card = "#ffffff"
        self.color_text = "#2c3e50"
        self.color_text_light = "#6c757d"

        self.configure(bg=self.color_bg)
        self.configurar_estilos()

        # Contenedor de Vistas
        self.container = tk.Frame(self)
        self.container.pack(fill="both", expand=True)
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)

        self.frames = {}
        for F in (MenuPrincipal, CrearEstructuraView, ValidarTrabajosView):
            page_name = F.__name__
            frame = F(parent=self.container, controller=self)
            self.frames[page_name] = frame
            frame.grid(row=0, column=0, sticky="nsew")

        # Iniciar Splash
        SplashScreen(self, duracion=3000)

        self.show_frame("MenuPrincipal")

    def show_frame(self, page_name):
        frame = self.frames[page_name]
        if hasattr(frame, 'on_show'):
            frame.on_show()
        frame.tkraise()

    def configurar_estilos(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('Main.TFrame', background=self.color_bg)
        style.configure('Card.TFrame', background=self.color_card, relief='flat')
        style.configure('Title.TLabel', background=self.color_bg, foreground=self.color_primary, font=('Segoe UI', 24, 'bold'))
        style.configure('Subtitle.TLabel', background=self.color_bg, foreground=self.color_text_light, font=('Segoe UI', 11))
        style.configure('SectionTitle.TLabel', background=self.color_card, foreground=self.color_primary, font=('Segoe UI', 12, 'bold'))
        style.configure('FieldLabel.TLabel', background=self.color_card, foreground=self.color_text, font=('Segoe UI', 10))
        style.configure('Status.TLabel', background=self.color_bg, foreground=self.color_text_light, font=('Segoe UI', 9, 'italic'))
        style.configure('Custom.TEntry', fieldbackground='white', background='white', borderwidth=1, relief='solid')
        style.configure('Primary.TButton', background=self.color_success, foreground='white', font=('Segoe UI', 12, 'bold'), borderwidth=0, padding=(20, 12))
        style.map('Primary.TButton', background=[('active', '#218838'), ('disabled', '#6c757d')])
        style.configure('Menu.TButton', background=self.color_secondary, foreground='white', font=('Segoe UI', 14, 'bold'), borderwidth=0, padding=(20, 20))
        style.map('Menu.TButton', background=[('active', '#162d49')])

class MenuPrincipal(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=controller.color_bg)
        self.controller = controller

        main_container = ttk.Frame(self, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # Header
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(40, 40))

        title = ttk.Label(header_frame, text="RMNG Topografía Legal", style='Title.TLabel')
        title.pack()
        subtitle = ttk.Label(header_frame, text="Seleccione una opción para comenzar", style='Subtitle.TLabel')
        subtitle.pack(pady=(8, 0))

        # Botones
        btn_frame = ttk.Frame(main_container, style='Main.TFrame')
        btn_frame.pack(expand=True)

        btn_crear = ttk.Button(btn_frame, text="✨ CREAR ESTRUCTURA", style='Menu.TButton',
                               command=lambda: controller.show_frame("CrearEstructuraView"))
        btn_crear.pack(fill=tk.X, pady=15, ipady=10)

        btn_validar = ttk.Button(btn_frame, text="🔍 VALIDAR TRABAJOS", style='Menu.TButton',
                                 command=lambda: controller.show_frame("ValidarTrabajosView"))
        btn_validar.pack(fill=tk.X, pady=15, ipady=10)

class CrearEstructuraView(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=controller.color_bg)
        self.controller = controller
        self.proceso_activo = False

        # Canvas y Scroll
        canvas = tk.Canvas(self, bg=controller.color_bg, highlightthickness=0)
        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        # Contenido
        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # Header
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(0, 20))

        # Boton Volver
        btn_volver = ttk.Button(header_frame, text="⬅ Volver", command=lambda: controller.show_frame("MenuPrincipal"))
        btn_volver.pack(anchor=tk.W, pady=(0, 10))

        title = ttk.Label(header_frame, text="📁 Generador de Estructura", style='Title.TLabel')
        title.pack()

        # Formulario
        self.crear_formulario(main_container)

        canvas.pack(side="left", fill="both", expand=True)

    def crear_formulario(self, parent):
        # Datos Titular
        card1 = self.crear_card(parent, "👤 Datos del Titular")
        self.entry_titular = self.crear_campo(card1, "Nombre Completo:", "Ej: Juan Pérez")
        self.entry_dni = self.crear_campo(card1, "D.N.I.:", "Ej: 38.520.032")

        # Datos Parcela
        card2 = self.crear_card(parent, "📍 Datos de la Parcela")
        tipos = ["Mensura", "Mensura para inscripción de Hijuela", "Mensura para Juicio de Prescripción Adquisitiva",
                 "Mensura y División", "Mensura y Unificación", "Mensura, Unificación y División",
                 "Mensura para afectación al régimen de Propiedad Horizontal", "Informe de Verificación", "División en base a Plano"]
        self.combo_tipo = self.crear_combo(card2, "Tipo de Trabajo:", tipos)
        self.entry_padron = self.crear_campo(card2, "N° de Padrón:", "Ej: 179.504")
        self.entry_direccion = self.crear_campo(card2, "Dirección:", "Ej: Avda. 20 de Junio N° 30")
        self.entry_localidad = self.crear_campo(card2, "Localidad:", "Ej: Concepción")
        self.entry_depto = self.crear_campo(card2, "Departamento:", "Ej: Rio Chico")
        self.entry_link = self.crear_campo_link(card2)

        # Progreso
        self.status_label = ttk.Label(parent, text="", style='Status.TLabel')
        self.status_label.pack(anchor=tk.W, pady=(20, 0))
        self.progress = ttk.Progressbar(parent, length=600, mode='determinate', style='Splash.Horizontal.TProgressbar')
        self.progress.pack(fill=tk.X, pady=(8, 0))

        # Boton Crear
        self.btn_crear = ttk.Button(parent, text="✨ CREAR ESTRUCTURA", style='Primary.TButton', command=self.crear_estructura_thread)
        self.btn_crear.pack(pady=20)

    def crear_card(self, parent, titulo):
        shadow_frame = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow_frame.pack(fill=tk.X, pady=(0, 18))
        card = tk.Frame(shadow_frame, bg=self.controller.color_card, bd=0)
        card.pack(fill=tk.BOTH, padx=2, pady=2)
        card_inner = ttk.Frame(card, style='Card.TFrame', padding="20")
        card_inner.pack(fill=tk.BOTH, expand=True)
        ttk.Label(card_inner, text=titulo, style='SectionTitle.TLabel').pack(anchor=tk.W, pady=(0, 15))
        return card_inner

    def crear_campo(self, parent, label_text, placeholder):
        f = ttk.Frame(parent, style='Card.TFrame'); f.pack(fill=tk.X, pady=8)
        ttk.Label(f, text=label_text, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0,15))
        e = ttk.Entry(f, font=('Segoe UI', 10), width=50)
        e.pack(side=tk.LEFT, fill=tk.X, expand=True)
        e.placeholder = placeholder
        e.insert(0, placeholder); e.config(foreground='#999999')
        e.bind('<FocusIn>', lambda evt: self.on_focus_in(evt, placeholder))
        e.bind('<FocusOut>', lambda evt: self.on_focus_out(evt, placeholder))
        return e

    def crear_combo(self, parent, label_text, values):
        f = ttk.Frame(parent, style='Card.TFrame'); f.pack(fill=tk.X, pady=8)
        ttk.Label(f, text=label_text, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0,15))
        c = ttk.Combobox(f, values=values, state='readonly', width=48, font=('Segoe UI', 10))
        c.pack(side=tk.LEFT, fill=tk.X, expand=True); c.current(0)
        return c

    def crear_campo_link(self, parent):
        f = ttk.Frame(parent, style='Card.TFrame'); f.pack(fill=tk.X, pady=8)
        ttk.Label(f, text="Link para QR:", style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0,15))
        e = ttk.Entry(f, font=('Segoe UI', 10), width=50)
        e.pack(side=tk.LEFT, fill=tk.X, expand=True)
        placeholder = "Ej: https://maps.app.goo.gl/..."
        e.placeholder = placeholder
        e.insert(0, placeholder); e.config(foreground='#999999')
        e.bind('<FocusIn>', lambda evt: self.on_focus_in(evt, placeholder))
        e.bind('<FocusOut>', lambda evt: self.on_focus_out(evt, placeholder))

        btn = tk.Frame(f, bg=self.controller.color_accent, cursor='hand2')
        btn.pack(side=tk.LEFT, padx=(8, 0))
        lbl = tk.Label(btn, text="🌐 Maps", font=('Segoe UI', 9, 'bold'), fg='white', bg=self.controller.color_accent, padx=10, pady=5)
        lbl.pack()
        btn.bind('<Button-1>', self.abrir_maps); lbl.bind('<Button-1>', self.abrir_maps)
        return e

    def on_focus_in(self, event, placeholder):
        if event.widget.get() == placeholder: event.widget.delete(0, tk.END); event.widget.config(foreground='#000000')
    def on_focus_out(self, event, placeholder):
        if not event.widget.get(): event.widget.insert(0, placeholder); event.widget.config(foreground='#999999')

    def abrir_maps(self, event=None):
        dir_val = self.entry_direccion.get().strip(); loc_val = self.entry_localidad.get().strip()
        if dir_val == self.entry_direccion.placeholder: dir_val = ""
        if loc_val == self.entry_localidad.placeholder: loc_val = ""

        if not dir_val or not loc_val: messagebox.showwarning("Datos incompletos", "Ingrese Dirección y Localidad"); return
        url = f"https://www.google.com/maps/search/?api=1&query={urllib.parse.quote(f'{dir_val}, {loc_val}, Tucuman, Argentina')}"
        webbrowser.open(url)
        if messagebox.askyesno("Maps", "¿Copiar link generado?"):
            self.entry_link.delete(0, tk.END); self.entry_link.insert(0, url); self.entry_link.config(foreground='#000000')

    def crear_estructura_thread(self):
        try:
            datos = {
                'tipo_trabajo': self.combo_tipo.get(),
                'titular': self.get_val(self.entry_titular), 'dni': self.get_val(self.entry_dni),
                'padron': self.get_val(self.entry_padron), 'ubicacion': self.get_val(self.entry_direccion),
                'localidad': self.get_val(self.entry_localidad), 'depto': self.get_val(self.entry_depto),
                'link': self.get_val(self.entry_link)
            }
            for k, v in datos.items():
                if not v: raise ValueError(f"Campo {k} vacío")

            self.btn_crear.config(state='disabled')
            self.progress['value'] = 0

            def run():
                try:
                    ruta = crear_estructura(datos, lambda v, m: self.update_prog(v, m))
                    self.after(0, lambda: self.finish_success(ruta))
                except Exception as e:
                    self.after(0, lambda: messagebox.showerror("Error", str(e)))
                finally:
                    self.after(0, lambda: self.btn_crear.config(state='normal'))
            threading.Thread(target=run, daemon=True).start()

        except ValueError as e: messagebox.showerror("Error", str(e))

    def get_val(self, entry):
        val = entry.get().strip()
        return val if val != entry.placeholder else ''

    def update_prog(self, val, msg):
        self.progress['value'] = val; self.status_label.config(text=msg)

    def finish_success(self, ruta):
        messagebox.showinfo("Éxito", f"Estructura creada en:\n{ruta}")
        self.progress['value'] = 0; self.status_label.config(text="")
        # Limpiar campos...

class ValidarTrabajosView(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=controller.color_bg)
        self.controller = controller

        canvas = tk.Canvas(self, bg=controller.color_bg, highlightthickness=0)
        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # Header
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(0, 20))

        btn_volver = ttk.Button(header_frame, text="⬅ Volver", command=lambda: controller.show_frame("MenuPrincipal"))
        btn_volver.pack(anchor=tk.W, pady=(0, 10))

        title = ttk.Label(header_frame, text="🔍 Validación de Trabajos", style='Title.TLabel')
        title.pack()

        # Selección
        card_sel = self.crear_card(main_container, "📂 Seleccionar Trabajo")
        f = ttk.Frame(card_sel, style='Card.TFrame'); f.pack(fill=tk.X, pady=8)
        ttk.Label(f, text="Trabajo:", style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0,15))
        self.combo_trabajo = ttk.Combobox(f, state='readonly', width=48, font=('Segoe UI', 10))
        self.combo_trabajo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.combo_trabajo.bind('<<ComboboxSelected>>', self.on_select)

        # Datos
        card_datos = self.crear_card(main_container, "📋 Datos del Trabajo")
        self.lbl_padron = self.crear_dato(card_datos, "N° de Padrón:")
        self.lbl_titular = self.crear_dato(card_datos, "Titular:")
        self.lbl_tipo = self.crear_dato(card_datos, "Tipo de Trabajo:")
        self.lbl_ubicacion = self.crear_dato(card_datos, "Ubicación:")

        # Checklist
        card_check = self.crear_card(main_container, "✅ Checklist Documentación")
        self.check_frame = ttk.Frame(card_check, style='Card.TFrame')
        self.check_frame.pack(fill=tk.BOTH, expand=True)

        canvas.pack(side="left", fill="both", expand=True)

    def on_show(self):
        trabajos = listar_trabajos_existentes()
        self.combo_trabajo['values'] = trabajos if trabajos else ["No hay trabajos"]
        if trabajos: self.combo_trabajo.current(0); self.on_select(None)

    def crear_card(self, parent, titulo):
        s = tk.Frame(parent, bg='#dee2e6', bd=0); s.pack(fill=tk.X, pady=(0, 18))
        c = tk.Frame(s, bg=self.controller.color_card, bd=0); c.pack(fill=tk.BOTH, padx=2, pady=2)
        ci = ttk.Frame(c, style='Card.TFrame', padding="20"); ci.pack(fill=tk.BOTH, expand=True)
        ttk.Label(ci, text=titulo, style='SectionTitle.TLabel').pack(anchor=tk.W, pady=(0, 15))
        return ci

    def crear_dato(self, parent, label):
        f = ttk.Frame(parent, style='Card.TFrame'); f.pack(fill=tk.X, pady=8)
        ttk.Label(f, text=label, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0,15))
        v = ttk.Label(f, text="", font=('Segoe UI', 10, 'bold'), background=self.controller.color_card, foreground=self.controller.color_primary)
        v.pack(side=tk.LEFT, fill=tk.X, expand=True)
        return v

    def on_select(self, event):
        seleccion = self.combo_trabajo.get()
        if not seleccion or seleccion == "No hay trabajos": return

        user_home = os.path.expanduser("~")
        ruta = os.path.join(user_home, "OneDrive", "Trabajos Para hacer", seleccion)
        datos = leer_datos_memoria_tecnica(ruta)

        if datos:
            self.lbl_padron.config(text=datos.get('padron', 'No encontrado'))
            self.lbl_titular.config(text=datos.get('titular', 'No encontrado'))
            self.lbl_tipo.config(text=datos.get('tipo_trabajo', 'No encontrado'))
            self.lbl_ubicacion.config(text=datos.get('ubicacion', 'No encontrado'))
            tipo = datos.get('tipo_trabajo', '')
        else:
            for l in [self.lbl_padron, self.lbl_titular, self.lbl_tipo, self.lbl_ubicacion]: l.config(text="No se pudo leer")
            tipo = ""

        validacion = validar_archivos_trabajo(ruta, tipo)
        for w in self.check_frame.winfo_children(): w.destroy()

        items = [
            ('dwg', 'Archivo DWG', True),
            ('plano_pdf', 'Plano en PDF', True),
            ('plano_final_obra', 'Plano de Final de Obra', validacion['plano_final_obra']['visible']),
            ('plano_municipalidad', 'Plano de la Municipalidad', True),
            ('apm', 'Autorización para Mensurar', True),
            ('memoria_tecnica', 'Memoria Técnica', True),
            ('cuil_cuit', 'Constancia de CUIL/CUIT', True),
            ('ddjj_fiscal', 'DDJJ Fiscal', True),
            ('ddjj_valuatoria', 'DDJJ Valuatoria', True),
            ('informe_registro', 'Informe del Registro Inmobiliario', True),
            ('fotos', 'Fotos', True),
            ('cartas_documento', 'Cartas Documentos', validacion['cartas_documento']['visible']),
            ('declaratoria_herederos', 'Declaratoria de Herederos', validacion['declaratoria_herederos']['visible']),
            ('libre_deuda', 'Libre Deuda', True)
        ]

        for k, txt, vis in items:
            if not vis: continue
            item = validacion[k]
            color = self.controller.color_success if item['encontrado'] else "#dc3545"
            icono = "✓" if item['encontrado'] else "✗"
            f = ttk.Frame(self.check_frame, style='Card.TFrame'); f.pack(fill=tk.X, pady=4)
            tk.Label(f, text=icono, font=('Segoe UI', 14, 'bold'), fg=color, bg='white', width=2).pack(side=tk.LEFT, padx=(0,10))
            full_txt = txt + (f" ({item['cantidad']})" if item['cantidad'] > 0 and k in ['cuil_cuit', 'ddjj_fiscal', 'ddjj_valuatoria', 'fotos'] else "")
            tk.Label(f, text=full_txt, font=('Segoe UI', 10), fg=self.controller.color_text if item['encontrado'] else color, bg='white').pack(side=tk.LEFT)

if __name__ == "__main__":
    app = MainApp()
    app.mainloop()
