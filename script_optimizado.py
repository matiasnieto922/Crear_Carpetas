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

# ---------------------------
# Constantes y Expresiones Regulares
# ---------------------------

# Regex para extracción de datos de Memoria Técnica
RE_PADRON = re.compile(r'Padr[óo]n[:\s]+(?:N°?\s*)?([\d.]+)', re.IGNORECASE)
RE_TITULAR = re.compile(r'(?:Titular|Poseedor|Titulares|Posesi[óo]n de)[:\s]+(.+?)(?:\n|DNI|D\.N\.I|Ubicaci|Padr|$)', re.IGNORECASE)
RE_UBICACION = re.compile(r'Ubicaci[óo]n(?: del Inmueble)?[:\s]+(.+?)(?:\n\n|\Z|Padr[óo]n|Plano de:|Posesi[óo]n de:|Titular:|Titulares:|Localidad:|Departamento:)', re.IGNORECASE | re.DOTALL)
RE_TIPO_TRABAJO = re.compile(r'(?:Tipo de Trabajo|Trabajo|Plano de)[:\s]+(.+?)(?:\n|Padr|$)', re.IGNORECASE)

# Regex para validación de archivos
RE_DWG = re.compile(r'.*escala\s*real.*\.dwg$', re.IGNORECASE)
RE_PDF_PLANO = re.compile(r'.*plano.*\.pdf$', re.IGNORECASE)
RE_FOTOS = re.compile(r'.*\.(jpe?g|png|bmp|bim)$', re.IGNORECASE)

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
# Funciones Utilitarias
# ---------------------------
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

# ---------------------------
# Lógica de Negocio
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
    Retorna un diccionario con los datos encontrados.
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

        # Extraer datos clave usando Regex compiladas
        datos = {}

        match_padron = RE_PADRON.search(texto_completo)
        if match_padron:
            datos['padron'] = match_padron.group(1).strip()

        match_titular = RE_TITULAR.search(texto_completo)
        if match_titular:
            datos['titular'] = match_titular.group(1).strip()

        match_ubicacion = RE_UBICACION.search(texto_completo)
        if match_ubicacion:
            # Limpiar saltos de línea extra en ubicación
            ubicacion_raw = match_ubicacion.group(1).strip()
            datos['ubicacion'] = " ".join(ubicacion_raw.split())

        match_tipo = RE_TIPO_TRABAJO.search(texto_completo)
        if match_tipo:
            datos['tipo_trabajo'] = match_tipo.group(1).strip()

        return datos

    except Exception as e:
        print(f"Error leyendo Memoria Técnica: {e}")
        return None

def validar_archivos_trabajo(ruta_trabajo, tipo_trabajo=""):
    """
    Valida la existencia de archivos requeridos en el trabajo.
    Retorna un diccionario con el estado de cada ítem.
    """
    validacion = {
        'dwg': {'encontrado': False, 'cantidad': 0},
        'plano_pdf': {'encontrado': False, 'cantidad': 0},
        'fotos': {'encontrado': False, 'cantidad': 0},
        'memoria_tecnica': {'encontrado': False, 'cantidad': 0},
    }

    try:
        # Carpetas
        carpeta_catastro = os.path.join(ruta_trabajo, "03. Presentacion", "02. Catastro")
        carpeta_firmados = os.path.join(carpeta_catastro, "01. Firmados")
        carpeta_fotos = os.path.join(ruta_trabajo, "02. Relevamiento", "01. Fotos")
        carpeta_notas = os.path.join(ruta_trabajo, "01. Notas Iniciales")

        # Validar DWG en Firmados
        if os.path.exists(carpeta_firmados):
            for file in os.listdir(carpeta_firmados):
                if RE_DWG.match(file):
                    validacion['dwg']['encontrado'] = True
                    validacion['dwg']['cantidad'] += 1

        # Validar PDF Plano (en Catastro o Firmados?)
        carpetas_pdf = [carpeta_catastro, carpeta_firmados]
        for carpeta in carpetas_pdf:
            if os.path.exists(carpeta):
                for file in os.listdir(carpeta):
                    if RE_PDF_PLANO.match(file):
                        validacion['plano_pdf']['encontrado'] = True
                        validacion['plano_pdf']['cantidad'] += 1

        # Validar Fotos
        if os.path.exists(carpeta_fotos):
            for file in os.listdir(carpeta_fotos):
                if RE_FOTOS.match(file):
                    validacion['fotos']['encontrado'] = True
                    validacion['fotos']['cantidad'] += 1

        # Validar Memoria Técnica (para referencia)
        if os.path.exists(carpeta_notas):
            for file in os.listdir(carpeta_notas):
                if "Memoria Tecnica" in file and file.endswith(".docx"):
                    validacion['memoria_tecnica']['encontrado'] = True
                    validacion['memoria_tecnica']['cantidad'] += 1

        return validacion

    except Exception as e:
        print(f"Error validando archivos: {e}")
        return validacion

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
# Clases de Interfaz Gráfica
# ---------------------------

class SplashScreen:
    def __init__(self, root, duracion=5000):
        self.root = root
        self.duracion = duracion

        self.splash = tk.Toplevel()
        self.splash.title("RMNG Topografía Legal")

        screen_width = self.splash.winfo_screenwidth()
        screen_height = self.splash.winfo_screenheight()

        splash_width = 700
        splash_height = 930

        x = (screen_width - splash_width) // 2
        y = (screen_height - splash_height) // 2

        self.splash.geometry(f"{splash_width}x{splash_height}+{x}+{y}")
        self.splash.overrideredirect(True)
        self.splash.configure(bg='#0b1a33')

        main_frame = tk.Frame(self.splash, bg='#0b1a33')
        main_frame.pack(expand=True, fill='both', padx=40, pady=40)

        # Logo Loading (Reutilizado)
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
                canvas_logo = tk.Canvas(main_frame, width=200, height=200,
                                       bg='#0b1a33', highlightthickness=0)
                canvas_logo.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
                canvas_logo.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
                canvas_logo.pack(pady=(20, 30))

        except Exception:
            canvas_logo = tk.Canvas(main_frame, width=200, height=200,
                                   bg='#0b1a33', highlightthickness=0)
            canvas_logo.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
            canvas_logo.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
            canvas_logo.pack(pady=(20, 30))

        empresa_text = "RMNG TOPOGRAFÍA LEGAL"
        eslogan_text = "Medimos con precisión, proyectamos con confianza"

        try:
            tk.Label(main_frame, text=empresa_text, font=('Montserrat', 32, 'bold'), bg='#0b1a33', fg='#e8eef5').pack(pady=(0, 15))
            tk.Label(main_frame, text=eslogan_text, font=('Montserrat', 13), bg='#0b1a33', fg='#e8eef5').pack(pady=(0, 30))
        except:
            tk.Label(main_frame, text=empresa_text, font=('Segoe UI', 28, 'bold'), bg='#0b1a33', fg='#ffffff').pack(pady=(0, 15))
            tk.Label(main_frame, text=eslogan_text, font=('Segoe UI', 12), bg='#0b1a33', fg='#e8eef5').pack(pady=(0, 30))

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

class MainApp:
    def __init__(self, root):
        self.root = root
        self.root.title("RMNG Topografía Legal")

        # Dimensiones y posición
        ancho_ventana = 650
        alto_ventana = 915
        ancho_pantalla = self.root.winfo_screenwidth()
        alto_pantalla = self.root.winfo_screenheight()
        x = (ancho_pantalla - ancho_ventana) // 2
        y = (alto_pantalla - alto_ventana) // 2
        self.root.geometry(f"{ancho_ventana}x{alto_ventana}+{x}+{y}")
        self.root.minsize(700, 700)

        # Colores
        self.color_primary = "#0b1a33"
        self.color_secondary = "#1e3a5f"
        self.color_accent = "#4a9eff"
        self.color_success = "#28a745"
        self.color_bg = "#f8f9fa"
        self.color_card = "#ffffff"
        self.color_text = "#2c3e50"
        self.color_text_light = "#6c757d"

        self.root.configure(bg=self.color_bg)
        self.configurar_estilos()

        # Contenedor de frames
        self.container = ttk.Frame(root, style='Main.TFrame')
        self.container.pack(fill="both", expand=True)

        self.frames = {}

        # Instanciar Frames
        for F in (MainMenu, CrearEstructuraFrame, ValidarTrabajosFrame):
            page_name = F.__name__
            frame = F(parent=self.container, controller=self)
            self.frames[page_name] = frame
            frame.grid(row=0, column=0, sticky="nsew")

        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)

        self.show_frame("MainMenu")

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
        style.configure('Secondary.TButton', background=self.color_secondary, foreground='white', font=('Segoe UI', 12, 'bold'), borderwidth=0, padding=(20, 12))
        style.map('Secondary.TButton', background=[('active', '#162d49')])

    def show_frame(self, page_name):
        frame = self.frames[page_name]
        frame.tkraise()

class MainMenu(ttk.Frame):
    def __init__(self, parent, controller):
        ttk.Frame.__init__(self, parent, style='Main.TFrame')
        self.controller = controller

        # Layout del menú principal
        content = ttk.Frame(self, style='Main.TFrame')
        content.pack(expand=True, fill='both', padx=40, pady=40)

        # Título
        ttk.Label(content, text="RMNG Topografía Legal", style='Title.TLabel').pack(pady=(50, 10))
        ttk.Label(content, text="Seleccione una opción", style='Subtitle.TLabel').pack(pady=(0, 50))

        # Botones
        btn_crear = ttk.Button(content, text="✨ CREAR ESTRUCTURA",
                               command=lambda: controller.show_frame("CrearEstructuraFrame"),
                               style='Primary.TButton', width=30)
        btn_crear.pack(pady=20)

        btn_validar = ttk.Button(content, text="🔍 VALIDAR TRABAJOS",
                                 command=lambda: controller.show_frame("ValidarTrabajosFrame"),
                                 style='Secondary.TButton', width=30)
        btn_validar.pack(pady=20)

class CrearEstructuraFrame(ttk.Frame):
    def __init__(self, parent, controller):
        ttk.Frame.__init__(self, parent, style='Main.TFrame')
        self.controller = controller

        # Canvas con scrollbar
        canvas = tk.Canvas(self, bg=controller.color_bg, highlightthickness=0)
        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')

        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # Header
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(0, 20))

        ttk.Label(header_frame, text="📁 Generador de Estructura", style='Title.TLabel').pack()
        ttk.Label(header_frame, text="Sistema de organización de trabajos", style='Subtitle.TLabel').pack(pady=(8, 0))
        ttk.Label(header_frame, text=f"📅 {dia_hoy} de {mes} de {año}", style='Status.TLabel').pack(pady=(10, 0))
        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=20)

        # Datos Titular
        card1 = self.crear_card(main_container, "👤 Datos del Titular")
        self.entry_titular = self.crear_campo(card1, "Nombre Completo:", "Ej: Juan Pérez")
        self.entry_dni = self.crear_campo(card1, "D.N.I.:", "Ej: 38.520.032")

        # Datos Parcela
        card2 = self.crear_card(main_container, "📍 Datos de la Parcela")
        tipos_trabajo = [
            "Mensura", "Mensura para inscripción de Hijuela", "Mensura para Juicio de Prescripción Adquisitiva",
            "Mensura y División", "Mensura y Unificación", "Mensura, Unificación y División",
            "Mensura para afectación al régimen de Propiedad Horizontal", "Informe de Verificación", "División en base a Plano"
        ]
        self.combo_tipo_trabajo = self.crear_campo_seleccion(card2, "Tipo de Trabajo:", tipos_trabajo)
        self.entry_padron = self.crear_campo(card2, "N° de Padrón:", "Ej: 179.504")
        self.entry_direccion = self.crear_campo(card2, "Dirección:", "Ej: Avda. 20 de Junio N° 30")
        self.entry_localidad = self.crear_campo(card2, "Localidad:", "Ej: Concepción")
        self.entry_depto = self.crear_campo(card2, "Departamento:", "Ej: Rio Chico")

        # Campo Link
        self.crear_campo_link(card2)

        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=25)

        # Progreso
        progress_container = ttk.Frame(main_container, style='Main.TFrame')
        progress_container.pack(fill=tk.X, pady=(0, 20))
        self.status_label = ttk.Label(progress_container, text="", style='Status.TLabel')
        self.status_label.pack(anchor=tk.W)
        self.progress = ttk.Progressbar(progress_container, length=600, mode='determinate', style='success.Horizontal.TProgressbar')
        self.progress.pack(fill=tk.X, pady=(8, 0))

        # Botones
        btn_container = ttk.Frame(main_container, style='Main.TFrame')
        btn_container.pack(pady=15)

        self.btn_crear = ttk.Button(btn_container, text="✨ CREAR ESTRUCTURA", command=self.crear_estructura_thread, style='Primary.TButton', width=30)
        self.btn_crear.pack()

        ttk.Button(btn_container, text="🔙 VOLVER AL MENÚ", command=lambda: controller.show_frame("MainMenu"), style='Secondary.TButton', width=30).pack(pady=(10, 0))

        canvas.pack(side="left", fill="both", expand=True)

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
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)
        ttk.Label(field_container, text=label_text, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))
        entry = ttk.Entry(field_container, font=('Segoe UI', 10), width=50)
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        entry.insert(0, placeholder)
        entry.config(foreground='#999999')
        entry.bind('<FocusIn>', lambda e: self.on_focus_in(e, placeholder))
        entry.bind('<FocusOut>', lambda e: self.on_focus_out(e, placeholder))
        entry.placeholder = placeholder
        return entry

    def crear_campo_seleccion(self, parent, label_text, opciones):
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)
        ttk.Label(field_container, text=label_text, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))
        combo = ttk.Combobox(field_container, font=('Segoe UI', 10), width=48, state='readonly', values=opciones)
        combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        combo.current(0)
        return combo

    def crear_campo_link(self, parent):
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)
        ttk.Label(field_container, text="Link para QR:", style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))

        self.entry_link = ttk.Entry(field_container, font=('Segoe UI', 10), width=50)
        self.entry_link.pack(side=tk.LEFT, fill=tk.X, expand=True)
        placeholder = "Ej: https://maps.app.goo.gl/..."
        self.entry_link.insert(0, placeholder)
        self.entry_link.config(foreground='#999999')
        self.entry_link.bind('<FocusIn>', lambda e: self.on_focus_in(e, placeholder))
        self.entry_link.bind('<FocusOut>', lambda e: self.on_focus_out(e, placeholder))
        self.entry_link.placeholder = placeholder

        maps_button = tk.Frame(field_container, bg=self.controller.color_accent, cursor='hand2')
        maps_button.pack(side=tk.LEFT, padx=(8, 0))
        maps_inner = tk.Frame(maps_button, bg='#0b1a33')
        maps_inner.pack(padx=1, pady=1)
        maps_label = tk.Label(maps_inner, text="🌐 Maps", font=('Segoe UI', 9, 'bold'), fg='white', bg='#0b1a33', cursor='hand2', padx=10, pady=5)
        maps_label.pack()

        maps_button.bind('<Button-1>', self.abrir_google_maps)
        maps_label.bind('<Button-1>', self.abrir_google_maps)

    def on_focus_in(self, event, placeholder):
        widget = event.widget
        if widget.get() == placeholder:
            widget.delete(0, tk.END)
            widget.config(foreground='#000000')

    def on_focus_out(self, event, placeholder):
        widget = event.widget
        if not widget.get():
            widget.insert(0, placeholder)
            widget.config(foreground='#999999')

    def obtener_valor(self, entry):
        valor = entry.get().strip()
        return valor if valor != entry.placeholder else ''

    def validar_datos(self):
        datos = {
            'tipo_trabajo': self.combo_tipo_trabajo.get(),
            'titular': self.obtener_valor(self.entry_titular),
            'dni': self.obtener_valor(self.entry_dni),
            'padron': self.obtener_valor(self.entry_padron),
            'ubicacion': self.obtener_valor(self.entry_direccion),
            'localidad': self.obtener_valor(self.entry_localidad),
            'depto': self.obtener_valor(self.entry_depto),
            'link': self.obtener_valor(self.entry_link)
        }
        for key, value in datos.items():
            if not value:
                raise ValueError(f"El campo '{key}' no puede estar vacío")
        return datos

    def actualizar_progreso(self, valor, mensaje=""):
        self.progress['value'] = valor
        self.status_label.config(text=mensaje)
        self.update_idletasks()

    def crear_estructura_thread(self):
        try:
            datos = self.validar_datos()
            self.btn_crear.config(state='disabled', text="⏳ PROCESANDO...")
            self.progress['value'] = 0

            def ejecutar():
                try:
                    ruta = crear_estructura(datos, self.actualizar_progreso)
                    self.after(0, lambda: self.mostrar_exito(ruta))
                except Exception as e:
                    self.after(0, lambda: self.mostrar_error(str(e)))
                finally:
                    self.after(0, lambda: self.btn_crear.config(state='normal', text="✨ CREAR ESTRUCTURA"))

            threading.Thread(target=ejecutar, daemon=True).start()

        except ValueError as e:
            messagebox.showerror("❌ Error de Validación", str(e))

    def mostrar_exito(self, ruta):
        self.progress['value'] = 0
        self.status_label.config(text="")
        messagebox.showinfo("✅ Éxito", f"Estructura creada en:\n\n{ruta}")

    def mostrar_error(self, error):
        self.progress['value'] = 0
        self.status_label.config(text="❌ Error en el proceso")
        messagebox.showerror("❌ Error", str(error))

    def generar_url_google_maps(self):
        direccion = self.obtener_valor(self.entry_direccion)
        localidad = self.obtener_valor(self.entry_localidad)
        provincia = "Tucuman"
        direccion_completa = f"{direccion}, {localidad}, {provincia}, Argentina"
        direccion_encoded = urllib.parse.quote(direccion_completa)
        return f"https://www.google.com/maps/search/?api=1&query={direccion_encoded}"

    def abrir_google_maps(self, event=None):
        try:
            direccion = self.obtener_valor(self.entry_direccion)
            localidad = self.obtener_valor(self.entry_localidad)
            if not direccion or not localidad:
                messagebox.showwarning("⚠️ Datos incompletos", "Ingrese Dirección y Localidad.")
                return
            url = self.generar_url_google_maps()
            webbrowser.open(url)
        except Exception as e:
            messagebox.showerror("Error", str(e))

class ValidarTrabajosFrame(ttk.Frame):
    def __init__(self, parent, controller):
        ttk.Frame.__init__(self, parent, style='Main.TFrame')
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
        ttk.Label(header_frame, text="🔍 Validación de Trabajos", style='Title.TLabel').pack()
        ttk.Label(header_frame, text="Optimización de chequeo de archivos", style='Subtitle.TLabel').pack(pady=(8, 0))
        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=20)

        # Seleccionar Trabajo
        card_sel = self.crear_card(main_container, "📂 Seleccionar Trabajo")
        field_container = ttk.Frame(card_sel, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)
        ttk.Label(field_container, text="Trabajo:", style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))

        trabajos_lista = listar_trabajos_existentes()
        self.combo_trabajo = ttk.Combobox(field_container, font=('Segoe UI', 10), width=48, state='readonly',
                                        values=trabajos_lista if trabajos_lista else ["No hay trabajos disponibles"])
        self.combo_trabajo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        if trabajos_lista:
            self.combo_trabajo.current(0)
        self.combo_trabajo.bind('<<ComboboxSelected>>', self.on_trabajo_seleccionado)

        # Datos del Trabajo
        card_datos = self.crear_card(main_container, "📋 Datos Extraídos")
        self.label_padron = self.crear_campo_readonly(card_datos, "N° de Padrón:", "")
        self.label_titular = self.crear_campo_readonly(card_datos, "Titular/Poseedor:", "")
        self.label_tipo = self.crear_campo_readonly(card_datos, "Tipo de Trabajo:", "")
        self.label_ubicacion = self.crear_campo_readonly(card_datos, "Ubicación:", "")

        # Checklist
        self.card_checklist = self.crear_card(main_container, "✅ Archivos Disponibles")
        self.checklist_frame = ttk.Frame(self.card_checklist, style='Card.TFrame')
        self.checklist_frame.pack(fill=tk.BOTH, expand=True)

        # Botón Volver
        ttk.Button(main_container, text="🔙 VOLVER AL MENÚ", command=lambda: controller.show_frame("MainMenu"),
                   style='Secondary.TButton', width=30).pack(pady=30)

        canvas.pack(side="left", fill="both", expand=True)

        if trabajos_lista:
            self.actualizar_validacion_trabajo(trabajos_lista[0])

    def crear_card(self, parent, titulo):
        shadow_frame = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow_frame.pack(fill=tk.X, pady=(0, 18))
        card = tk.Frame(shadow_frame, bg=self.controller.color_card, bd=0)
        card.pack(fill=tk.BOTH, padx=2, pady=2)
        card_inner = ttk.Frame(card, style='Card.TFrame', padding="20")
        card_inner.pack(fill=tk.BOTH, expand=True)
        ttk.Label(card_inner, text=titulo, style='SectionTitle.TLabel').pack(anchor=tk.W, pady=(0, 15))
        return card_inner

    def crear_campo_readonly(self, parent, label_text, valor_inicial):
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)
        ttk.Label(field_container, text=label_text, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))
        valor_label = ttk.Label(field_container, text=valor_inicial, font=('Segoe UI', 10, 'bold'),
                              background=self.controller.color_card, foreground=self.controller.color_primary)
        valor_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        return valor_label

    def on_trabajo_seleccionado(self, event):
        trabajo = self.combo_trabajo.get()
        if trabajo and trabajo != "No hay trabajos disponibles":
            self.actualizar_validacion_trabajo(trabajo)

    def actualizar_validacion_trabajo(self, nombre_trabajo):
        try:
            user_home = os.path.expanduser("~")
            ruta_trabajo = os.path.join(user_home, "OneDrive", "Trabajos Para hacer", nombre_trabajo)

            datos = leer_datos_memoria_tecnica(ruta_trabajo)

            if datos:
                self.label_padron.config(text=datos.get('padron', 'No encontrado'))
                self.label_titular.config(text=datos.get('titular', 'No encontrado'))
                self.label_tipo.config(text=datos.get('tipo_trabajo', 'No encontrado'))
                self.label_ubicacion.config(text=datos.get('ubicacion', 'No encontrado'))
            else:
                for lbl in [self.label_padron, self.label_titular, self.label_tipo, self.label_ubicacion]:
                    lbl.config(text='No se pudo leer Memoria Técnica')

            validacion = validar_archivos_trabajo(ruta_trabajo, datos.get('tipo_trabajo', '') if datos else "")
            self.actualizar_checklist(validacion)

        except Exception as e:
            messagebox.showerror("Error", str(e))

    def actualizar_checklist(self, validacion):
        for widget in self.checklist_frame.winfo_children():
            widget.destroy()

        items = [
            ('dwg', 'Archivo DWG (Escala Real)'),
            ('plano_pdf', 'Plano PDF'),
            ('fotos', 'Fotografías del Inmueble'),
            ('memoria_tecnica', 'Memoria Técnica (Word)')
        ]

        for key, texto in items:
            item = validacion.get(key, {'encontrado': False})
            encontrado = item['encontrado']
            cantidad = item.get('cantidad', 0)

            row = ttk.Frame(self.checklist_frame, style='Card.TFrame')
            row.pack(fill=tk.X, pady=4)

            icono = "✓" if encontrado else "✗"
            color = self.controller.color_success if encontrado else "#dc3545"

            tk.Label(row, text=icono, font=('Segoe UI', 14, 'bold'), fg=color, bg='white', width=2).pack(side=tk.LEFT)

            txt = texto
            if encontrado and cantidad > 1:
                txt += f" ({cantidad})"
            elif not encontrado:
                txt += " (Faltante)"

            tk.Label(row, text=txt, font=('Segoe UI', 10), fg=self.controller.color_text, bg='white').pack(side=tk.LEFT, padx=10)

if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()

    splash = SplashScreen(root, duracion=3000)
    app = MainApp(root)

    root.mainloop()
    sys.exit(0)
