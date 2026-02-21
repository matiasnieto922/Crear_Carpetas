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
# CONSTANTES Y CONFIGURACIÓN
# ---------------------------

# Variables globales para la fecha
fecha_actual = datetime.now()
dia_hoy = fecha_actual.strftime('%d')
año = str(fecha_actual.year)
meses = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
]
mes = meses[fecha_actual.month - 1]

# Expresiones Regulares Pre-compiladas
RE_TIPO_TRABAJO = re.compile(r"Plano de:\s*(.*)", re.IGNORECASE)
RE_PADRON = re.compile(r"Padrón:\s*(?:N°\s*)?([\d.]+)", re.IGNORECASE)
RE_TITULAR = re.compile(r"(?:Posesión de|Titular|Titulares):\s*(.*)", re.IGNORECASE)
# Ubicación: Captura hasta el final o saltos de línea si es necesario.
# Sin re.DOTALL, el punto no coincide con saltos de línea, así que .* coincide con el resto de la línea.
# (?:\n.*)? coincide opcionalmente con una segunda línea.
RE_UBICACION = re.compile(r"Ubicación del Inmueble:\s*(.*(?:\n.*)?)", re.IGNORECASE)

# Colores (Globales para consistencia)
COLOR_PRIMARY = "#0b1a33"          # Azul corporativo
COLOR_SECONDARY = "#1e3a5f"        # Azul oscuro profesional
COLOR_ACCENT = "#4a9eff"           # Azul brillante
COLOR_SUCCESS = "#28a745"          # Verde
COLOR_BG = "#f8f9fa"               # Gris muy claro
COLOR_CARD = "#ffffff"             # Blanco
COLOR_TEXT = "#2c3e50"             # Gris oscuro
COLOR_TEXT_LIGHT = "#6c757d"       # Gris medio

# ---------------------------
# FUNCIONES UTILITARIAS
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
    Lee los datos del archivo Memoria Técnica.docx usando Regex optimizado.
    """
    try:
        carpeta_notas = os.path.join(ruta_trabajo, "01. Notas Iniciales")

        if not os.path.exists(carpeta_notas):
            return {}

        # Buscar archivo que termine en "Memoria Tecnica.docx"
        archivo_memoria = None
        for file in os.listdir(carpeta_notas):
            if file.endswith("Memoria Tecnica.docx"):
                archivo_memoria = os.path.join(carpeta_notas, file)
                break

        if not archivo_memoria or not os.path.exists(archivo_memoria):
            return {}

        # Leer documento
        doc = Document(archivo_memoria)
        texto_completo = "\n".join([para.text for para in doc.paragraphs])

        datos = {}

        # Usar constantes regex compiladas
        match_tipo = RE_TIPO_TRABAJO.search(texto_completo)
        if match_tipo:
            datos['tipo_trabajo'] = match_tipo.group(1).strip()

        match_padron = RE_PADRON.search(texto_completo)
        if match_padron:
            datos['padron'] = match_padron.group(1).strip()

        match_titular = RE_TITULAR.search(texto_completo)
        if match_titular:
            datos['titular'] = match_titular.group(1).strip()

        match_ubicacion = RE_UBICACION.search(texto_completo)
        if match_ubicacion:
            datos['ubicacion'] = match_ubicacion.group(1).strip()

        return datos

    except Exception as e:
        print(f"Error leyendo Memoria Técnica: {e}")
        return {}

def validar_archivos_trabajo(ruta_trabajo):
    """
    Valida la existencia de archivos requeridos (DWG, PDF, Fotos).
    """
    validacion = {
        'dwg': {'encontrado': False, 'cantidad': 0, 'visible': True, 'nombre': 'Archivo DWG (Escala Real)'},
        'plano_pdf': {'encontrado': False, 'cantidad': 0, 'visible': True, 'nombre': 'Plano PDF'},
        'fotos': {'encontrado': False, 'cantidad': 0, 'visible': True, 'nombre': 'Fotos (.jpg, .png, etc)'}
    }

    try:
        # Rutas específicas
        carpeta_notas = os.path.join(ruta_trabajo, "01. Notas Iniciales")
        carpeta_fotos = os.path.join(ruta_trabajo, "02. Relevamiento", "01. Fotos")
        carpeta_firmados = os.path.join(ruta_trabajo, "03. Presentacion", "02. Catastro", "01. Firmados")

        # 1. Validar DWG en carpeta Firmados
        if os.path.exists(carpeta_firmados):
            for file in os.listdir(carpeta_firmados):
                file_lower = normalizar_texto(file)
                if file.endswith('.dwg') and 'escala real' in file_lower:
                    validacion['dwg']['encontrado'] = True
                    validacion['dwg']['cantidad'] += 1

        # 2. Validar PDF
        rutas_pdf = [carpeta_firmados, carpeta_notas]
        carpeta_catastro = os.path.join(ruta_trabajo, "03. Presentacion", "02. Catastro")
        if os.path.exists(carpeta_catastro):
            rutas_pdf.append(carpeta_catastro)

        found_pdf = False
        count_pdf = 0

        for ruta_p in rutas_pdf:
            if os.path.exists(ruta_p):
                for file in os.listdir(ruta_p):
                    file_lower = normalizar_texto(file)
                    if file.endswith('.pdf') and 'plano' in file_lower:
                        found_pdf = True
                        count_pdf += 1

        if found_pdf:
            validacion['plano_pdf']['encontrado'] = True
            validacion['plano_pdf']['cantidad'] = count_pdf

        # 3. Validar Fotos
        ext_fotos = ('.jpg', '.jpeg', '.png', '.bmp', '.webp', '.bim')
        if os.path.exists(carpeta_fotos):
            archivos_fotos = [f for f in os.listdir(carpeta_fotos)
                            if f.lower().endswith(ext_fotos)]
            if archivos_fotos:
                validacion['fotos']['encontrado'] = True
                validacion['fotos']['cantidad'] = len(archivos_fotos)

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
# INTERFAZ GRÁFICA: FRAMES Y APP PRINCIPAL
# ---------------------------

class MainApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("RMNG Topografía Legal")

        # Configuración inicial de ventana (oculta para splash)
        self.withdraw()

        # Dimensiones y centrado
        ancho_ventana = 650
        alto_ventana = 915
        self.geometry(f"{ancho_ventana}x{alto_ventana}")
        self.minsize(650, 700)

        # Centrar en pantalla
        self.update_idletasks()
        ancho_pantalla = self.winfo_screenwidth()
        alto_pantalla = self.winfo_screenheight()
        x = (ancho_pantalla - ancho_ventana) // 2
        y = (alto_pantalla - alto_ventana) // 2
        self.geometry(f"+{x}+{y}")

        self.configure(bg=COLOR_BG)
        self.configurar_estilos()

        # Contenedor principal de frames
        self.container = tk.Frame(self, bg=COLOR_BG)
        self.container.pack(fill="both", expand=True)

        self.frames = {}

        # Inicializar Frames
        for F in (MainMenu, CrearEstructuraFrame, ValidarTrabajosFrame):
            page_name = F.__name__
            frame = F(parent=self.container, controller=self)
            self.frames[page_name] = frame
            frame.grid(row=0, column=0, sticky="nsew")

        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)

        # Mostrar Splash
        self.splash = SplashScreen(self, duracion=3000)

    def show_frame(self, page_name):
        """Muestra el frame solicitado"""
        frame = self.frames[page_name]
        frame.tkraise()

    def configurar_estilos(self):
        """Configura los estilos globales"""
        style = ttk.Style()
        style.theme_use('clam')

        # Estilos generales
        style.configure('Main.TFrame', background=COLOR_BG)
        style.configure('Card.TFrame', background=COLOR_CARD, relief='flat')

        # Labels
        style.configure('Title.TLabel', background=COLOR_BG, foreground=COLOR_PRIMARY, font=('Segoe UI', 24, 'bold'))
        style.configure('Subtitle.TLabel', background=COLOR_BG, foreground=COLOR_TEXT_LIGHT, font=('Segoe UI', 11))
        style.configure('SectionTitle.TLabel', background=COLOR_CARD, foreground=COLOR_PRIMARY, font=('Segoe UI', 12, 'bold'))
        style.configure('FieldLabel.TLabel', background=COLOR_CARD, foreground=COLOR_TEXT, font=('Segoe UI', 10))
        style.configure('Status.TLabel', background=COLOR_BG, foreground=COLOR_TEXT_LIGHT, font=('Segoe UI', 9, 'italic'))

        # Buttons
        style.configure('Primary.TButton', background=COLOR_SUCCESS, foreground='white', font=('Segoe UI', 12, 'bold'), borderwidth=0, padding=(20, 12))
        style.map('Primary.TButton', background=[('active', '#218838'), ('disabled', '#6c757d')])

        style.configure('Menu.TButton', background=COLOR_PRIMARY, foreground='white', font=('Segoe UI', 16, 'bold'), borderwidth=0, padding=(20, 20))
        style.map('Menu.TButton', background=[('active', COLOR_SECONDARY)])

        style.configure('Back.TButton', background=COLOR_TEXT_LIGHT, foreground='white', font=('Segoe UI', 10), borderwidth=0, padding=(10, 5))
        style.map('Back.TButton', background=[('active', '#5a6268')])

class SplashScreen:
    def __init__(self, root, duracion=3000):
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

        # Cargar Logo (Lógica original simplificada para robustez)
        self.cargar_logo(main_frame)

        # Textos
        tk.Label(main_frame, text="RMNG TOPOGRAFÍA LEGAL", font=('Montserrat', 32, 'bold'), bg='#0b1a33', fg='#e8eef5').pack(pady=(0, 15))
        tk.Label(main_frame, text="Medimos con precisión, proyectamos con confianza", font=('Segoe UI', 12), bg='#0b1a33', fg='#e8eef5').pack(pady=(0, 30))

        tk.Frame(main_frame, height=2, bg='#2d5f8d', bd=0).pack(fill='x', pady=(10, 20))

        # Barra de progreso
        progress_frame = tk.Frame(main_frame, bg='#0b1a33')
        progress_frame.pack(fill='x', pady=(0, 10))
        self.progress_bar = ttk.Progressbar(progress_frame, length=400, mode='indeterminate', style='Splash.Horizontal.TProgressbar')
        self.progress_bar.pack()

        ttk.Style().configure('Splash.Horizontal.TProgressbar', background='#4a9eff', troughcolor='#1e3a5f', borderwidth=0, thickness=3)
        self.progress_bar.start(10)

        self.splash.after(self.duracion, self.cerrar_splash)

    def cargar_logo(self, parent):
        rutas_logo = [
            r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo.png",
            r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo con eslogan.png",
            r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo sin eslogan.png"
        ]
        logo_cargado = False
        for logo_path in rutas_logo:
            if os.path.exists(logo_path):
                try:
                    img = Image.open(logo_path).convert("RGBA")
                    # Conversión de color (azul a blanco)
                    pixels = img.load()
                    w, h = img.size
                    target = (11, 26, 51)
                    replace = (255, 255, 255)
                    for y in range(h):
                        for x in range(w):
                            r, g, b, a = pixels[x, y]
                            if a > 0 and all(abs(c - t) <= 30 for c, t in zip((r,g,b), target)):
                                pixels[x, y] = (*replace, a)

                    img.thumbnail((450, 450), Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(img)
                    lbl = tk.Label(parent, image=photo, bg='#0b1a33')
                    lbl.image = photo
                    lbl.pack(pady=(20, 30))
                    logo_cargado = True
                    break
                except:
                    pass

        if not logo_cargado:
            canvas = tk.Canvas(parent, width=200, height=200, bg='#0b1a33', highlightthickness=0)
            canvas.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
            canvas.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
            canvas.pack(pady=(20, 30))

    def cerrar_splash(self):
        self.progress_bar.stop()
        self.splash.destroy()
        self.root.deiconify()
        self.root.show_frame("MainMenu")

class MainMenu(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=COLOR_BG)
        self.controller = controller

        # Contenedor central
        center_frame = tk.Frame(self, bg=COLOR_BG)
        center_frame.pack(expand=True, fill='both', padx=50, pady=50)

        # Título
        tk.Label(center_frame, text="Menú Principal", font=('Segoe UI', 28, 'bold'), bg=COLOR_BG, fg=COLOR_PRIMARY).pack(pady=(0, 40))

        # Botones Grandes
        btn_crear = ttk.Button(center_frame, text="✨ Crear Estructura", style='Menu.TButton', command=lambda: controller.show_frame("CrearEstructuraFrame"))
        btn_crear.pack(fill='x', pady=20, ipady=15)

        btn_validar = ttk.Button(center_frame, text="🔍 Validar Trabajos", style='Menu.TButton', command=lambda: controller.show_frame("ValidarTrabajosFrame"))
        btn_validar.pack(fill='x', pady=20, ipady=15)

        # Footer
        tk.Label(center_frame, text="RMNG Topografía Legal © 2024", font=('Segoe UI', 10), bg=COLOR_BG, fg=COLOR_TEXT_LIGHT).pack(side='bottom', pady=20)

class CrearEstructuraFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=COLOR_BG)
        self.controller = controller
        self.proceso_activo = False

        # Botón Volver
        header = tk.Frame(self, bg=COLOR_BG)
        header.pack(fill='x', padx=20, pady=10)
        ttk.Button(header, text="⬅ Volver", style='Back.TButton', command=lambda: controller.show_frame("MainMenu")).pack(side='left')

        # Canvas y Scroll
        canvas = tk.Canvas(self, bg=COLOR_BG, highlightthickness=0)
        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill='both', expand=True)

        # Títulos
        tk.Label(main_container, text="📁 Generador de Estructura", font=('Segoe UI', 24, 'bold'), bg=COLOR_BG, fg=COLOR_PRIMARY).pack()
        tk.Label(main_container, text=f"📅 {dia_hoy} de {mes} de {año}", font=('Segoe UI', 9, 'italic'), bg=COLOR_BG, fg=COLOR_TEXT_LIGHT).pack(pady=(5, 20))

        # Campos
        self.card1 = self.crear_card(main_container, "👤 Datos del Titular")
        self.entry_titular = self.crear_campo(self.card1, "Nombre Completo:", "Ej: Juan Pérez")
        self.entry_dni = self.crear_campo(self.card1, "D.N.I.:", "Ej: 38.520.032")

        self.card2 = self.crear_card(main_container, "📍 Datos de la Parcela")
        tipos = ["Mensura", "Mensura para inscripción de Hijuela", "Mensura para Juicio de Prescripción Adquisitiva",
                 "Mensura y División", "Mensura y Unificación", "Mensura, Unificación y División",
                 "Mensura para afectación al régimen de Propiedad Horizontal", "Informe de Verificación", "División en base a Plano"]
        self.combo_tipo = self.crear_combo(self.card2, "Tipo de Trabajo:", tipos)
        self.entry_padron = self.crear_campo(self.card2, "N° de Padrón:", "Ej: 179.504")
        self.entry_direccion = self.crear_campo(self.card2, "Dirección:", "Ej: Avda. 20 de Junio N° 30")
        self.entry_localidad = self.crear_campo(self.card2, "Localidad:", "Ej: Concepción")
        self.entry_depto = self.crear_campo(self.card2, "Departamento:", "Ej: Rio Chico")
        self.entry_link = self.crear_campo_link(self.card2)

        # Progreso y Botón
        self.status_label = ttk.Label(main_container, text="", style='Status.TLabel')
        self.status_label.pack(anchor='w', pady=(20, 0))

        self.progress = ttk.Progressbar(main_container, length=600, mode='determinate', style='success.Horizontal.TProgressbar')
        self.progress.pack(fill='x', pady=5)

        self.btn_crear = ttk.Button(main_container, text="✨ CREAR ESTRUCTURA", command=self.crear_estructura_thread, style='Primary.TButton')
        self.btn_crear.pack(pady=20)

        canvas.pack(side="left", fill="both", expand=True)

    def crear_card(self, parent, titulo):
        shadow = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow.pack(fill='x', pady=(0, 18))
        card = tk.Frame(shadow, bg=COLOR_CARD, bd=0)
        card.pack(fill='both', padx=2, pady=2)
        inner = ttk.Frame(card, style='Card.TFrame', padding="20")
        inner.pack(fill='both', expand=True)
        ttk.Label(inner, text=titulo, style='SectionTitle.TLabel').pack(anchor='w', pady=(0, 15))
        return inner

    def crear_campo(self, parent, label_text, placeholder):
        frame = ttk.Frame(parent, style='Card.TFrame')
        frame.pack(fill='x', pady=8)
        ttk.Label(frame, text=label_text, style='FieldLabel.TLabel', width=18).pack(side='left')
        entry = ttk.Entry(frame, font=('Segoe UI', 10), width=50)
        entry.pack(side='left', fill='x', expand=True)
        entry.insert(0, placeholder)
        entry.config(foreground='#999999')
        entry.placeholder = placeholder
        entry.bind('<FocusIn>', lambda e: self.on_focus_in(e, placeholder))
        entry.bind('<FocusOut>', lambda e: self.on_focus_out(e, placeholder))
        return entry

    def crear_combo(self, parent, label_text, values):
        frame = ttk.Frame(parent, style='Card.TFrame')
        frame.pack(fill='x', pady=8)
        ttk.Label(frame, text=label_text, style='FieldLabel.TLabel', width=18).pack(side='left')
        combo = ttk.Combobox(frame, values=values, state='readonly', font=('Segoe UI', 10), width=48)
        combo.pack(side='left', fill='x', expand=True)
        combo.current(0)
        return combo

    def crear_campo_link(self, parent):
        frame = ttk.Frame(parent, style='Card.TFrame')
        frame.pack(fill='x', pady=8)
        ttk.Label(frame, text="Link para QR:", style='FieldLabel.TLabel', width=18).pack(side='left')
        entry = ttk.Entry(frame, font=('Segoe UI', 10), width=50)
        entry.pack(side='left', fill='x', expand=True)
        placeholder = "Ej: https://maps.app.goo.gl/..."
        entry.insert(0, placeholder)
        entry.config(foreground='#999999')
        entry.placeholder = placeholder
        entry.bind('<FocusIn>', lambda e: self.on_focus_in(e, placeholder))
        entry.bind('<FocusOut>', lambda e: self.on_focus_out(e, placeholder))

        btn = tk.Frame(frame, bg=COLOR_ACCENT, cursor='hand2')
        btn.pack(side='left', padx=(8, 0))
        lbl = tk.Label(btn, text="🌐 Maps", font=('Segoe UI', 9, 'bold'), fg='white', bg=COLOR_ACCENT, padx=10, pady=5, cursor='hand2')
        lbl.pack()
        btn.bind('<Button-1>', self.abrir_maps)
        lbl.bind('<Button-1>', self.abrir_maps)
        return entry

    def on_focus_in(self, event, placeholder):
        if event.widget.get() == placeholder:
            event.widget.delete(0, tk.END)
            event.widget.config(foreground='black')

    def on_focus_out(self, event, placeholder):
        if not event.widget.get():
            event.widget.insert(0, placeholder)
            event.widget.config(foreground='#999999')

    def obtener_valor(self, entry):
        val = entry.get().strip()
        return val if val != entry.placeholder else ''

    def abrir_maps(self, e):
        d = self.obtener_valor(self.entry_direccion)
        l = self.obtener_valor(self.entry_localidad)
        if not d or not l:
            messagebox.showwarning("Faltan Datos", "Ingrese Dirección y Localidad")
            return
        url = f"https://www.google.com/maps/search/?api=1&query={urllib.parse.quote(f'{d}, {l}, Tucuman, Argentina')}"
        if messagebox.askyesno("Google Maps", "¿Abrir Maps y copiar link?"):
            webbrowser.open(url)
            self.entry_link.delete(0, tk.END)
            self.entry_link.insert(0, url)
            self.entry_link.config(foreground='black')

    def crear_estructura_thread(self):
        try:
            datos = {
                'tipo_trabajo': self.combo_tipo.get(),
                'titular': self.obtener_valor(self.entry_titular),
                'dni': self.obtener_valor(self.entry_dni),
                'padron': self.obtener_valor(self.entry_padron),
                'ubicacion': self.obtener_valor(self.entry_direccion),
                'localidad': self.obtener_valor(self.entry_localidad),
                'depto': self.obtener_valor(self.entry_depto),
                'link': self.obtener_valor(self.entry_link)
            }
            for k, v in datos.items():
                if not v: raise ValueError(f"Falta campo: {k}")

            self.btn_crear.config(state='disabled', text="⏳ PROCESANDO...")
            self.progress['value'] = 0

            def run():
                try:
                    ruta = crear_estructura(datos, lambda v, m: self.after(0, lambda: self.update_prog(v, m)))
                    self.after(0, lambda: messagebox.showinfo("Éxito", f"Creado en: {ruta}"))
                except Exception as e:
                    self.after(0, lambda: messagebox.showerror("Error", str(e)))
                finally:
                    self.after(0, lambda: self.btn_crear.config(state='normal', text="✨ CREAR ESTRUCTURA"))
            threading.Thread(target=run, daemon=True).start()

        except ValueError as e:
            messagebox.showerror("Error", str(e))

    def update_prog(self, val, msg):
        self.progress['value'] = val
        self.status_label.config(text=msg)

class ValidarTrabajosFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg=COLOR_BG)
        self.controller = controller

        # Header con Botón Volver
        header = tk.Frame(self, bg=COLOR_BG)
        header.pack(fill='x', padx=20, pady=10)
        ttk.Button(header, text="⬅ Volver", style='Back.TButton', command=lambda: controller.show_frame("MainMenu")).pack(side='left')

        canvas = tk.Canvas(self, bg=COLOR_BG, highlightthickness=0)
        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill='both', expand=True)

        tk.Label(main_container, text="🔍 Validación de Trabajos", font=('Segoe UI', 24, 'bold'), bg=COLOR_BG, fg=COLOR_PRIMARY).pack()

        # Selector
        card_sel = self.crear_card(main_container, "📂 Seleccionar Trabajo")
        trabajos = listar_trabajos_existentes()
        self.combo = ttk.Combobox(card_sel, values=trabajos if trabajos else ["Sin trabajos"], state='readonly', font=('Segoe UI', 10))
        self.combo.pack(fill='x', pady=10)
        if trabajos: self.combo.current(0)
        self.combo.bind('<<ComboboxSelected>>', self.on_select)

        # Datos extraídos
        card_datos = self.crear_card(main_container, "📋 Datos Extraídos (Memoria Técnica)")
        self.lbl_padron = self.add_dato(card_datos, "Padrón:")
        self.lbl_titular = self.add_dato(card_datos, "Titular/Poseedor:")
        self.lbl_tipo = self.add_dato(card_datos, "Tipo de Trabajo:")
        self.lbl_ubicacion = self.add_dato(card_datos, "Ubicación:")

        # Checklist
        self.card_check = self.crear_card(main_container, "✅ Checklist de Archivos")
        self.check_frame = ttk.Frame(self.card_check, style='Card.TFrame')
        self.check_frame.pack(fill='both', expand=True)

        canvas.pack(side="left", fill="both", expand=True)

        if trabajos: self.on_select(None)

    def crear_card(self, parent, titulo):
        shadow = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow.pack(fill='x', pady=(0, 18))
        card = tk.Frame(shadow, bg=COLOR_CARD, bd=0)
        card.pack(fill='both', padx=2, pady=2)
        inner = ttk.Frame(card, style='Card.TFrame', padding="20")
        inner.pack(fill='both', expand=True)
        ttk.Label(inner, text=titulo, style='SectionTitle.TLabel').pack(anchor='w')
        return inner

    def add_dato(self, parent, label):
        f = ttk.Frame(parent, style='Card.TFrame')
        f.pack(fill='x', pady=5)
        ttk.Label(f, text=label, style='FieldLabel.TLabel', width=20).pack(side='left')
        val = ttk.Label(f, text="-", font=('Segoe UI', 10, 'bold'), background=COLOR_CARD, foreground=COLOR_PRIMARY)
        val.pack(side='left', fill='x', expand=True)
        return val

    def on_select(self, event):
        nombre = self.combo.get()
        if not nombre or nombre == "Sin trabajos": return

        ruta = os.path.join(os.path.expanduser("~"), "OneDrive", "Trabajos Para hacer", nombre)

        # Leer Memoria
        datos = leer_datos_memoria_tecnica(ruta)
        if datos:
            self.lbl_padron.config(text=datos.get('padron', 'No encontrado'))
            self.lbl_titular.config(text=datos.get('titular', 'No encontrado'))
            self.lbl_tipo.config(text=datos.get('tipo_trabajo', 'No encontrado'))
            self.lbl_ubicacion.config(text=datos.get('ubicacion', 'No encontrado'))
        else:
            for l in [self.lbl_padron, self.lbl_titular, self.lbl_tipo, self.lbl_ubicacion]:
                l.config(text="No se pudo leer Memoria Técnica")

        # Validar Archivos
        validacion = validar_archivos_trabajo(ruta)
        for w in self.check_frame.winfo_children(): w.destroy()

        items = ['dwg', 'plano_pdf', 'fotos']
        for key in items:
            info = validacion[key]
            f = ttk.Frame(self.check_frame, style='Card.TFrame')
            f.pack(fill='x', pady=5)

            icon = "✓" if info['encontrado'] else "✗"
            color = COLOR_SUCCESS if info['encontrado'] else "#dc3545"

            tk.Label(f, text=icon, font=('Segoe UI', 14, 'bold'), fg=color, bg=COLOR_CARD, width=3).pack(side='left')
            txt = info['nombre']
            if info['cantidad'] > 0: txt += f" ({info['cantidad']})"
            tk.Label(f, text=txt, font=('Segoe UI', 10), bg=COLOR_CARD, fg=COLOR_TEXT).pack(side='left')

if __name__ == "__main__":
    app = MainApp()
    app.mainloop()
