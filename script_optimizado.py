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
# CONSTANTES REGEX OPTIMIZADAS
# ---------------------------
KEYS_PATTERN = r"(?:Plano de:|Padrón:|Posesión de:|Titular:|Titulares:|Ubicación del Inmueble:)"

RE_TIPO_TRABAJO = re.compile(r"Plano de:\s*(.+?)(?=\s*(?:" + KEYS_PATTERN + r"|$))", re.IGNORECASE | re.DOTALL)
RE_PADRON = re.compile(r"Padrón:\s*(.+?)(?=\s*(?:" + KEYS_PATTERN + r"|$))", re.IGNORECASE | re.DOTALL)
RE_TITULAR = re.compile(r"(?:Posesión de:|Titular:|Titulares:)\s*(.+?)(?=\s*(?:" + KEYS_PATTERN + r"|$))", re.IGNORECASE | re.DOTALL)
RE_UBICACION = re.compile(r"Ubicación del Inmueble:\s*(.+?)(?=\s*(?:" + KEYS_PATTERN + r"|$))", re.IGNORECASE | re.DOTALL)

# ---------------------------
# FUNCIONES DE AYUDA GLOBAL
# ---------------------------

def normalizar_texto(texto):
    """Normaliza texto para comparación: minúsculas, sin acentos, espacios/guiones bajos como espacios"""
    if not texto:
        return ""
    # Reemplazar guiones bajos por espacios para robustez
    texto = texto.replace('_', ' ')
    # Remover acentos
    texto = ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )
    # Remover espacios extra y pasar a minúsculas
    return " ".join(texto.lower().split())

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

def listar_trabajos_existentes():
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

        trabajos.sort(key=lambda x: x[1], reverse=True)
        return [t[0] for t in trabajos]

    except Exception as e:
        print(f"Error listando trabajos: {e}")
        return []

def leer_datos_memoria_tecnica(ruta_trabajo):
    """
    Lee los datos del archivo Memoria Técnica.docx usando Regex optimizados.
    """
    try:
        carpeta_notas = os.path.join(ruta_trabajo, "01. Notas Iniciales")

        if not os.path.exists(carpeta_notas):
            return None

        archivo_memoria = None
        for file in os.listdir(carpeta_notas):
            if file.endswith("Memoria Tecnica.docx"):
                archivo_memoria = os.path.join(carpeta_notas, file)
                break

        if not archivo_memoria or not os.path.exists(archivo_memoria):
            return None

        doc = Document(archivo_memoria)
        texto_completo = "\n".join([para.text for para in doc.paragraphs])

        datos = {}

        # Usar constantes regex
        match_padron = RE_PADRON.search(texto_completo)
        if match_padron:
            datos['padron'] = match_padron.group(1).strip()

        match_titular = RE_TITULAR.search(texto_completo)
        if match_titular:
            datos['titular'] = match_titular.group(1).strip()

        match_ubicacion = RE_UBICACION.search(texto_completo)
        if match_ubicacion:
            datos['ubicacion'] = match_ubicacion.group(1).strip()

        match_tipo = RE_TIPO_TRABAJO.search(texto_completo)
        if match_tipo:
            datos['tipo_trabajo'] = match_tipo.group(1).strip()

        return datos

    except Exception as e:
        print(f"Error leyendo Memoria Técnica: {e}")
        return None

def validar_archivos_trabajo(ruta_trabajo, tipo_trabajo=""):
    """
    Valida la existencia de archivos con foco en DWG, PDF y Fotos.
    """
    validacion = {
        'dwg': {'encontrado': False, 'cantidad': 0},
        'plano_pdf': {'encontrado': False, 'cantidad': 0},
        'fotos': {'encontrado': False, 'cantidad': 0},
        # Manteniendo otros para completitud, aunque el foco es en los 3 principales
        'plano_final_obra': {'encontrado': False, 'cantidad': 0, 'visible': False},
        'plano_municipalidad': {'encontrado': False, 'cantidad': 0},
        'apm': {'encontrado': False, 'cantidad': 0},
        'memoria_tecnica': {'encontrado': False, 'cantidad': 0},
        'cuil_cuit': {'encontrado': False, 'cantidad': 0},
        'ddjj_fiscal': {'encontrado': False, 'cantidad': 0},
        'ddjj_valuatoria': {'encontrado': False, 'cantidad': 0},
        'informe_registro': {'encontrado': False, 'cantidad': 0},
        'cartas_documento': {'encontrado': False, 'cantidad': 0, 'visible': False},
        'declaratoria_herederos': {'encontrado': False, 'cantidad': 0, 'visible': False},
        'libre_deuda': {'encontrado': False, 'cantidad': 0}
    }

    try:
        tipo_normalizado = normalizar_texto(tipo_trabajo)

        validacion['plano_final_obra']['visible'] = 'propiedad horizontal' in tipo_normalizado
        validacion['cartas_documento']['visible'] = 'prescripcion' in tipo_normalizado
        validacion['declaratoria_herederos']['visible'] = 'hijuela' in tipo_normalizado

        carpeta_catastro = os.path.join(ruta_trabajo, "03. Presentacion", "02. Catastro")
        carpeta_firmados = os.path.join(carpeta_catastro, "01. Firmados")
        carpeta_fotos = os.path.join(ruta_trabajo, "02. Relevamiento", "01. Fotos")
        carpeta_antecedentes = os.path.join(ruta_trabajo, "02. Relevamiento", "03. Antecedentes")

        # Validar DWG (carpeta firmados)
        if os.path.exists(carpeta_firmados):
            for file in os.listdir(carpeta_firmados):
                if file.lower().endswith('.dwg') and 'escala real' in normalizar_texto(file):
                    validacion['dwg']['encontrado'] = True
                    validacion['dwg']['cantidad'] += 1

        # Validar PDF (carpeta catastro)
        if os.path.exists(carpeta_catastro):
            for file in os.listdir(carpeta_catastro):
                if file.lower().endswith('.pdf') and 'plano' in normalizar_texto(file):
                    validacion['plano_pdf']['encontrado'] = True
                    validacion['plano_pdf']['cantidad'] += 1

                # Otros chequeos en carpeta catastro
                file_lower = normalizar_texto(file)
                if 'apm' in file_lower:
                    validacion['apm']['encontrado'] = True
                    validacion['apm']['cantidad'] += 1
                if 'carta doc' in file_lower or 'carta documento' in file_lower:
                    validacion['cartas_documento']['encontrado'] = True
                    validacion['cartas_documento']['cantidad'] += 1
                if 'cuil' in file_lower or 'cuit' in file_lower:
                    validacion['cuil_cuit']['encontrado'] = True
                    validacion['cuil_cuit']['cantidad'] += 1
                if 'ddjj' in file_lower and ('fiscal' in file_lower or file_lower.endswith('.pdf')):
                    if not ('e1' in file_lower or 'e2' in file_lower):
                        validacion['ddjj_fiscal']['encontrado'] = True
                        validacion['ddjj_fiscal']['cantidad'] += 1
                if 'e1' in file_lower or 'e2' in file_lower:
                    validacion['ddjj_valuatoria']['encontrado'] = True
                    validacion['ddjj_valuatoria']['cantidad'] += 1
                if 'memoria tecnica' in file_lower or 'informe tecnico' in file_lower:
                    validacion['memoria_tecnica']['encontrado'] = True
                    validacion['memoria_tecnica']['cantidad'] += 1
                if 'municipalidad' in file_lower:
                    validacion['plano_municipalidad']['encontrado'] = True
                    validacion['plano_municipalidad']['cantidad'] += 1
                if 'herederos' in file_lower:
                    validacion['declaratoria_herederos']['encontrado'] = True
                    validacion['declaratoria_herederos']['cantidad'] += 1
                if 'final de obra' in file_lower or 'final obra' in file_lower:
                    validacion['plano_final_obra']['encontrado'] = True
                    validacion['plano_final_obra']['cantidad'] += 1
                if 'libre deuda' in file_lower:
                    validacion['libre_deuda']['encontrado'] = True
                    validacion['libre_deuda']['cantidad'] += 1

        # Validar Fotos
        foto_exts = ('.jpg', '.jpeg', '.png', '.bmp', '.tif', '.tiff', '.webp', '.bim')
        if os.path.exists(carpeta_fotos):
            archivos_fotos = [f for f in os.listdir(carpeta_fotos)
                            if f.lower().endswith(foto_exts)]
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
# UI - Splash Screen
# ---------------------------
class SplashScreen:
    def __init__(self, root, on_complete_callback, duracion=5000):
        self.root = root
        self.on_complete_callback = on_complete_callback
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

        # Logo Logic (Simplified/Consolidated)
        try:
            rutas_logo = [
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo.png",
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo con eslogan.png",
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo sin eslogan.png"
            ]
            logo_cargado = False
            for logo_path in rutas_logo:
                if os.path.exists(logo_path):
                    logo_image = Image.open(logo_path).convert("RGBA")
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
                self.crear_placeholder(main_frame)
        except Exception:
            self.crear_placeholder(main_frame)

        empresa_label = tk.Label(main_frame, text="RMNG TOPOGRAFÍA LEGAL", font=('Montserrat', 32, 'bold'), bg='#0b1a33', fg='#e8eef5')
        empresa_label.pack(pady=(0, 15))

        eslogan_label = tk.Label(main_frame, text="Medimos con precisión, proyectamos con confianza", font=('Montserrat', 13), bg='#0b1a33', fg='#e8eef5')
        eslogan_label.pack(pady=(0, 30))

        linea = tk.Frame(main_frame, height=2, bg='#2d5f8d', bd=0)
        linea.pack(fill='x', pady=(10, 20))

        self.progress_bar = ttk.Progressbar(main_frame, length=400, mode='indeterminate', style='Splash.Horizontal.TProgressbar')
        self.progress_bar.pack()

        style = ttk.Style()
        style.configure('Splash.Horizontal.TProgressbar', background='#4a9eff', troughcolor='#1e3a5f', borderwidth=0, thickness=3)

        loading_label = tk.Label(main_frame, text="Iniciando sistema...", font=('Segoe UI', 11, 'italic'), bg='#0b1a33', fg='#9db4cc')
        loading_label.pack(pady=(10, 0))

        self.progress_bar.start(10)
        self.splash.after(self.duracion, self.cerrar_splash)

    def crear_placeholder(self, parent):
        canvas_logo = tk.Canvas(parent, width=200, height=200, bg='#0b1a33', highlightthickness=0)
        canvas_logo.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
        canvas_logo.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
        canvas_logo.pack(pady=(20, 30))

    def cerrar_splash(self):
        self.progress_bar.stop()
        self.splash.destroy()
        self.root.deiconify()
        if self.on_complete_callback:
            self.on_complete_callback()

# ---------------------------
# UI - Main Application
# ---------------------------
class MainApp:
    def __init__(self, root):
        self.root = root
        self.root.title("RMNG Topografía Legal")

        # Colores
        self.color_primary = "#0b1a33"
        self.color_secondary = "#1e3a5f"
        self.color_accent = "#4a9eff"
        self.color_success = "#28a745"
        self.color_bg = "#f8f9fa"
        self.color_card = "#ffffff"
        self.color_text = "#2c3e50"
        self.color_text_light = "#6c757d"

        self.configurar_ventana()
        self.configurar_estilos()

        self.container = ttk.Frame(self.root, style='Main.TFrame')
        self.container.pack(fill=tk.BOTH, expand=True)

        self.main_menu = None
        self.crear_frame = None
        self.validar_frame = None

        # Iniciar en menú principal
        self.mostrar_menu()

    def configurar_ventana(self):
        self.root.update_idletasks()
        ancho_ventana = 650
        alto_ventana = 915
        ancho_pantalla = self.root.winfo_screenwidth()
        alto_pantalla = self.root.winfo_screenheight()
        x = (ancho_pantalla - ancho_ventana) // 2
        y = (alto_pantalla - alto_ventana) // 2
        self.root.geometry(f"{ancho_ventana}x{alto_ventana}+{x}+{y}")
        self.root.minsize(700, 700)
        self.root.configure(bg=self.color_bg)
        self.root.protocol("WM_DELETE_WINDOW", self.cerrar_aplicacion)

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

        # Estilo para botón de menú
        style.configure('Menu.TButton', background=self.color_primary, foreground='white', font=('Segoe UI', 14, 'bold'), borderwidth=0, padding=(20, 20))
        style.map('Menu.TButton', background=[('active', self.color_secondary)])

    def limpiar_container(self):
        for widget in self.container.winfo_children():
            widget.destroy()

    def mostrar_menu(self):
        self.limpiar_container()
        self.main_menu = MainMenu(self.container, self)
        self.main_menu.pack(fill=tk.BOTH, expand=True)

    def mostrar_crear_estructura(self):
        self.limpiar_container()
        self.crear_frame = CrearEstructuraFrame(self.container, self)
        self.crear_frame.pack(fill=tk.BOTH, expand=True)

    def mostrar_validar_trabajos(self):
        self.limpiar_container()
        self.validar_frame = ValidarTrabajosFrame(self.container, self)
        self.validar_frame.pack(fill=tk.BOTH, expand=True)

    def cerrar_aplicacion(self):
        # Check if process active logic could be here if propagated
        self.root.quit()
        self.root.destroy()

class MainMenu(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, style='Main.TFrame')
        self.controller = controller

        # Container central
        center_frame = ttk.Frame(self, style='Main.TFrame')
        center_frame.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        title = ttk.Label(center_frame, text="RMNG Topografía Legal", style='Title.TLabel')
        title.pack(pady=(0, 30))

        btn_crear = ttk.Button(center_frame, text="✨ Crear Estructura", style='Menu.TButton', command=controller.mostrar_crear_estructura, width=25)
        btn_crear.pack(pady=15)

        btn_validar = ttk.Button(center_frame, text="🔍 Validar Trabajos", style='Menu.TButton', command=controller.mostrar_validar_trabajos, width=25)
        btn_validar.pack(pady=15)

class CrearEstructuraFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, style='Main.TFrame')
        self.controller = controller
        self.proceso_activo = False

        # Canvas y Scroll
        canvas = tk.Canvas(self, bg=controller.color_bg, highlightthickness=0)
        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # Volver
        btn_volver = ttk.Button(main_container, text="⬅ Volver", command=controller.mostrar_menu)
        btn_volver.pack(anchor=tk.W, pady=(0, 10))

        # Header
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(0, 20))
        ttk.Label(header_frame, text="📁 Generador de Estructura", style='Title.TLabel').pack()
        ttk.Label(header_frame, text="Sistema de organización para trabajos", style='Subtitle.TLabel').pack(pady=(8, 0))
        ttk.Label(header_frame, text=f"📅 {dia_hoy} de {mes} de {año}", style='Status.TLabel').pack(pady=(10, 0))

        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=20)

        # Campos
        card1 = self.crear_card(main_container, "👤 Datos del Titular")
        self.entry_titular = self.crear_campo(card1, "Nombre Completo:", "Ej: Juan Pérez")
        self.entry_dni = self.crear_campo(card1, "D.N.I.:", "Ej: 38.520.032")

        card2 = self.crear_card(main_container, "📍 Datos de la Parcela")
        tipos_trabajo = [
            "Mensura", "Mensura para inscripción de Hijuela", "Mensura para Juicio de Prescripción Adquisitiva",
            "Mensura y División", "Mensura y Unificación", "Mensura, Unificación y División",
            "Mensura para afectación al régimen de Propiedad Horizontal", "Informe de Verificación", "División en base a Plano"
        ]
        self.combo_tipo_trabajo = self.crear_campo_seleccion(card2, "Tipo de Trabajo:", tipos_trabajo, 0)
        self.entry_padron = self.crear_campo(card2, "N° de Padrón:", "Ej: 179.504")
        self.entry_direccion = self.crear_campo(card2, "Dirección:", "Ej: Avda. 20 de Junio N° 30")
        self.entry_localidad = self.crear_campo(card2, "Localidad:", "Ej: Concepción")
        self.entry_depto = self.crear_campo(card2, "Departamento:", "Ej: Rio Chico")

        # Link Maps
        self.entry_link = self.crear_campo_maps(card2)

        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=25)

        # Progreso
        progress_container = ttk.Frame(main_container, style='Main.TFrame')
        progress_container.pack(fill=tk.X, pady=(0, 20))
        self.status_label = ttk.Label(progress_container, text="", style='Status.TLabel')
        self.status_label.pack(anchor=tk.W)
        self.progress = ttk.Progressbar(progress_container, length=600, mode='determinate', style='success.Horizontal.TProgressbar')
        self.progress.pack(fill=tk.X, pady=(8, 0))

        # Boton Crear
        btn_container = ttk.Frame(main_container, style='Main.TFrame')
        btn_container.pack(pady=15)
        self.btn_crear = ttk.Button(btn_container, text="✨ CREAR ESTRUCTURA", command=self.crear_estructura_thread, style='Primary.TButton', width=30)
        self.btn_crear.pack()

        canvas.pack(side="left", fill="both", expand=True)

    def crear_card(self, parent, titulo):
        shadow_frame = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow_frame.pack(fill=tk.X, pady=(0, 18))
        card = tk.Frame(shadow_frame, bg='#ffffff', bd=0)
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

    def crear_campo_seleccion(self, parent, label_text, opciones, default_index=0):
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)
        ttk.Label(field_container, text=label_text, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))
        combo = ttk.Combobox(field_container, font=('Segoe UI', 10), width=48, state='readonly', values=opciones)
        combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        combo.current(default_index)
        return combo

    def crear_campo_maps(self, parent):
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)
        ttk.Label(field_container, text="Link para QR:", style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))
        entry = ttk.Entry(field_container, font=('Segoe UI', 10), width=50)
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        placeholder = "Ej: https://maps.app.goo.gl/..."
        entry.insert(0, placeholder)
        entry.config(foreground='#999999')
        entry.bind('<FocusIn>', lambda e: self.on_focus_in(e, placeholder))
        entry.bind('<FocusOut>', lambda e: self.on_focus_out(e, placeholder))
        entry.placeholder = placeholder

        maps_button = tk.Frame(field_container, bg=self.controller.color_accent, cursor='hand2')
        maps_button.pack(side=tk.LEFT, padx=(8, 0))
        maps_inner = tk.Frame(maps_button, bg='#0b1a33')
        maps_inner.pack(padx=1, pady=1)
        maps_label = tk.Label(maps_inner, text="🌐 Maps", font=('Segoe UI', 9, 'bold'), fg='white', bg='#0b1a33', cursor='hand2', padx=10, pady=5)
        maps_label.pack()
        maps_button.bind('<Button-1>', self.abrir_google_maps)
        maps_label.bind('<Button-1>', self.abrir_google_maps)
        return entry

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

    def abrir_google_maps(self, event=None):
        try:
            direccion = self.obtener_valor(self.entry_direccion)
            localidad = self.obtener_valor(self.entry_localidad)
            if not direccion or not localidad:
                messagebox.showwarning("⚠️ Datos incompletos", "Ingrese Dirección y Localidad.")
                return
            direccion_completa = f"{direccion}, {localidad}, Tucuman, Argentina"
            url = f"https://www.google.com/maps/search/?api=1&query={urllib.parse.quote(direccion_completa)}"
            respuesta = messagebox.askyesnocancel("🗺️ Google Maps", f"¿Copiar link generado?\n\n{url}")
            if respuesta is None: return
            webbrowser.open(url)
            if respuesta:
                self.entry_link.delete(0, tk.END)
                self.entry_link.insert(0, url)
                self.entry_link.config(foreground='#000000')
        except Exception as e:
            messagebox.showerror("Error", str(e))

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
            if not value: raise ValueError(f"Falta campo: {key}")
        return datos

    def crear_estructura_thread(self):
        try:
            datos = self.validar_datos()
            self.btn_crear.config(state='disabled', text="⏳ PROCESANDO...")
            self.progress['value'] = 0
            self.proceso_activo = True

            def ejecutar():
                try:
                    ruta = crear_estructura(datos, lambda v, m: self.controller.root.after(0, lambda: self.actualizar_progreso(v, m)))
                    self.controller.root.after(0, lambda: self.mostrar_exito(ruta))
                except Exception as e:
                    self.controller.root.after(0, lambda: self.mostrar_error(str(e)))
                finally:
                    self.proceso_activo = False
                    self.controller.root.after(0, lambda: self.btn_crear.config(state='normal', text="✨ CREAR ESTRUCTURA"))
            threading.Thread(target=ejecutar, daemon=True).start()
        except ValueError as e:
            messagebox.showerror("Error", str(e))

    def actualizar_progreso(self, valor, mensaje):
        self.progress['value'] = valor
        self.status_label.config(text=mensaje)

    def mostrar_exito(self, ruta):
        self.progress['value'] = 0
        self.status_label.config(text="")
        messagebox.showinfo("✅ Éxito", f"Estructura creada en:\n{ruta}")
        # Limpiar
        for entry in [self.entry_titular, self.entry_dni, self.entry_padron, self.entry_direccion, self.entry_localidad, self.entry_depto, self.entry_link]:
            entry.delete(0, tk.END)
            entry.insert(0, entry.placeholder)
            entry.config(foreground='#999999')
        self.combo_tipo_trabajo.current(0)

    def mostrar_error(self, error):
        self.progress['value'] = 0
        self.status_label.config(text="Error")
        messagebox.showerror("Error", str(e))

class ValidarTrabajosFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, style='Main.TFrame')
        self.controller = controller

        canvas = tk.Canvas(self, bg=controller.color_bg, highlightthickness=0)
        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # Volver
        btn_volver = ttk.Button(main_container, text="⬅ Volver", command=controller.mostrar_menu)
        btn_volver.pack(anchor=tk.W, pady=(0, 10))

        # Header
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(0, 20))
        ttk.Label(header_frame, text="🔍 Validación de Trabajos", style='Title.TLabel').pack()
        ttk.Label(header_frame, text="Revisar documentación y estado", style='Subtitle.TLabel').pack(pady=(8, 0))

        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=20)

        # Selección
        card_sel = self.crear_card(main_container, "📂 Seleccionar Trabajo")
        trabajos = listar_trabajos_existentes()
        self.combo_trabajo = self.crear_combo(card_sel, "Trabajo:", trabajos if trabajos else ["Sin trabajos"])
        self.combo_trabajo.bind('<<ComboboxSelected>>', self.on_trabajo_seleccionado)
        if trabajos: self.combo_trabajo.current(0)

        # Datos
        card_datos = self.crear_card(main_container, "📋 Datos del Trabajo")
        self.lbl_padron = self.crear_readonly(card_datos, "N° de Padrón:")
        self.lbl_titular = self.crear_readonly(card_datos, "Titular:")
        self.lbl_tipo = self.crear_readonly(card_datos, "Tipo de Trabajo:")
        self.lbl_ubicacion = self.crear_readonly(card_datos, "Ubicación:")

        # Checklist
        self.card_checklist = self.crear_card(main_container, "✅ Checklist de Documentación")
        self.checklist_frame = ttk.Frame(self.card_checklist, style='Card.TFrame')
        self.checklist_frame.pack(fill=tk.BOTH, expand=True)

        canvas.pack(side="left", fill="both", expand=True)

        if trabajos: self.actualizar_validacion_trabajo(trabajos[0])

    def crear_card(self, parent, titulo):
        shadow_frame = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow_frame.pack(fill=tk.X, pady=(0, 18))
        card = tk.Frame(shadow_frame, bg='#ffffff', bd=0)
        card.pack(fill=tk.BOTH, padx=2, pady=2)
        card_inner = ttk.Frame(card, style='Card.TFrame', padding="20")
        card_inner.pack(fill=tk.BOTH, expand=True)
        ttk.Label(card_inner, text=titulo, style='SectionTitle.TLabel').pack(anchor=tk.W, pady=(0, 15))
        return card_inner

    def crear_combo(self, parent, label, values):
        container = ttk.Frame(parent, style='Card.TFrame')
        container.pack(fill=tk.X, pady=8)
        ttk.Label(container, text=label, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))
        combo = ttk.Combobox(container, font=('Segoe UI', 10), width=48, state='readonly', values=values)
        combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        return combo

    def crear_readonly(self, parent, label):
        container = ttk.Frame(parent, style='Card.TFrame')
        container.pack(fill=tk.X, pady=8)
        ttk.Label(container, text=label, style='FieldLabel.TLabel', width=18).pack(side=tk.LEFT, padx=(0, 15))
        val_label = ttk.Label(container, text="", font=('Segoe UI', 10, 'bold'), background='#ffffff', foreground=self.controller.color_primary)
        val_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        return val_label

    def on_trabajo_seleccionado(self, event):
        sel = self.combo_trabajo.get()
        if sel and sel != "Sin trabajos":
            self.actualizar_validacion_trabajo(sel)

    def actualizar_validacion_trabajo(self, nombre_trabajo):
        try:
            user_home = os.path.expanduser("~")
            ruta = os.path.join(user_home, "OneDrive", "Trabajos Para hacer", nombre_trabajo)

            datos = leer_datos_memoria_tecnica(ruta)
            if datos:
                self.lbl_padron.config(text=datos.get('padron', 'No encontrado'))
                self.lbl_titular.config(text=datos.get('titular', 'No encontrado'))
                self.lbl_tipo.config(text=datos.get('tipo_trabajo', 'No encontrado'))
                self.lbl_ubicacion.config(text=datos.get('ubicacion', 'No encontrado'))
                tipo_trabajo = datos.get('tipo_trabajo', '')
            else:
                for lbl in [self.lbl_padron, self.lbl_titular, self.lbl_tipo, self.lbl_ubicacion]:
                    lbl.config(text="No se pudo leer")
                tipo_trabajo = ""

            validacion = validar_archivos_trabajo(ruta, tipo_trabajo)
            self.actualizar_checklist(validacion)
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def actualizar_checklist(self, validacion):
        for w in self.checklist_frame.winfo_children(): w.destroy()

        items = [
            ('dwg', 'Archivo DWG (Escala Real)', True),
            ('plano_pdf', 'Plano en PDF', True),
            ('fotos', 'Fotos de Relevamiento', True),
            # Extras
            ('plano_municipalidad', 'Plano Municipalidad', True),
            ('apm', 'Autorización (APM)', True),
            ('memoria_tecnica', 'Memoria Técnica', True),
            ('cuil_cuit', 'CUIL/CUIT', True),
            ('ddjj_fiscal', 'DDJJ Fiscal', True),
            ('ddjj_valuatoria', 'DDJJ Valuatoria', True),
            ('informe_registro', 'Informe Registro Inmob.', True),
            ('plano_final_obra', 'Plano Final de Obra', validacion['plano_final_obra']['visible']),
            ('cartas_documento', 'Cartas Documento', validacion['cartas_documento']['visible']),
            ('declaratoria_herederos', 'Declaratoria Herederos', validacion['declaratoria_herederos']['visible']),
            ('libre_deuda', 'Libre Deuda', True)
        ]

        for key, text, visible in items:
            if not visible: continue
            item = validacion[key]
            found = item['encontrado']
            count = item['cantidad']

            frame = ttk.Frame(self.checklist_frame, style='Card.TFrame')
            frame.pack(fill=tk.X, pady=4)

            icon = "✓" if found else "✗"
            color = self.controller.color_success if found else "#dc3545"

            tk.Label(frame, text=icon, font=('Segoe UI', 14, 'bold'), fg=color, bg='#ffffff', width=2).pack(side=tk.LEFT, padx=(0, 10))

            full_text = text
            if count > 0 and key in ['cuil_cuit', 'ddjj_fiscal', 'ddjj_valuatoria', 'fotos']:
                full_text += f" ({count})"

            tk.Label(frame, text=full_text, font=('Segoe UI', 10), fg='#2c3e50' if found else color, bg='#ffffff', anchor='w').pack(side=tk.LEFT, fill=tk.X, expand=True)

if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()

    def on_splash_complete():
        # Cuando termina el splash, el control lo toma MainApp (que usa root)
        pass

    # SplashScreen cierra y luego MainApp se mostrará
    # Pero SplashScreen necesita una referencia para decirle a MainApp que arranque?
    # No, SplashScreen solo hace deiconify de root. MainApp usa root.

    app = MainApp(root)
    # Ocultar de nuevo porque MainApp constructor hace root visible? No, MainApp configura ventana pero no llama deiconify explicitamente si estaba withdrawn.
    # SplashScreen hace root.deiconify() al final.

    splash = SplashScreen(root, on_splash_complete, duracion=3000)

    root.mainloop()
