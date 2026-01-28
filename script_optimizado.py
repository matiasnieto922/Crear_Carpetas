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

# ---------------------------
# NUEVA SECCIÓN: VALIDACIÓN DE TRABAJOS EXISTENTES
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

        # Extraer datos clave
        datos = {}

        # Patrón para extraer número de padrón
        # Padrón: 279.225
        match_padron = re.search(r'Padr[óo]n[:\s]+(?:N°\s*)?([\d.]+)', texto_completo, re.IGNORECASE)
        if match_padron:
            datos['padron'] = match_padron.group(1).strip()

        # Patrón para extraer titular/poseedor
        # Posesión de: ... / Titular: ... / Titulares: ...
        match_titular = re.search(r'(?:Posesi[óo]n de|Titular|Titulares)[:\s]+(.+?)(?:\n|$|Ubicaci[óo]n)', texto_completo, re.IGNORECASE)
        if match_titular:
            datos['titular'] = match_titular.group(1).strip()

        # Patrón para extraer ubicación (multilinea)
        # Ubicación del Inmueble: ...
        # Intentamos capturar hasta un doble salto de línea (fin de bloque)
        match_ubicacion = re.search(r'Ubicaci[óo]n del Inmueble[:\s]+((?:(?!\n\n)[\s\S])+)', texto_completo, re.IGNORECASE)
        if match_ubicacion:
            datos['ubicacion'] = match_ubicacion.group(1).strip()
        else:
            # Fallback: capturar todo si no hay doble salto
            match_ubicacion = re.search(r'Ubicaci[óo]n del Inmueble[:\s]+([\s\S]+)', texto_completo, re.IGNORECASE)
            if match_ubicacion:
                datos['ubicacion'] = match_ubicacion.group(1).strip()

        # Patrón para extraer tipo de trabajo
        # Plano de: ...
        match_tipo = re.search(r'Plano de[:\s]+(.+?)(?:\n|$|Padr[óo]n)', texto_completo, re.IGNORECASE)
        if match_tipo:
            datos['tipo_trabajo'] = match_tipo.group(1).strip()

        return datos

    except Exception as e:
        print(f"Error leyendo Memoria Técnica: {e}")
        return None

def normalizar_texto(texto):
    """Normaliza texto para comparación: minúsculas, sin acentos, sin espacios extra"""
    import unicodedata
    if not texto:
        return ""
    # Remover acentos
    texto = ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )
    return texto.lower().strip()

def validar_archivos_trabajo(ruta_trabajo, tipo_trabajo=""):
    """
    Valida la existencia de archivos requeridos en el trabajo.
    Retorna un diccionario con el estado de cada ítem.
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

                # Plano PDF (Modificado)
                # Debe contener "plano"
                if file.endswith('.pdf') and 'plano' in file_lower:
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
            # Verificar extensiones de fotos
            exts_fotos = ('.jpg', '.jpeg', '.png', '.bmp', '.tiff', '.webp')
            fotos_validas = [f for f in archivos_fotos if f.lower().endswith(exts_fotos)]

            if fotos_validas:
                validacion['fotos']['encontrado'] = True
                validacion['fotos']['cantidad'] = len(fotos_validas)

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
# Función principal de creación de estructura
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
# Pantalla de Bienvenida (Splash Screen)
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

        # Cargar y mostrar logo
        logo_cargado = False
        try:
            # Intentar diferentes rutas posibles del logo
            rutas_logo = [
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo.png",
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo con eslogan.png",
                r"C:\Users\matia\OneDrive\Mi legajo\RMNG Topografia Legal\Inkscape\Logo sin eslogan.png"
            ]

            print("\n=== Buscando logo de la empresa ===")
            for logo_path in rutas_logo:
                print(f"Verificando: {logo_path}")
                if os.path.exists(logo_path):
                    print(f"✓ Logo encontrado en: {logo_path}")
                    logo_image = Image.open(logo_path)

                    # Convertir el logo a RGBA si no lo está
                    logo_image = logo_image.convert("RGBA")

                    # Obtener datos de píxeles
                    pixels = logo_image.load()
                    width, height = logo_image.size

                    # Color original del logo (azul oscuro) - con tolerancia
                    color_original = (11, 26, 51)  # #0b1a33
                    color_nuevo = (255, 255, 255)  # Blanco

                    # Reemplazar el color azul oscuro por blanco
                    print("Convirtiendo color del logo a blanco...")
                    for y in range(height):
                        for x in range(width):
                            r, g, b, a = pixels[x, y]
                            # Si el píxel es similar al color original y no es transparente
                            if a > 0:  # Solo modificar píxeles no transparentes
                                # Calcular diferencia de color (con tolerancia de ±30)
                                if (abs(r - color_original[0]) <= 30 and
                                    abs(g - color_original[1]) <= 30 and
                                    abs(b - color_original[2]) <= 30):
                                    pixels[x, y] = (*color_nuevo, a)

                    # Redimensionar logo manteniendo aspecto
                    logo_image.thumbnail((450, 450), Image.Resampling.LANCZOS)
                    logo_photo = ImageTk.PhotoImage(logo_image)

                    logo_label = tk.Label(main_frame, image=logo_photo, bg='#0b1a33')
                    logo_label.image = logo_photo  # Mantener referencia
                    logo_label.pack(pady=(20, 30))
                    logo_cargado = True
                    print("✓ Logo convertido y cargado exitosamente")
                    break
                else:
                    print(f"✗ No existe")

            if not logo_cargado:
                print("\n⚠️ ADVERTENCIA: No se encontró ningún logo en las rutas especificadas")
                print("Se mostrará un placeholder")
                # Mostrar placeholder con círculo
                canvas_logo = tk.Canvas(main_frame, width=200, height=200,
                                       bg='#0b1a33', highlightthickness=0)
                canvas_logo.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
                canvas_logo.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
                canvas_logo.pack(pady=(20, 30))

        except Exception as e:
            print(f"\n❌ Error cargando logo: {e}")
            import traceback
            traceback.print_exc()
            # Placeholder mejorado en caso de error
            canvas_logo = tk.Canvas(main_frame, width=200, height=200,
                                   bg='#0b1a33', highlightthickness=0)
            canvas_logo.create_oval(50, 50, 150, 150, fill='#1e3a5f', outline='#4a9eff', width=3)
            canvas_logo.create_text(100, 100, text="📐", font=('Arial', 60), fill='white')
            canvas_logo.pack(pady=(20, 30))

        # Nombre de la empresa
        try:
            empresa_label = tk.Label(main_frame,
                                    text="RMNG TOPOGRAFÍA LEGAL",
                                    font=('Montserrat', 32, 'bold'),
                                    bg='#0b1a33',
                                    fg='#e8eef5')  # Blanco puro para máximo contraste
        except:
            # Si Montserrat no está disponible, usar Segoe UI
            empresa_label = tk.Label(main_frame,
                                    text="RMNG TOPOGRAFÍA LEGAL",
                                    font=('Segoe UI', 28, 'bold'),
                                    bg='#0b1a33',
                                    fg='#ffffff')  # Blanco puro
        empresa_label.pack(pady=(0, 15))

        # Eslogan
        try:
            eslogan_label = tk.Label(main_frame,
                                    text="Medimos con precisión, proyectamos con confianza",
                                    font=('Montserrat', 13),
                                    bg='#0b1a33',
                                    fg='#e8eef5')  # Casi blanco para mejor contraste
        except:
            eslogan_label = tk.Label(main_frame,
                                    text="Medimos con precisión, proyectamos con confianza",
                                    font=('Segoe UI', 12),
                                    bg='#0b1a33',
                                    fg='#e8eef5')  # Casi blanco para mejor contraste
        eslogan_label.pack(pady=(0, 30))

        # Línea decorativa
        linea = tk.Frame(main_frame, height=2, bg='#2d5f8d', bd=0)
        linea.pack(fill='x', pady=(10, 20))

        # Barra de progreso sutil
        progress_frame = tk.Frame(main_frame, bg='#0b1a33')
        progress_frame.pack(fill='x', pady=(0, 10))

        self.progress_bar = ttk.Progressbar(progress_frame,
                                           length=400,
                                           mode='indeterminate',
                                           style='Splash.Horizontal.TProgressbar')
        self.progress_bar.pack()

        # Estilo para la barra de progreso
        style = ttk.Style()
        style.configure('Splash.Horizontal.TProgressbar',
                       background='#4a9eff',
                       troughcolor='#1e3a5f',
                       borderwidth=0,
                       thickness=3)

        # Texto de carga
        loading_label = tk.Label(main_frame,
                                text="Iniciando sistema...",
                                font=('Segoe UI', 11, 'italic'),
                                bg='#0b1a33',
                                fg='#9db4cc')  # Color más claro para mejor legibilidad
        loading_label.pack(pady=(10, 0))

        # Iniciar animación de la barra
        self.progress_bar.start(10)

        # Centrar en pantalla
        self.splash.update_idletasks()

        # Programar cierre y abrir aplicación principal
        self.splash.after(self.duracion, self.cerrar_splash)

    def cerrar_splash(self):
        """Cierra el splash y muestra la aplicación principal"""
        self.progress_bar.stop()
        self.splash.destroy()
        self.root.deiconify()  # Mostrar ventana principal

# ---------------------------
# Interfaz gráfica profesional con Tkinter
# ---------------------------
class CrearEstructuraFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller

        # Colores profesionales (usando el azul corporativo)
        self.color_primary = "#0b1a33"          # Azul corporativo
        self.color_secondary = "#1e3a5f"        # Azul oscuro profesional
        self.color_accent = "#4a9eff"           # Azul brillante
        self.color_success = "#28a745"          # Verde
        self.color_bg = "#f8f9fa"               # Gris muy claro
        self.color_card = "#ffffff"             # Blanco
        self.color_text = "#2c3e50"             # Gris oscuro
        self.color_text_light = "#6c757d"       # Gris medio

        # Variable para controlar procesos
        self.proceso_activo = False

        # Crear interfaz
        self.crear_interfaz()

    def crear_interfaz(self):
        """Crea la interfaz principal de la aplicación"""

        # Botón Volver (Flotante o fijo arriba)
        btn_volver = ttk.Button(self, text="⬅ Volver al Menú",
                               command=lambda: self.controller.show_frame("MainMenu"))
        btn_volver.pack(anchor="nw", padx=10, pady=10)

        # Canvas con scrollbar
        canvas = tk.Canvas(self, bg=self.color_bg, highlightthickness=0)
        #scrollbar = ttk.Scrollbar(self.root, orient="vertical", command=canvas.yview)

        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        #canvas.configure(yscrollcommand=scrollbar.set)

        # Main container
        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # === HEADER ===
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(0, 20))

        title = ttk.Label(header_frame,
                         text="📁 Generador de Estructura de Trabajos",
                         style='Title.TLabel')
        title.pack()

        subtitle = ttk.Label(header_frame,
                            text="Sistema de organización para trabajos de RMNG Topografía Legal",
                            style='Subtitle.TLabel')
        subtitle.pack(pady=(8, 0))

        fecha_label = ttk.Label(header_frame,
                               text=f"📅 {dia_hoy} de {mes} de {año}",
                               style='Status.TLabel')
        fecha_label.pack(pady=(10, 0))

        # Separador
        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=20)

        # === SECCIÓN 1: DATOS DEL TITULAR ===
        card1 = self.crear_card(main_container, "👤 Datos del Titular")

        self.entry_titular = self.crear_campo(card1, 0, "Nombre Completo:", "Ej: Juan Pérez")
        self.entry_dni = self.crear_campo(card1, 1, "D.N.I.:", "Ej: 38.520.032")

        # === SECCIÓN 2: DATOS DE LA PARCELA ===
        card2 = self.crear_card(main_container, "📍 Datos de la Parcela")

        tipos_trabajo = [
            "Mensura",
            "Mensura para inscripción de Hijuela",
            "Mensura para Juicio de Prescripción Adquisitiva",
            "Mensura y División",
            "Mensura y Unificación",
            "Mensura, Unificación y División",
            "Mensura para afectación al régimen de Propiedad Horizontal",
            "Informe de Verificación",
            "División en base a Plano"
        ]
        self.combo_tipo_trabajo = self.crear_campo_seleccion(card2, 0, "Tipo de Trabajo:", tipos_trabajo, 0)
        self.entry_padron = self.crear_campo(card2, 1, "N° de Padrón:", "Ej: 179.504")
        self.entry_direccion = self.crear_campo(card2, 2, "Dirección:", "Ej: Avda. 20 de Junio N° 30")
        self.entry_localidad = self.crear_campo(card2, 3, "Localidad:", "Ej: Concepción")
        self.entry_depto = self.crear_campo(card2, 4, "Departamento:", "Ej: Rio Chico")
        #self.entry_link = self.crear_campo(card2, 4, "Link para QR:", "Ej: https://maps.app.goo.gl/...")

        # Campo Link para QR con botón auxiliar
        field_container = ttk.Frame(card2, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)

        # Label
        label = ttk.Label(field_container,
                        text="Link para QR:",
                        style='FieldLabel.TLabel',
                        width=18)
        label.pack(side=tk.LEFT, padx=(0, 15))

        # Entry (mantiene la funcionalidad original)
        self.entry_link = ttk.Entry(field_container,
                                    font=('Segoe UI', 10),
                                    width=50)
        self.entry_link.pack(side=tk.LEFT, fill=tk.X, expand=True)
        placeholder = "Ej: https://maps.app.goo.gl/..."
        self.entry_link.insert(0, placeholder)
        self.entry_link.config(foreground='#999999')

        # Eventos placeholder
        self.entry_link.bind('<FocusIn>', lambda e: self.on_focus_in(e, placeholder))
        self.entry_link.bind('<FocusOut>', lambda e: self.on_focus_out(e, placeholder))
        self.entry_link.placeholder = placeholder

        # Botón profesional para Google Maps
        maps_button = tk.Frame(field_container, bg=self.color_accent, cursor='hand2')
        maps_button.pack(side=tk.LEFT, padx=(8, 0))

        maps_inner = tk.Frame(maps_button, bg='#0b1a33')
        maps_inner.pack(padx=1, pady=1)

        maps_label = tk.Label(maps_inner,
                            text="🌐 Maps",
                            font=('Segoe UI', 9, 'bold'),
                            fg='white',
                            bg='#0b1a33',
                            cursor='hand2',
                            padx=10,
                            pady=5)
        maps_label.pack()

        # Eventos
        maps_button.bind('<Button-1>', self.abrir_google_maps)
        maps_label.bind('<Button-1>', self.abrir_google_maps)

        # Tooltip
        self.crear_tooltip(maps_button, "Buscar ubicación en Google Maps")

        # Efecto hover
        def on_enter(e):
            maps_button.config(bg='#218838')
            maps_inner.config(bg='#218838')
            maps_label.config(bg='#218838')

        def on_leave(e):
            maps_button.config(bg='#0b1a33')
            maps_inner.config(bg='#0b1a33')
            maps_label.config(bg='#0b1a33')

        maps_button.bind('<Enter>', on_enter)
        maps_label.bind('<Enter>', on_enter)
        maps_button.bind('<Leave>', on_leave)
        maps_label.bind('<Leave>', on_leave)

        # ========= FIN Botón Google Maps ============= #

        # Separador
        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=25)

        # === BARRA DE PROGRESO ===
        progress_container = ttk.Frame(main_container, style='Main.TFrame')
        progress_container.pack(fill=tk.X, pady=(0, 20))

        self.status_label = ttk.Label(progress_container,
                                      text="",
                                      style='Status.TLabel')
        self.status_label.pack(anchor=tk.W)

        self.progress = ttk.Progressbar(progress_container,
                                        length=600,
                                        mode='determinate',
                                        style='success.Horizontal.TProgressbar')
        self.progress.pack(fill=tk.X, pady=(8, 0))

        # === BOTÓN DE CREAR ===
        btn_container = ttk.Frame(main_container, style='Main.TFrame')
        btn_container.pack(pady=15)

        self.btn_crear = ttk.Button(btn_container,
                                    text="✨ CREAR ESTRUCTURA",
                                    command=self.crear_estructura_thread,
                                    style='Primary.TButton',
                                    width=30)
        self.btn_crear.pack()

        # Guardar referencia al main_container para uso posterior
        self.main_container = main_container

        # Empaquetar canvas y scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        #scrollbar.pack(side="right", fill="y")

        # Bind mouse wheel
        #canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

    def crear_card(self, parent, titulo):
        """Crea una tarjeta (card) con sombra para agrupar campos"""
        # Frame exterior para simular sombra
        shadow_frame = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow_frame.pack(fill=tk.X, pady=(0, 18))

        # Card principal
        card = tk.Frame(shadow_frame, bg=self.color_card, bd=0)
        card.pack(fill=tk.BOTH, padx=2, pady=2)

        # Padding interno
        card_inner = ttk.Frame(card, style='Card.TFrame', padding="20")
        card_inner.pack(fill=tk.BOTH, expand=True)

        # Título de la sección
        section_title = ttk.Label(card_inner,
                                  text=titulo,
                                  style='SectionTitle.TLabel')
        section_title.pack(anchor=tk.W, pady=(0, 15))

        return card_inner

    def crear_campo(self, parent, row, label_text, placeholder):
        """Crea un campo de entrada con su etiqueta"""
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)

        # Label
        label = ttk.Label(field_container,
                         text=label_text,
                         style='FieldLabel.TLabel',
                         width=18)
        label.pack(side=tk.LEFT, padx=(0, 15))

        # Entry
        entry = ttk.Entry(field_container,
                         font=('Segoe UI', 10),
                         width=50)
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        entry.insert(0, placeholder)
        entry.config(foreground='#999999')

        # Eventos placeholder
        entry.bind('<FocusIn>', lambda e: self.on_focus_in(e, placeholder))
        entry.bind('<FocusOut>', lambda e: self.on_focus_out(e, placeholder))

        # Guardar placeholder como atributo
        entry.placeholder = placeholder

        return entry

    def crear_campo_seleccion(self, parent, row, label_text, opciones, default_index=0):
        """Crea un campo de selección (combobox) con su etiqueta"""
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)

        # Label
        label = ttk.Label(field_container,
                        text=label_text,
                        style='FieldLabel.TLabel',
                        width=18)
        label.pack(side=tk.LEFT, padx=(0, 15))

        # Combobox
        combo = ttk.Combobox(field_container,
                            font=('Segoe UI', 10),
                            width=48,
                            state='readonly',  # Solo lectura, no permite escritura manual
                            values=opciones)
        combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        combo.current(default_index)  # Seleccionar opción por defecto

        return combo

    def on_focus_in(self, event, placeholder):
        """Maneja el focus in del entry"""
        widget = event.widget
        if widget.get() == placeholder:
            widget.delete(0, tk.END)
            widget.config(foreground='#000000')

    def on_focus_out(self, event, placeholder):
        """Maneja el focus out del entry"""
        widget = event.widget
        if not widget.get():
            widget.insert(0, placeholder)
            widget.config(foreground='#999999')

    def obtener_valor(self, entry):
        """Obtiene el valor de un entry, excluyendo el placeholder"""
        valor = entry.get().strip()
        return valor if valor != entry.placeholder else ''

    def validar_datos(self):
        """Valida que todos los campos estén completos"""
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

        nombres = {
            'tipo_trabajo': 'Tipo de Trabajo',
            'titular': 'Nombre Completo',
            'dni': 'D.N.I.',
            'padron': 'N° de Padrón',
            'ubicacion': 'Dirección',
            'localidad': 'Localidad',
            'depto': 'Departamento',
            'link': 'Link para QR'
        }

        for key, value in datos.items():
            if not value:
                raise ValueError(f"El campo '{nombres[key]}' no puede estar vacío")

        return datos

    def actualizar_progreso(self, valor, mensaje=""):
        """Actualiza la barra de progreso y el mensaje de estado"""
        def _update():
            self.progress['value'] = valor
            self.status_label.config(text=mensaje)
        self.after(0, _update)

    def crear_estructura_thread(self):
        """Ejecuta la creación en un hilo separado"""
        try:
            datos = self.validar_datos()

            self.btn_crear.config(state='disabled', text="⏳ PROCESANDO...")
            self.progress['value'] = 0
            self.proceso_activo = True

            def ejecutar():
                try:
                    ruta = crear_estructura(datos, self.actualizar_progreso)
                    self.after(0, lambda: self.mostrar_exito(ruta))
                except Exception as e:
                    self.after(0, lambda: self.mostrar_error(str(e)))
                finally:
                    self.proceso_activo = False
                    self.after(0, lambda: self.btn_crear.config(
                        state='normal', text="✨ CREAR ESTRUCTURA"))

            thread = threading.Thread(target=ejecutar)
            thread.daemon = True
            thread.start()

        except ValueError as e:
            messagebox.showerror("❌ Error de Validación", str(e))

    def mostrar_exito(self, ruta):
        """Muestra mensaje de éxito"""
        self.progress['value'] = 0
        self.status_label.config(text="")

        messagebox.showinfo("✅ Éxito",
                           f"Estructura creada exitosamente en:\n\n{ruta}\n\n"
                           f"¡El trabajo está listo para comenzar!")

        # Limpiar campos
        for entry in [self.entry_titular, self.entry_dni, self.entry_padron,
                    self.entry_direccion, self.entry_localidad, self.entry_depto, self.entry_link]:
            entry.delete(0, tk.END)
            entry.insert(0, entry.placeholder)
            entry.config(foreground='#999999')

        # Resetear combobox
        self.combo_tipo_trabajo.current(0)
        # Resetear link label
        self.link_label.config(text="🔗 Generar ubicación en Google Maps")

    def mostrar_error(self, error):
        """Muestra mensaje de error"""
        self.progress['value'] = 0
        self.status_label.config(text="❌ Error en el proceso")
        messagebox.showerror("❌ Error", f"Ocurrió un error:\n\n{error}")

    def cerrar_aplicacion(self):
        """Cierra la aplicación de forma segura"""
        if self.proceso_activo:
            respuesta = messagebox.askyesno(
                "⚠️ Proceso en ejecución",
                "Hay un proceso en ejecución.\n¿Está seguro que desea cerrar la aplicación?"
            )
            if not respuesta:
                return

        self.controller.quit()

    #Generar la URL Automatica
    def generar_url_google_maps(self):
        """Genera la URL de Google Maps con la dirección ingresada"""
        direccion = self.obtener_valor(self.entry_direccion)
        localidad = self.obtener_valor(self.entry_localidad)
        provincia = "Tucuman"

        # Construir la dirección completa
        direccion_completa = f"{direccion}, {localidad}, {provincia}, Argentina"

        # Codificar la dirección para URL
        direccion_encoded = urllib.parse.quote(direccion_completa)

        # Generar URL de Google Maps
        url = f"https://www.google.com/maps/search/?api=1&query={direccion_encoded}"

        return url

    def abrir_google_maps(self, event=None):
        """Abre Google Maps con la dirección ingresada"""
        try:
            # Validar que haya dirección y localidad
            direccion = self.obtener_valor(self.entry_direccion)
            localidad = self.obtener_valor(self.entry_localidad)

            if not direccion or not localidad:
                messagebox.showwarning("⚠️ Datos incompletos",
                                    "Por favor, ingrese al menos la Dirección y Localidad para buscar en Maps")
                return

            # Generar URL
            url = self.generar_url_google_maps()

            # Preguntar si quiere autocompletar el campo
            respuesta = messagebox.askyesnocancel(
                "🗺️ Google Maps",
                f"Se va a abrir Google Maps con:\n{direccion}, {localidad}, Tucumán\n\n"
                "¿Desea copiar el link generado al campo?\n\n"
                "• Sí: Abrir Maps y copiar link\n"
                "• No: Solo abrir Maps\n"
                "• Cancelar: No hacer nada"
            )

            if respuesta is None:  # Cancelar
                return

            # Abrir Google Maps
            webbrowser.open(url)

            # Si eligió "Sí", autocompletar el campo
            if respuesta:
                self.entry_link.delete(0, tk.END)
                self.entry_link.insert(0, url)
                self.entry_link.config(foreground='#000000')

        except Exception as e:
            messagebox.showerror("❌ Error", f"No se pudo abrir Google Maps:\n{e}")

    def crear_tooltip(self, widget, texto):
        """Crea un tooltip para mostrar información al pasar el mouse"""
        def mostrar_tooltip(event):
            tooltip = tk.Toplevel()
            tooltip.wm_overrideredirect(True)
            tooltip.wm_geometry(f"+{event.x_root+10}+{event.y_root+10}")

            label = tk.Label(tooltip,
                            text=texto,
                            background="#333333",
                            foreground="white",
                            relief='solid',
                            borderwidth=1,
                            font=('Segoe UI', 9),
                            padx=8,
                            pady=4)
            label.pack()

            widget.tooltip = tooltip

        def ocultar_tooltip(event):
            if hasattr(widget, 'tooltip'):
                widget.tooltip.destroy()
                delattr(widget, 'tooltip')

        widget.bind('<Enter>', mostrar_tooltip)
        widget.bind('<Leave>', ocultar_tooltip)

# ---------------------------
# Ventana de Validación de Documentación
# ---------------------------
class ValidarTrabajosFrame(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller

        # Usar los mismos colores que la aplicación principal
        self.color_primary = "#0b1a33"
        self.color_secondary = "#1e3a5f"
        self.color_accent = "#4a9eff"
        self.color_success = "#28a745"
        self.color_bg = "#f8f9fa"
        self.color_card = "#ffffff"
        self.color_text = "#2c3e50"
        self.color_text_light = "#6c757d"

        # Crear interfaz
        self.crear_interfaz()

    def crear_interfaz(self):
        """Crea la interfaz de la ventana de validación"""

        # Botón Volver
        btn_volver = ttk.Button(self, text="⬅ Volver al Menú",
                               command=lambda: self.controller.show_frame("MainMenu"))
        btn_volver.pack(anchor="nw", padx=10, pady=10)

        # Canvas con scrollbar (igual que la ventana principal)
        canvas = tk.Canvas(self, bg=self.color_bg, highlightthickness=0)

        scrollable_frame = ttk.Frame(canvas, style='Main.TFrame')
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        # Main container
        main_container = ttk.Frame(scrollable_frame, style='Main.TFrame', padding="30")
        main_container.pack(fill=tk.BOTH, expand=True)

        # === HEADER ===
        header_frame = ttk.Frame(main_container, style='Main.TFrame')
        header_frame.pack(fill=tk.X, pady=(0, 20))

        title = ttk.Label(header_frame,
                         text="🔍 Validación de Trabajos Existentes",
                         style='Title.TLabel')
        title.pack()

        subtitle = ttk.Label(header_frame,
                            text="Seleccione un trabajo para revisar su estado de completitud",
                            style='Subtitle.TLabel')
        subtitle.pack(pady=(8, 0))

        # Separador
        ttk.Separator(main_container, orient='horizontal').pack(fill=tk.X, pady=20)

        # === SECCIÓN DE SELECCIÓN ===
        card_seleccion = self.crear_card(main_container, "📂 Seleccionar Trabajo")

        field_container = ttk.Frame(card_seleccion, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)

        label_trabajo = ttk.Label(field_container,
                                text="Trabajo:",
                                style='FieldLabel.TLabel',
                                width=18)
        label_trabajo.pack(side=tk.LEFT, padx=(0, 15))

        trabajos_lista = listar_trabajos_existentes()
        self.combo_trabajo = ttk.Combobox(field_container,
                                        font=('Segoe UI', 10),
                                        width=48,
                                        state='readonly',
                                        values=trabajos_lista if trabajos_lista else ["No hay trabajos disponibles"])
        self.combo_trabajo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        if trabajos_lista:
            self.combo_trabajo.current(0)

        self.combo_trabajo.bind('<<ComboboxSelected>>', self.on_trabajo_seleccionado)

        # === SECCIÓN DE DATOS ===
        card_datos = self.crear_card(main_container, "📋 Datos del Trabajo Seleccionado")

        self.label_padron_titulo, self.label_padron_val = self.crear_campo_readonly(card_datos, "N° de Padrón:", "")
        self.label_titular_titulo, self.label_titular_val = self.crear_campo_readonly(card_datos, "Titular:", "")
        self.label_tipo_titulo, self.label_tipo_val = self.crear_campo_readonly(card_datos, "Tipo de Trabajo:", "")
        self.label_ubicacion_titulo, self.label_ubicacion_val = self.crear_campo_readonly(card_datos, "Ubicación:", "")

        # === SECCIÓN DE CHECKLIST ===
        self.card_checklist = self.crear_card(main_container, "✅ Checklist de Documentación")

        self.checklist_frame = ttk.Frame(self.card_checklist, style='Card.TFrame')
        self.checklist_frame.pack(fill=tk.BOTH, expand=True)

        # Empaquetar canvas
        canvas.pack(side="left", fill="both", expand=True)

        # Inicializar con el primer trabajo si existe
        if trabajos_lista:
            self.actualizar_validacion_trabajo(trabajos_lista[0])

    def crear_card(self, parent, titulo):
        """Crea una tarjeta (card) con sombra"""
        shadow_frame = tk.Frame(parent, bg='#dee2e6', bd=0)
        shadow_frame.pack(fill=tk.X, pady=(0, 18))

        card = tk.Frame(shadow_frame, bg=self.color_card, bd=0)
        card.pack(fill=tk.BOTH, padx=2, pady=2)

        card_inner = ttk.Frame(card, style='Card.TFrame', padding="20")
        card_inner.pack(fill=tk.BOTH, expand=True)

        section_title = ttk.Label(card_inner,
                                  text=titulo,
                                  style='SectionTitle.TLabel')
        section_title.pack(anchor=tk.W, pady=(0, 15))

        return card_inner

    def crear_campo_readonly(self, parent, label_text, valor_inicial):
        """Crea un campo de solo lectura para mostrar datos"""
        field_container = ttk.Frame(parent, style='Card.TFrame')
        field_container.pack(fill=tk.X, pady=8)

        label = ttk.Label(field_container,
                        text=label_text,
                        style='FieldLabel.TLabel',
                        width=18)
        label.pack(side=tk.LEFT, padx=(0, 15))

        valor_label = ttk.Label(field_container,
                            text=valor_inicial,
                            font=('Segoe UI', 10, 'bold'),
                            background=self.color_card,
                            foreground=self.color_primary)
        valor_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        return label, valor_label

    def on_trabajo_seleccionado(self, event):
        """Callback cuando se selecciona un trabajo"""
        trabajo_seleccionado = self.combo_trabajo.get()
        if trabajo_seleccionado and trabajo_seleccionado != "No hay trabajos disponibles":
            self.actualizar_validacion_trabajo(trabajo_seleccionado)

    def actualizar_validacion_trabajo(self, nombre_trabajo):
        """Actualiza los datos y checklist del trabajo seleccionado"""
        try:
            user_home = os.path.expanduser("~")
            base_folder_trabajos = os.path.join(user_home, "OneDrive", "Trabajos Para hacer")
            ruta_trabajo = os.path.join(base_folder_trabajos, nombre_trabajo)

            # Leer datos de Memoria Técnica
            datos = leer_datos_memoria_tecnica(ruta_trabajo)

            if datos:
                self.label_padron_val.config(text=datos.get('padron', 'No encontrado'))

                tipo_trabajo = datos.get('tipo_trabajo', '')
                tipo_normalizado = normalizar_texto(tipo_trabajo)

                # Cambiar etiqueta de "Titular" a "Poseedor" si es Prescripción
                if 'prescripcion' in tipo_normalizado:
                    self.label_titular_titulo.config(text="Poseedor:")
                else:
                    self.label_titular_titulo.config(text="Titular:")

                self.label_titular_val.config(text=datos.get('titular', 'No encontrado'))
                self.label_tipo_val.config(text=tipo_trabajo)
                self.label_ubicacion_val.config(text=datos.get('ubicacion', 'No encontrado'))
            else:
                self.label_padron_val.config(text='No se pudo leer')
                self.label_titular_titulo.config(text="Titular:")
                self.label_titular_val.config(text='No se pudo leer')
                self.label_tipo_val.config(text='No se pudo leer')
                self.label_ubicacion_val.config(text='No se pudo leer')
                tipo_trabajo = ''

            # Validar archivos
            validacion = validar_archivos_trabajo(ruta_trabajo, tipo_trabajo)

            # Actualizar checklist
            self.actualizar_checklist(validacion)

        except Exception as e:
            print(f"Error actualizando validación: {e}")
            messagebox.showerror("Error", f"No se pudo validar el trabajo:\n{e}")

    def actualizar_checklist(self, validacion):
        """Actualiza visualmente el checklist"""
        # Limpiar checklist anterior
        for widget in self.checklist_frame.winfo_children():
            widget.destroy()

        # Definición de ítems a validar
        items_checklist = [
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

        # Crear ítems del checklist
        for key, texto, visible in items_checklist:
            if not visible:
                continue

            item = validacion[key]
            encontrado = item['encontrado']
            cantidad = item['cantidad']

            # Frame para cada ítem
            item_frame = ttk.Frame(self.checklist_frame, style='Card.TFrame')
            item_frame.pack(fill=tk.X, pady=4)

            # Ícono de estado
            if encontrado:
                icono = "✓"
                color_icono = self.color_success
            else:
                icono = "✗"
                color_icono = "#dc3545"

            icono_label = tk.Label(item_frame,
                                text=icono,
                                font=('Segoe UI', 14, 'bold'),
                                fg=color_icono,
                                bg=self.color_card,
                                width=2)
            icono_label.pack(side=tk.LEFT, padx=(0, 10))

            # Texto del ítem
            texto_completo = texto
            if cantidad > 0 and key in ['cuil_cuit', 'ddjj_fiscal', 'ddjj_valuatoria', 'fotos']:
                texto_completo += f" ({cantidad})"

            texto_label = tk.Label(item_frame,
                                text=texto_completo,
                                font=('Segoe UI', 10),
                                fg=self.color_text if encontrado else color_icono,
                                bg=self.color_card,
                                anchor='w')
            texto_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

class MainMenu(ttk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller

        # Frame central para los botones
        center_frame = ttk.Frame(self, style='Main.TFrame')
        center_frame.place(relx=0.5, rely=0.5, anchor="center")

        # Título
        lbl_titulo = ttk.Label(center_frame,
                              text="Topografía Legal",
                              font=('Segoe UI', 24, 'bold'),
                              foreground="#0b1a33")
        lbl_titulo.pack(pady=(0, 40))

        # Botón Crear Estructura
        btn_crear = ttk.Button(center_frame,
                              text="✨ CREAR ESTRUCTURA",
                              command=lambda: controller.show_frame("CrearEstructuraFrame"),
                              style='Primary.TButton',
                              width=30)
        btn_crear.pack(pady=20)

        # Botón Validar Trabajos
        btn_validar = ttk.Button(center_frame,
                                text="🔍 VALIDAR TRABAJOS",
                                command=lambda: controller.show_frame("ValidarTrabajosFrame"),
                                style='Primary.TButton',
                                width=30)
        btn_validar.pack(pady=20)

        # Botón Salir
        btn_salir = ttk.Button(center_frame,
                                text="SALIR",
                                command=controller.quit,
                                width=20)
        btn_salir.pack(pady=40)

class MainApp(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("RMNG Topografía Legal")

        self.update_idletasks()
        ancho_ventana = 650
        alto_ventana = 915
        ancho_pantalla = self.winfo_screenwidth()
        alto_pantalla = self.winfo_screenheight()
        x = (ancho_pantalla - ancho_ventana) // 2
        y = (alto_pantalla - alto_ventana) // 2
        self.geometry(f"{ancho_ventana}x{alto_ventana}+{x}+{y}")
        self.minsize(700, 700)

        self.protocol("WM_DELETE_WINDOW", self.quit)

        # Configurar colores y estilos globales
        self.color_bg = "#f8f9fa"
        self.configure(bg=self.color_bg)
        self.configurar_estilos()

        # Container para los frames
        self.container = ttk.Frame(self)
        self.container.pack(side="top", fill="both", expand=True)
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)

        self.frames = {}

        # Inicializar frames
        for F in (MainMenu, CrearEstructuraFrame, ValidarTrabajosFrame):
            page_name = F.__name__
            frame = F(parent=self.container, controller=self)
            self.frames[page_name] = frame
            frame.grid(row=0, column=0, sticky="nsew")

        self.show_frame("MainMenu")

    def show_frame(self, page_name):
        frame = self.frames[page_name]
        frame.tkraise()

    def configurar_estilos(self):
        """Configura los estilos personalizados de la aplicación"""
        style = ttk.Style()
        style.theme_use('clam')

        # Definir colores
        color_primary = "#0b1a33"
        color_secondary = "#1e3a5f"
        color_accent = "#4a9eff"
        color_success = "#28a745"
        color_bg = "#f8f9fa"
        color_card = "#ffffff"
        color_text = "#2c3e50"
        color_text_light = "#6c757d"

        # Estilo para el frame principal
        style.configure('Main.TFrame', background=color_bg)

        # Estilo para cards
        style.configure('Card.TFrame', background=color_card, relief='flat')

        # Estilos de labels
        style.configure('Title.TLabel',
                       background=color_bg,
                       foreground=color_primary,
                       font=('Segoe UI', 24, 'bold'))

        style.configure('Subtitle.TLabel',
                       background=color_bg,
                       foreground=color_text_light,
                       font=('Segoe UI', 11))

        style.configure('SectionTitle.TLabel',
                       background=color_card,
                       foreground=color_primary,
                       font=('Segoe UI', 12, 'bold'))

        style.configure('FieldLabel.TLabel',
                       background=color_card,
                       foreground=color_text,
                       font=('Segoe UI', 10))

        style.configure('Status.TLabel',
                       background=color_bg,
                       foreground=color_text_light,
                       font=('Segoe UI', 9, 'italic'))

        # Estilo para entries
        style.configure('Custom.TEntry',
                       fieldbackground='white',
                       background='white',
                       borderwidth=1,
                       relief='solid')

        # Estilo para el botón principal
        style.configure('Primary.TButton',
                       background=color_success,
                       foreground='white',
                       font=('Segoe UI', 12, 'bold'),
                       borderwidth=0,
                       padding=(20, 12))

        style.map('Primary.TButton',
                 background=[('active', '#218838'), ('disabled', '#6c757d')])

if __name__ == "__main__":
    # Inicialización para splash screen
    # Creamos la app, la ocultamos, mostramos splash
    app = MainApp()
    app.withdraw()
    splash = SplashScreen(app, duracion=3000)
    app.mainloop()
    sys.exit(0)
