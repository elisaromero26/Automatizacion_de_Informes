import os
import sys
import logging
import threading
import re
import json
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor
from typing import Optional, Any, Dict

# try-except para imports opcionales o problemáticos en ciertos entornos
try:
    import pythoncom # type: ignore
    import win32com.client # type: ignore
except ImportError:
    pythoncom = None # type: ignore
    win32com = None # type: ignore

# Third party imports
from docx import Document # type: ignore
from docx.enum.text import WD_ALIGN_PARAGRAPH # type: ignore
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT # type: ignore
from docx.shared import Pt, Inches # type: ignore
from docx.oxml.shared import OxmlElement, qn # type: ignore
from docx.oxml.text.paragraph import CT_P # type: ignore
from docx.oxml.table import CT_Tbl # type: ignore
from docx.text.paragraph import Paragraph # type: ignore

# Local imports
from core.config import APP_DIR, RESOURCES_DIR, LOGS_DIR, OUTPUT_PATH
from core.database import conectar_bd, obtener_nombre_tecnico
from core.ai_service import generar_texto_ia

# Configurar logging usando config centralizada
logger = logging.getLogger(__name__)

def configurar_formato(para: Any, **kwargs: Any) -> None:
    """
    Configura el formato de un párrafo de forma limpia y compacta.
    Ayuda a eliminar las advertencias del linter y reduce la repetición de código.
    """
    try:
        f = para.paragraph_format
        if 'space_before' in kwargs: f.space_before = Pt(kwargs['space_before']) if isinstance(kwargs['space_before'], (int, float)) else kwargs['space_before']
        if 'space_after' in kwargs: f.space_after = Pt(kwargs['space_after']) if isinstance(kwargs['space_after'], (int, float)) else kwargs['space_after']
        if 'line_spacing' in kwargs: f.line_spacing = kwargs['line_spacing']
        if 'page_break_before' in kwargs: f.page_break_before = kwargs['page_break_before']
        if 'keep_together' in kwargs: f.keep_together = kwargs['keep_together']
        if 'keep_with_next' in kwargs: f.keep_with_next = kwargs['keep_with_next']
        if 'alignment' in kwargs: para.alignment = kwargs['alignment']
    except Exception as e:
        logger.debug(f"Error aplicando formato: {e}")

def reemplazar_texto_en_parrafo(parrafo: Any, diccionario: Dict[str, Any], celda: Any = None) -> None:
    """
    Reemplaza placeholders en un párrafo manteniendo el formato de la plantilla.
    Aplica justificación solo a las secciones de contenido solicitadas.
    """
    try:
        xml_content = parrafo._element.xml # type: ignore
        if 'w:instrText' in xml_content and 'TOC' in xml_content:
            return
            
        style_name = parrafo.style.name if parrafo.style else "" # type: ignore
        if any(x in style_name for x in ["TOC", "Índice", "Index"]):
            return

        es_heading = "Heading" in style_name or "Título" in style_name or "Titulo" in style_name
        
        def limpiar_texto(t: Any) -> Any:
            if not isinstance(t, str): return t
            # Preservar \n para permitir párrafos separados, limpiar \r
            t = t.replace('\r', '')
            # Elimina viñetas o números al principio para no duplicar las de la plantilla
            return re.sub(r'^([•\-\*]|\d+[\.\)])\s*', '', t.strip())

        for key, value in diccionario.items():
            if es_heading:
                # Lista de marcadores que sí permitimos reemplazar en títulos (Heading 1, etc)
                permitidos_titulo = ["{{", "XXXX", "NOMBRE DEL TÉCNICO", "OLMAN", "PROYECTO", "proyecto", "MES", "mes"]
                if not any(x.upper() in key.upper() for x in permitidos_titulo):
                    continue
                
            if key in parrafo.text: # type: ignore
                # Decidir si justificar según la sección
                es_seccion_justificada = any(x in key for x in ["objetivo", "conclusion", "parrafo_unidad", "descripcion", "actividad", "producto"])
                valor_final = limpiar_texto(value) if es_seccion_justificada else value
                
                # Capturar formato original del primer run antes de reemplazar
                if valor_final is None: valor_final = ""
                valor_str = str(valor_final)
                
                fuente_original = None
                tamano_original = None
                if parrafo.runs: # type: ignore
                    run_ref = parrafo.runs[0] # type: ignore
                    fuente_original = run_ref.font.name
                    tamano_original = run_ref.font.size

                # Caso 1: El reemplazo contiene negritas (<b>) o saltos de línea (\n)
                if key in parrafo.text and ("\n" in valor_str or "<b>" in valor_str): # type: ignore
                    texto_completo = parrafo.text.replace(key, valor_str) # type: ignore
                    parrafo.text = "" # Limpiamos el original # type: ignore
                    lineas = texto_completo.split('\n')
                    
                    last_p = parrafo # Track the last paragraph to insert after it
                    for i, linea in enumerate(lineas):
                        if i == 0:
                            p_actual = parrafo
                        else:
                            p_actual = Paragraph(OxmlElement('w:p'), parrafo._parent) # type: ignore
                            last_p._element.addnext(p_actual._element) # type: ignore
                        
                        last_p = p_actual # Update last_p to maintain sequence
                        
                        if celda: # Ajustes sutiles para celdas de tablas
                            p_actual.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY # type: ignore
                            p_actual.paragraph_format.line_spacing = 1.15 # type: ignore
                        
                        # Procesar negritas simples estilo html <b>texto</b>
                        partes = re.split(r'(<b>.*?</b>)', linea)
                        for parte in partes:
                            if parte.startswith('<b>') and parte.endswith('</b>'):
                                run = p_actual.add_run(parte[3:-4]) # type: ignore
                                run.bold = True
                            else:
                                run = p_actual.add_run(parte) # type: ignore
                            
                            if fuente_original: run.font.name = fuente_original
                            if tamano_original: run.font.size = tamano_original
                    continue 
                    
                # Caso 2: Reemplazo simple (sin formato especial)
                for run in parrafo.runs: # type: ignore
                    if key in run.text:
                        run.text = run.text.replace(key, valor_str)
                        run.font.highlight_color = None
                
                # Si estaba fragmentado entre runs
                if key in parrafo.text: # type: ignore
                    texto_nuevo = parrafo.text.replace(key, valor_str) # type: ignore
                    if parrafo.runs: # type: ignore
                        parrafo.runs[0].text = texto_nuevo # type: ignore
                        for i in range(1, len(parrafo.runs)): # type: ignore
                            parrafo.runs[i].text = "" # type: ignore
                    else:
                        parrafo.text = texto_nuevo # type: ignore
                
                # Aplicar formato consistente a secciones de contenido IA
                if es_seccion_justificada and not es_heading:
                    parrafo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY # type: ignore
                    parrafo.paragraph_format.line_spacing = 1.15 # type: ignore
                    for run in parrafo.runs: # type: ignore
                        if fuente_original and not run.font.name:
                            run.font.name = fuente_original
                        if tamano_original and not run.font.size:
                            run.font.size = tamano_original
                        run.font.highlight_color = None

                # Alinear meta y avance al centro vertical y horizontalmente como se solicitó
                es_marcador_centrado = any(k in key for k in ["meta", "avance"])
                if es_marcador_centrado:
                    parrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER # type: ignore
                    if celda:
                        celda.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER # type: ignore
                    for run in parrafo.runs: # type: ignore
                        run.font.highlight_color = None
    except Exception as e:
        logger.error(f"Error en reemplazar_texto_en_parrafo: {e}")



def reemplazar_placeholders_globales(doc, diccionario):
    """Reemplaza claves del diccionario en todo el documento (párrafos, tablas y cuadros de texto)."""
    # 1. Párrafos del cuerpo principal
    for para in doc.paragraphs:
        reemplazar_texto_en_parrafo(para, diccionario)
    
    # 2. Tablas
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    reemplazar_texto_en_parrafo(para, diccionario, celda=cell)
                    
    # 3. Cuadros de texto (Shapes) - Frecuentes en portadas
    try:
        for elem in doc.element.iter():
            # Buscamos el tag de contenido de cuadro de texto
            if elem.tag.endswith('txbxContent'):
                for p_elem in elem.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p'):
                    para = Paragraph(p_elem, doc)
                    reemplazar_texto_en_parrafo(para, diccionario)
    except Exception as e:
        logger.warning(f"No se pudieron procesar cuadros de texto: {e}")

    # 4. Encabezados y Pies de página (Headers and Footers) de todas las secciones
    for section in doc.sections:
        # Procesar todos los tipos de encabezados
        headers = [section.header, section.first_page_header, section.even_page_header]
        footers = [section.footer, section.first_page_footer, section.even_page_footer]
        
        for hf in (headers + footers):
            if not hf: continue
            # Procesar párrafos en encabezado/pie
            for para in hf.paragraphs:
                reemplazar_texto_en_parrafo(para, diccionario)
            # Procesar tablas en encabezado/pie
            for table in hf.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            reemplazar_texto_en_parrafo(para, diccionario, celda=cell)

def tiene_numeracion(para):
    """Detecta si un párrafo tiene numeración automática de Word (Listas)."""
    try:
        return len(para._p.xpath('./w:pPr/w:numPr')) > 0
    except Exception:
        return False

def corregir_formato_titulos(doc):
    """
    Asegura que los títulos tengan el formato correcto SIN duplicar numeración.
    Respeta la numeración automática de la plantilla si existe.
    """
    def set_outline_level(paragraph, level):
        """Fuerza el nivel de esquema en el XML del párrafo (0=Título 1, 1=Título 2)."""
        try:
            pPr = paragraph._element.get_or_add_pPr()
            outlineLvl = pPr.find(qn('w:outlineLvl'))
            if outlineLvl is None:
                outlineLvl = OxmlElement('w:outlineLvl')
                pPr.append(outlineLvl)
            outlineLvl.set(qn('w:val'), str(level))
        except Exception: pass

    for para in doc.paragraphs:
        texto_limpio = para.text.strip().upper()
        if not texto_limpio: continue
            
        if tiene_numeracion(para): continue

        # Definir mapeo de secciones y sus números romanos
        mapeo_secciones = [
            ("TABLA DE CONTENIDO", "I."),
            ("ANTECEDENTES", "I."),
            ("OBJETIVOS", "I."),
            ("DESCRIPCIÓN DE PRODUCTOS DE CONSULTORÍA", "IV."),
            ("DESCRIPCION DE PRODUCTOS DE CONSULTORIA", "IV."),
            ("PRODUCTOS DE CONSULTORÍA", "IV."),
            ("OTRAS ACTIVIDADES", "V."),
            ("CONCLUSIONES", "I."),
            ("GALERÍA FOTOGRÁFICA", "VII."),
            ("GALERIA FOTOGRAFICA", "VII.")
        ]

        # 1. Secciones Principales (I - VII)
        procesado = False
        for keyword, romano in mapeo_secciones:
            if keyword in texto_limpio:
                if "TABLA DE CONTENIDO" in texto_limpio:
                    # Nos aseguramos de que sea Normal y NO tenga nivel de esquema
                    # para que no se incluya a sí misma en el índice
                    para.style = 'Normal'
                    try:
                        pPr = para._element.get_or_add_pPr()
                        outlineLvl = pPr.find(qn('w:outlineLvl'))
                        if outlineLvl is not None:
                            pPr.remove(outlineLvl)
                    except Exception: pass
                    procesado = True
                    break

                # Solo aplicamos el estilo si no es ya un título
                if para.style.name != 'Heading 1':
                    para.style = 'Heading 1'
                set_outline_level(para, 0)
                procesado = True
                break
        
        if procesado: continue

        # 2. Subsecciones (Ya no se incluyen en el índice)
        if "OBJETIVO GENERAL" in texto_limpio:
            # Ponemos un estilo normal o con negrita, pero que NO sea de título
            # para que Word no lo incluya en el índice
            try:
                pPr = para._element.get_or_add_pPr()
                outlineLvl = pPr.find(qn('w:outlineLvl'))
                if outlineLvl is not None:
                    pPr.remove(outlineLvl) # Quitamos el nivel de esquema
            except Exception: pass
        elif "OBJETIVOS ESPEC" in texto_limpio:
            try:
                pPr = para._element.get_or_add_pPr()
                outlineLvl = pPr.find(qn('w:outlineLvl'))
                if outlineLvl is not None:
                    pPr.remove(outlineLvl) # Quitamos el nivel de esquema
            except Exception: pass

def forzar_salto_pagina_objetivos(doc):
    """Asegura que la sección de Objetivos comience siempre en el tope absoluto de una página nueva."""
    logger.info("Iniciando forzado de salto de página para Objetivos (Agresivo v2)...")
    
    objetivo_para: Optional[Paragraph] = None
    # 1. Encontrar el párrafo de Objetivos REAL (no el del Índice)
    for para in doc.paragraphs:
        txt = para.text.strip().upper()
        estilo = para.style.name.lower()
        
        # Saltarse cualquier cosa que parezca del índice (estilos 'toc')
        if 'toc' in estilo:
            continue
            
        # El título real suele ser "OBJETIVOS" o "III. OBJETIVOS"
        # Buscamos una coincidencia más exacta y corta
        if "OBJETIVOS" in txt and len(txt) < 25:
            # Evitar objetivos específicos o generales
            if not any(x in txt for x in ["ESPECIFICOS", "ESPECÍFICOS", "PROYECTO", "GENERAL"]):
                objetivo_para = para
                break
    
    if objetivo_para is not None:
        try:
            # 2. Identificar posición XML y limpiar párrafos vacíos previos de forma exhaustiva
            p_element = objetivo_para._element
            parent = p_element.getparent()
            
            # Buscaremos todos los hijos y borraremos los que estén vacíos antes del objetivo
            encontrado = False
            children = list(parent)
            target_idx = -1
            for i, child in enumerate(children):
                if child == p_element:
                    target_idx = i
                    break
            
            if target_idx != -1:
                idx_actual = target_idx - 1
                borrados = 0
                while idx_actual >= 0:
                    prev_child = children[idx_actual]
                    # Solo borrar si es un párrafo (w:p)
                    if prev_child.tag.endswith('p'):
                        # Crear un objeto temporal para chequear el texto
                        p_temp = Paragraph(prev_child, doc)
                        if not p_temp.text.strip():
                            parent.remove(prev_child)
                            borrados += 1
                            idx_actual -= 1
                        else:
                            # Encontramos texto real (seguramente el final de Antecedentes), paramos
                            break
                    else:
                        # Si es una tabla u otra cosa, paramos
                        break
                logger.info(f"Se borraron {borrados} líneas vacías antes de Objetivos.")

            # 3. Forzar posición al límite superior de forma limpia
            configurar_formato(
                objetivo_para, 
                page_break_before=True, 
                space_before=0, 
                space_after=12, 
                line_spacing=1.0
            )
            
            logger.info("Sección de Objetivos posicionada en el tope absoluto.")
        except Exception as e:
            logger.error(f"Error en limpieza radical de Objetivos: {e}")
    else:
         logger.warning("No se encontró el párrafo de 'OBJETIVOS' (Título real).")

def ajustar_formato_paginacion(doc):
    """
    Optimiza la posición de las secciones críticas (TOC, Antecedentes, Objetivos) 
    asegurando que cada una comience en su página correspondiente.
    """
    def limpiar_espacios_previos(p_objetivo, forzar_pagina=None):
        try:
            configurar_formato(p_objetivo, page_break_before=True, space_before=0)
            
            p_element = p_objetivo._element
            parent = p_element.getparent()
            
            # Borrar hermanos anteriores que sean párrafos vacíos
            # Si es para la página 2 (TOC), dejamos al menos un párrafo al inicio del documento
            while True:
                idx = list(parent).index(p_element)
                if idx == 0: break
                if forzar_pagina == 2 and idx == 1: break # Dejar el primer párrafo para la portada
                
                prev_elem = list(parent)[idx - 1]
                if prev_elem.tag.endswith('p'):
                    p_temp = Paragraph(prev_elem, doc)
                    if not p_temp.text.strip():
                        parent.remove(prev_elem)
                    else:
                        break 
                else:
                    break 
        except Exception: pass

    # 1. Aplicar a TABLA DE CONTENIDO (Fuerza pág 2 y tope)
    for para in doc.paragraphs:
        if "TABLA DE CONTENIDO" in para.text.upper() and len(para.text) < 50:
            limpiar_espacios_previos(para, forzar_pagina=2)
            break
            
    # 2. Aplicar a ANTECEDENTES (Fuerza pág 3 y tope)
    for para in doc.paragraphs:
        if "ANTECEDENTES" in para.text.upper() and len(para.text) < 50:
            limpiar_espacios_previos(para)
            break

    # 3. Optimizar sección de Objetivos
    p_objetivos = None
    for para in doc.paragraphs:
        texto = para.text.strip().upper()
        if "OBJETIVOS" in texto and not any(x in texto for x in ["ESPECIFICOS", "ESPECÍFICOS", "PROYECTO"]):
            p_objetivos = para
            break
            
    if p_objetivos:
        limpiar_espacios_previos(p_objetivos)
        p_objetivos.paragraph_format.space_after = Pt(12)
        
        # COMPACTAR ESPACIOS POSTERIORES (Hasta 5)
        try:
            p_element = p_objetivos._element
            parent = p_element.getparent()
            idx_actual = list(parent).index(p_element)
            hijos_actualizados = list(parent)
            eliminados_post = 0
            i = idx_actual + 1
            while i < len(hijos_actualizados) and eliminados_post < 5:
                elem = hijos_actualizados[i]
                if elem.tag.endswith('p'):
                    p_temp = Paragraph(elem, doc)
                    if not p_temp.text.strip():
                        parent.remove(elem) # type: ignore
                        eliminados_post += 1 # type: ignore
                    else:
                        break
                else: 
                    break
                i += 1 # type: ignore
            logger.info(f"Se compactaron {eliminados_post} espacios después de Objetivos.")
        except Exception: 
            pass

    # Salto de página para secciones mayores posteriores
    for para in doc.paragraphs:
        texto = para.text.strip().upper()
        if any(x in texto for x in ["IV. ACTIVIDADES", "V. RESULTADOS", "OTRAS ACTIVIDADES", "CONCLUSIONES", "GALERÍA FOTOGRÁFICA"]):
            if "{{conclusion_I}}" not in para.text:
                 para.paragraph_format.page_break_before = True

    # ELIMINAR PÁRRAFOS VACÍOS AL FINAL DEL DOCUMENTO
    body = doc.element.body
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    
    for element in reversed(list(body)):
        if isinstance(element, CT_P):
            texts = element.findall(f".//{w_ns}t")
            if not any(t.text and t.text.strip() for t in texts):
                body.remove(element)
            else:
                break
        elif isinstance(element, CT_Tbl):
            break

def duplicar_fila(table, row_idx):
    # Duplica una fila específica de la tabla e inserta la copia justo después.
    source_row = table.rows[row_idx]
    new_row = table.add_row()
    for i, cell in enumerate(source_row.cells):
        new_row.cells[i].text = cell.text
        # Copiar formato si es necesario
    return new_row

def eliminar_ultima_pagina_en_blanco(doc):
    """
    Elimina la última página del documento si está en blanco.
    Borra párrafos vacíos y saltos de página (w:br type=page) al final del cuerpo.
    """
    from lxml import etree
    body = doc.element.body
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    eliminado = True
    while eliminado:
        eliminado = False
        children = list(body)
        # Ignorar el último elemento sectPr si existe
        elementos = [e for e in children if not e.tag.endswith('}sectPr')]
        if not elementos:
            break
        ultimo = elementos[-1]

        # Caso 1: párrafo vacío al final
        if ultimo.tag == f"{w_ns}p":
            textos = ultimo.findall(f".//{w_ns}t")
            tiene_texto = any(t.text and t.text.strip() for t in textos)
            # Verificar si tiene salto de página explícito
            tiene_br_pagina = any(
                br.get(f"{w_ns}type") == "page"
                for br in ultimo.findall(f".//{w_ns}br")
            )
            if not tiene_texto or tiene_br_pagina:
                body.remove(ultimo)
                eliminado = True
                logger.info("Eliminado párrafo vacío o con salto de página al final del documento.")
        else:
            break

    logger.info("Verificación de página final en blanco completada.")

def extraer_fecha_exif(path_imagen):
    """Extrae la fecha original de la fotografía desde sus metadatos EXIF."""
    from PIL import Image
    from PIL.ExifTags import TAGS
    try:
        with Image.open(path_imagen) as img:
            exif_data = img._getexif()
            if exif_data:
                for tag, value in exif_data.items():
                    decoded = TAGS.get(tag, tag)
                    if decoded == "DateTime": 
                        # Formato EXIF suele ser YYYY:MM:DD HH:MM:SS
                        # Lo convertimos a algo más legible en español
                        try:
                            dt = datetime.strptime(value.split(' ')[0], '%Y:%m:%d')
                            meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", 
                                     "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
                            return f"{dt.day} de {meses[dt.month-1]} de {dt.year}"
                        except Exception:
                            return value
    except Exception: pass
    return None

def insertar_galeria_fotografica(doc, imagenes, contexto_ia, proyecto, img_descs=None, mes_ref=None, anio_ref=None):
    """
    Inserta imágenes en la galería buscando los placeholders {{IMAGEN_X}}.
    Usa descripciones proporcionadas por el usuario o las genera con IA si faltan.
    Ahora extrae fecha EXIF si está disponible.
    """
    if not imagenes:
        return

    logger.info(f"Procesando galería para {len(imagenes)} imágenes...")
    
    # 1. Preparar fecha base según el periodo del informe
    meses_es = {
        "Enero": "enero", "Febrero": "febrero", "Marzo": "marzo", "Abril": "abril",
        "Mayo": "mayo", "Junio": "junio", "Julio": "julio", "Agosto": "agosto",
        "Septiembre": "septiembre", "Octubre": "octubre", "Noviembre": "noviembre",
        "Diciembre": "diciembre"
    }
    
    # Intentar obtener una fecha coherente con el periodo
    if mes_ref and anio_ref:
        # Si mes_ref es un solo mes, usamos ese. Si es un rango "Enero - Marzo", usamos el primero.
        primer_mes = mes_ref.split(' ')[0]
        mes_nombre = meses_es.get(primer_mes, "enero")
        fecha_formateada = f"15 de {mes_nombre} de {anio_ref}"
    else:
        ahora = datetime.now()
        mes_nombre = list(meses_es.values())[ahora.month - 1]
        fecha_formateada = ahora.strftime(f"%d de {mes_nombre} de %Y")
    
    # 2. Asignar descripciones: Manual directa > IA con visión > Fallback tempestivo
    final_data = [] # Lista de (fecha, descripcion)
    for i in range(len(imagenes)):
        fecha_exif = extraer_fecha_exif(imagenes[i])
        fecha_a_usar = fecha_exif if fecha_exif else fecha_formateada
        
        if img_descs and i < len(img_descs) and img_descs[i]:
            final_data.append((fecha_a_usar, img_descs[i].strip()))
        else:
            final_data.append((fecha_a_usar, ""))

    # ... (resto del código de búsqueda de celdas se mantiene igual)

    # 2. Mapear celdas por placeholders o marcas de fecha
    posibles_celdas = [] # Lista de (indice_detectado, cell_img, cell_txt)
    celdas_vistas = set() # ID de los elementos XML de las celdas de imagen para evitar duplicados

    # Buscamos en todas las tablas
    for t_idx, table in enumerate(doc.tables):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                txt = cell.text.strip()
                cell_id = cell._element # Elemento XML único
                
                # A. Buscar placeholder explícito: {{IMAGEN_1}}
                match = re.search(r'{{?\s*IMAGEN_(\d+)\s*}}?', txt)
                if match:
                    idx = int(match.group(1))
                    txt_cell = None
                    if r_idx + 1 < len(table.rows):
                        txt_cell = table.cell(r_idx + 1, c_idx)
                    
                    if cell_id not in celdas_vistas:
                        logger.info(f"Detectado Placeholder IMAGEN_{idx} en Tabla {t_idx}, Celda ({r_idx},{c_idx})")
                        posibles_celdas.append((idx, cell, txt_cell))
                        celdas_vistas.add(cell_id)
                    continue
                
                # B. Buscar marca de fecha alternativa: XX/I/I o XX/XXXX/XXXX
                if "XX/I/I" in txt or "XX/XXXX/XXXX" in txt:
                    if r_idx - 1 >= 0:
                        img_cell = table.cell(r_idx - 1, c_idx)
                        img_cell_id = img_cell._element
                        if img_cell_id not in celdas_vistas:
                            # Asignamos un índice alto para que los placeholders tengan prioridad al ordenar
                            idx_fallback = 100 + len(posibles_celdas)
                            logger.info(f"Detectada Marca de Fecha en Tabla {t_idx}, Celda ({r_idx},{c_idx}) -> Usando celda arriba")
                            posibles_celdas.append((idx_fallback, img_cell, cell))
                            celdas_vistas.add(img_cell_id)

    # Ordenar por el número del placeholder
    posibles_celdas.sort(key=lambda x: x[0])
    
    # Re-indexar para que sean 1, 2, 3...
    celdas_imagenes = []
    for i, (old_idx, c_img, c_txt) in enumerate(posibles_celdas):
        celdas_imagenes.append((i + 1, c_img, c_txt))

    # NUEVO: Buscar TODOS los placeholders de imágenes restantes para limpiarlos después
    todos_los_placeholders = []
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if re.search(r'{{?\s*IMAGEN_(\d+)\s*}}?', cell.text):
                    todos_los_placeholders.append(cell)

    # 3. Llenar las celdas encontradas
    for i, (idx_placeholder, celda_i, celda_t) in enumerate(celdas_imagenes):
        if i >= len(imagenes): break
        p_path = imagenes[i]
        
        if not os.path.exists(p_path): continue

        try:
            # Guardar ancho original de la celda ANTES de modificarla
            try:
                ancho_orig_val = None
                ancho_orig_type = "dxa"
                tcPr_orig = celda_i._element.find(qn('w:tcPr'))
                if tcPr_orig is not None:
                    tcW_orig = tcPr_orig.find(qn('w:tcW'))
                    if tcW_orig is not None:
                        ancho_orig_val = tcW_orig.get(qn('w:w'))
                        ancho_orig_type = tcW_orig.get(qn('w:type'), 'dxa')
            except Exception:
                ancho_orig_val = None

            # Limpiar celda de imagen
            for p in celda_i.paragraphs:
                p._element.getparent().remove(p._element)
            
            p_img = celda_i.add_paragraph()
            configurar_formato(p_img, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line_spacing=1.0)
            run_pic = p_img.add_run()

            # Lógica para ajustar imagen al "cuadro" compacto para que quepan firmas
            from PIL import Image
            img_final_path = p_path
            try:
                # CONVERSIÓN A JPEG PARA COMPATIBILIDAD TOTAL
                with Image.open(p_path) as img:
                    if img.format != 'JPEG' or img.mode != 'RGB':
                        img_final_path = p_path + ".jpg"
                        img.convert('RGB').save(img_final_path, 'JPEG', quality=90)
                        logger.info(f"Imagen {i+1} convertida a JPEG para compatibilidad.")
            except Exception as ei:
                logger.warning(f"No se pudo convertir imagen {i+1} con Pillow: {ei}")

            # Lógica para ajustar imagen manteniendo la proporción (SIN DISTORSIÓN)
            # Aumentamos dimensiones para una mejor visualización (Equilibrio para no saltar página)
            max_w_val = Inches(3.18)  
            max_h_val = Inches(1.95)  # Aumentado de 1.58 para mayor visibilidad

            from PIL import Image
            with Image.open(img_final_path) as img_pil:
                orig_w, orig_h = img_pil.size
            
            # Decidimos qué dimensión es la restrictiva para mantener el aspecto
            # (Si es muy ancha, mandamos el ancho; si es muy alta, mandamos el alto)
            if (orig_w / orig_h) > (max_w_val / max_h_val):
                final_w = max_w_val
                final_h = None # Word calcula el alto proporcional
            else:
                final_w = None # Word calcula el ancho proporcional
                final_h = max_h_val

            # Insertamos con dimensiones calculadas para respetar la proporción
            run_pic.add_picture(img_final_path, width=final_w, height=final_h)

            # ── BLOQUEAR ALTO DE FILA para que la imagen no desplace el cuadro ──
            try:
                tr = celda_i._element.getparent()  # <w:tr>
                trPr = tr.find(qn('w:trPr'))
                if trPr is None:
                    trPr = OxmlElement('w:trPr')
                    tr.insert(0, trPr)
                # Aumentamos el alto de fila para acomodar la imagen más grande (2.05 pulg)
                fila_alto_twips = str(int(2.05 * 1440))
                trHeight = trPr.find(qn('w:trHeight'))
                if trHeight is None:
                    trHeight = OxmlElement('w:trHeight')
                    trPr.append(trHeight)
                trHeight.set(qn('w:val'), fila_alto_twips)
                trHeight.set(qn('w:hRule'), 'exact')  # alto fijo, nunca crece

                # Restaurar ancho original de la celda (evita desplazamiento horizontal)
                if ancho_orig_val:
                    tcPr_new = celda_i._element.find(qn('w:tcPr'))
                    if tcPr_new is None:
                        tcPr_new = OxmlElement('w:tcPr')
                        celda_i._element.insert(0, tcPr_new)
                    tcW_new = tcPr_new.find(qn('w:tcW'))
                    if tcW_new is None:
                        tcW_new = OxmlElement('w:tcW')
                        tcPr_new.insert(0, tcW_new)
                    tcW_new.set(qn('w:w'), ancho_orig_val)
                    tcW_new.set(qn('w:type'), ancho_orig_type)

                logger.info(f"Imagen {i+1}: fila bloqueada a {fila_alto_twips} twips (alto fijo).")
            except Exception as ef:
                logger.warning(f"No se pudo bloquear alto de fila imagen {i+1}: {ef}")

            # Llenar texto (Descripción) en la celda correspondiente (REMOVIENDO LA FECHA)
            if celda_t:
                _, v_desc = final_data[i]
                
                # Capturar formato original de la celda antes de limpiar
                fuente_base = None
                tamano_base = None
                if celda_t.paragraphs and celda_t.paragraphs[0].runs:
                    run_ref = celda_t.paragraphs[0].runs[0]
                    fuente_base = run_ref.font.name
                    tamano_base = run_ref.font.size
                
                # Limpiar la celda por completo
                for p in celda_t.paragraphs:
                    p._element.getparent().remove(p._element)
                
                p_text = celda_t.add_paragraph()
                # Aplicar formato JUSTIFICADO para coincidir con el cuerpo del documento
                configurar_formato(p_text, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=2, space_after=2, line_spacing=1.15)
                
                if v_desc and v_desc.strip():
                    # Etiqueta "Descripción: " en negrita
                    run_label = p_text.add_run("Descripción: ")
                    run_label.bold = True
                    if fuente_base: run_label.font.name = fuente_base
                    run_label.font.size = Pt(12) # Forzado a tamaño 12 solicitado
                    
                    # Corrección automática de erratas
                    txt_corregido = v_desc.strip()
                    txt_corregido = txt_corregido.replace("Recorido", "Recorrido")
                    txt_corregido = txt_corregido.replace("Instalacione", "Instalaciones")
                    txt_corregido = txt_corregido.replace("talle", "taller")
                    txt_corregido = txt_corregido.replace("Reilexion", "Reflexión")
                    txt_corregido = txt_corregido.rstrip('.') + "." 
                    
                    run_val = p_text.add_run(txt_corregido)
                    if fuente_base: run_val.font.name = fuente_base
                    run_val.font.size = Pt(12) # Forzado a tamaño 12 solicitado
                else:
                    p_text.add_run("") 
            
            logger.info(f"ÉXITO: Imagen {i+1} insertada. Se omitió la fecha y se dejó solo la descripción.")
        except Exception as e:
            logger.error(f"FALLO: No se pudo insertar imagen {i+1}: {e}", exc_info=True)

    # NUEVO: Limpieza final de placeholders no utilizados para que no queden textos raros
    for cell in todos_los_placeholders:
        if re.search(r'{{?\s*IMAGEN_(\d+)\s*}}?', cell.text):
             for p in cell.paragraphs:
                p.text = ""

def llenar_tabla_actividades(doc, actividades, proyecto="PROYECTO DINÁMICA"):
    """
    Distribuye las actividades en las tablas correspondientes:
    - Tabla 0: Producto
    - Tabla 1: AECID y ACNUR
    """
    if not doc.tables:
        return

    # Categorizar actividades
    act_aecid = [a for a in actividades if "AECID" in str(a[0]).upper()]
    act_acnur = [a for a in actividades if "ACNUR" in str(a[0]).upper()]
    # Producto: Todo lo que no es AECID ni ACNUR
    act_producto = [a for a in actividades if "AECID" not in str(a[0]).upper() and "ACNUR" not in str(a[0]).upper()]

    def llenar_seccion(tabla, lista_act, buscador=None):
        if not tabla: return
        
        # Encontrar punto de partida
        idx_inicio = 0
        if buscador:
            found = False
            for i, row in enumerate(tabla.rows):
                if any(buscador.upper() in cell.text.upper() for cell in row.cells):
                    idx_inicio = i
                    found = True
                    break
            if not found: return

        # Encontrar fila plantilla DESPUÉS de idx_inicio
        idx_plantilla = -1
        for i in range(idx_inicio, len(tabla.rows)):
            if any("{{actividad_I}}" in cell.text for cell in tabla.rows[i].cells):
                idx_plantilla = i
                break
        
        if idx_plantilla == -1: return

        fila_modelo = tabla.rows[idx_plantilla]
        
        if not lista_act:
            tbl = tabla._tbl
            if buscador:
                try:
                    for row in tabla.rows:
                        if any(buscador.upper() in cell.text.upper() for cell in row.cells):
                            tbl.remove(row._tr)
                            break
                except Exception:
                    pass
            tbl.remove(fila_modelo._tr)
            return

        # Insertar actividades
        referencia = fila_modelo
        for act in lista_act:
            desc = act[0]
            meta = act[1]
            ejec = act[2]
            avance = act[3]
            nueva_fila = tabla.add_row()
            referencia._tr.addnext(nueva_fila._tr)
            
            # Clonar formato
            for j, celda_modelo in enumerate(fila_modelo.cells):
                nueva_celda = nueva_fila.cells[j]
                for p in nueva_celda.paragraphs:
                    p._element.getparent().remove(p._element)
                
                for p_modelo in celda_modelo.paragraphs:
                    p_nuevo = nueva_celda.add_paragraph()
                    p_nuevo.style = p_modelo.style
                    p_nuevo.alignment = p_modelo.alignment
                    for r_modelo in p_modelo.runs:
                        r_nuevo = p_nuevo.add_run(r_modelo.text)
                        r_nuevo.bold = r_modelo.bold
                        r_nuevo.italic = r_modelo.italic
                        r_nuevo.underline = r_modelo.underline
                        if r_modelo.font.name: r_nuevo.font.name = r_modelo.font.name
                        if r_modelo.font.size: r_nuevo.font.size = r_modelo.font.size

            # --- GENERACIÓN DESCRIPTIVA CON IA ---
            logger.info(f"Redactando descripción técnica para actividad: {desc[:30]}...")
            
            prompt_descriptivo = (
                f"### CONTEXTO DE LA ACTIVIDAD\n"
                f"PRODUCTO/TAREA: {desc}\n"
                f"META ESTABLECIDA: {meta}\n"
                f"DATOS DE EJECUCIÓN: {avance if avance else 'Ejecución fluida según cronograma'}\n\n"
                f"TAREA: Genera un desglose técnico-ejecutivo en formato JSON EXACTO.\n"
                f"REQUISITOS DE CONTENIDO:\n"
                f"1. 'producto_titulo': Nombre profesional del producto entregado (máximo 8 palabras).\n"
                f"2. 'avance_parrafo': Descripción técnica detallada del cumplimiento. Usa verbos de acción. Evita muletillas.\n"
                f"3. 'desafios': Una oración corta sobre obstáculos técnicos o 'No se reportan desafíos críticos'.\n"
                f"4. 'proximos_pasos': Acciones concretas de seguimiento (Monitoreo, Validación, Siguiente fase).\n"
                f"REGLA DE ORO: Tono 100% institucional, enfocado en resultados y evidencias."
            )
            
            res_ia = generar_texto_ia(
                "Eres un redactor experto en informes institucionales de alto nivel. Tu lenguaje es formal, claro y preciso.",
                prompt_descriptivo
            )
            
            # Valores por defecto dinámicos por si falla la IA
            producto_final = desc
            avance_parrafo = avance if avance else "Se ha procedido con la ejecución de las actividades programadas según el cronograma establecido."
            desafios_final = "No se reportan desafíos críticos durante el periodo de ejecución de esta actividad."
            proximos_pasos_final = "Continuar con el seguimiento técnico y monitoreo de los indicadores de impacto."
            
            try:
                # Intentar limpiar si la IA puso bloques de código
                res_ia_clean = res_ia.strip()
                if "```json" in res_ia_clean:
                    res_ia_clean = res_ia_clean.split("```json")[1].split("```")[0].strip()
                elif "```" in res_ia_clean:
                    res_ia_clean = res_ia_clean.split("```")[1].split("```")[0].strip()
                
                parts = json.loads(res_ia_clean)
                producto_final = parts.get('producto_titulo', producto_final)
                avance_parrafo = parts.get('avance_parrafo', avance_parrafo)
                desafios_final = parts.get('desafios', desafios_final)
                proximos_pasos_final = parts.get('proximos_pasos', proximos_pasos_final)
            except Exception:
                logger.warning(f"No se pudo parsear JSON de IA para meta/avance, usando fallback. Res: {res_ia[:50]}")

            # Limpiar posibles saltos de línea internos para asegurar un bloque compacto por sección
            avance_parrafo = avance_parrafo.replace('\n', ' ').strip()
            desafios_final = desafios_final.replace('\n', ' ').strip()
            proximos_pasos_final = proximos_pasos_final.replace('\n', ' ').strip()

            # Formatear la descripción completa según las nuevas reglas (una línea de espacio entre cada tema)
            # Orden solicitado: AVANCES, LUEGO DESAFÍOS, POR ÚLTIMO PRÓXIMOS PASOS
            desc_completa = (
                f"<b>Avances:</b> {avance_parrafo}\n\n"
                f"<b>Desafíos:</b> {desafios_final}\n\n"
                f"<b>Próximos pasos:</b> {proximos_pasos_final}"
            )

            datos_fila = {
                "{{actividad_I}}": producto_final,
                "{{meta}}": meta if meta is not None else 0,
                "{{avance}}": ejec if ejec is not None else 0,
                "{{descripcion}}": desc_completa
            }
            for j, cell in enumerate(nueva_fila.cells):
                for para in cell.paragraphs:
                    reemplazar_texto_en_parrafo(para, datos_fila, celda=cell)
            
            # Justificar el contenido de las celdas de descripción (contenido IA)
            for j, cell in enumerate(nueva_fila.cells):
                cell_text = cell.text
                if avance_parrafo in cell_text or proximos_pasos_final in cell_text or desafios_final in cell_text:
                    for para in cell.paragraphs:
                        if para.text.strip():
                            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            
            referencia = nueva_fila

        # Eliminar fila plantilla
        tabla._tbl.remove(fila_modelo._tr)

    # 1. Llenar Tabla 0 (Producto)
    if len(doc.tables) > 0:
        llenar_seccion(doc.tables[0], act_producto)
    
    # 2. Llenar Tabla 1 (AECID y ACNUR)
    if len(doc.tables) > 1:
        if not act_aecid and not act_acnur:
            t1 = doc.tables[1]
            parent = t1._element.getparent()
            elementos = list(parent)
            
            idx_tabla = elementos.index(t1._element)
            idx_titulo = -1
            
            for i in range(idx_tabla - 1, -1, -1):
                if isinstance(elementos[i], CT_P):
                    p = Paragraph(elementos[i], doc)
                    if "OTRAS ACTIVIDADES" in p.text.upper():
                        idx_titulo = i
                        break
            
            if idx_titulo != -1:
                i_idx: int = idx_titulo - 1
                while i_idx >= 0:
                    elem = elementos[i_idx]
                    if isinstance(elem, CT_P):
                        p = Paragraph(elem, doc)
                        xml = p._element.xml
                        es_vacio = not p.text.strip()
                        tiene_br = 'w:br' in xml and 'w:type="page"' in xml
                        
                        if es_vacio or tiene_br:
                            parent.remove(elem)
                            idx_titulo = int(idx_titulo - 1) # type: ignore
                            idx_tabla = int(idx_tabla - 1) # type: ignore
                            i_idx = int(i_idx - 1) # type: ignore
                        else:
                            break
                    else:
                        break

                idx_actual_tabla = int(list(parent).index(t1._element))
                for _ in range(idx_actual_tabla - int(idx_titulo) + 1):
                    parent.remove(parent[idx_titulo])
            else:
                parent.remove(t1._element)

            logger.info("Se realizó eliminación profunda de 'OTRAS ACTIVIDADES'.")
        else:
            llenar_seccion(doc.tables[1], act_aecid, "AECID")
            llenar_seccion(doc.tables[1], act_acnur, "ACNUR")


def generar_reporte_por_tecnico(cursor, tecnico, ruta_personalizada=None, actividades_comunes=None, lista_meses=None, anio_manual=None, imagenes=None, img_descs=None, nombre_proyecto=None):
    codigo, nombre, proyecto_db, unidad = tecnico
    proyecto = (nombre_proyecto if nombre_proyecto else (proyecto_db if proyecto_db else "PROYECTO DINAMICA")).upper()
    logger.info(f"Procesando reporte para: {nombre} (Proyecto: {proyecto})")

    # 1. Filtrar actividades según los meses seleccionados
    meses_map = {
        "Enero": 1, "Febrero": 2, "Marzo": 3, "Abril": 4, "Mayo": 5, "Junio": 6,
        "Julio": 7, "Agosto": 8, "Septiembre": 9, "Octubre": 10, "Noviembre": 11, "Diciembre": 12
    }
    
    actividades_filtradas = []
    
    if lista_meses and anio_manual and actividades_comunes:
        numeros_meses = [meses_map[m] for m in lista_meses if m in meses_map]
        anio_int = int(anio_manual)
        
        for act in actividades_comunes:
            fecha = act[4] 
            if fecha:
                if fecha.year == anio_int and fecha.month in numeros_meses:
                    actividades_filtradas.append(act)
    else:
        actividades_filtradas = actividades_comunes
    
    if not lista_meses:
        actividades_filtradas = actividades_comunes
        
    actividades = actividades_filtradas

    if not actividades and lista_meses:
        logger.warning(f"No se encontraron actividades para {nombre} en los meses: {lista_meses}")

    # 2. Generar Contenido con IA
    if not actividades:
        logger.info("No hay actividades, dejando marcadores en blanco.")
        parrafo_unidad = ""
        objetivo_general = ""
        obj1, obj2, obj3 = "", "", ""
        conc1, conc2, conc3 = "", "", ""
        contexto_ia = ""
    else: 
        logger.info("Generando contenido con inteligencia artificial en paralelo...")

        # 2.1 Preparar contexto enriquecido: hasta 20 actividades con meta y avance reales
        periodo_texto = ", ".join(lista_meses) + f" {anio_manual}" if lista_meses and anio_manual else "el periodo reportado"
        # 2.1 Preparar contexto enriquecido con fechas reales
        def formatear_fecha(f):
            if not f: return "N/A"
            meses_es = {1:"enero", 2:"febrero", 3:"marzo", 4:"abril", 5:"mayo", 6:"junio", 7:"julio", 8:"agosto", 9:"septiembre", 10:"octubre", 11:"noviembre", 12:"diciembre"}
            return f"{f.day} de {meses_es.get(f.month, 'enero')} de {f.year}"

        periodo_texto = ", ".join(lista_meses) + f" {anio_manual}" if lista_meses and anio_manual else "el periodo reportado"
        resumen_act = "\n".join([
            f"- Actividad: {a[0]} | Fecha: {formatear_fecha(a[4])} | Avance: {a[2] if a[2] else 'N/A'}"
            for a in actividades[:25]
        ])
        contexto_ia = (
            f"Técnico: {nombre} | Unidad: {unidad.upper()}\n"
            f"ACTIVIDADES DISPONIBLES CON SUS FECHAS:\n{resumen_act}"
        )

        # 2.2 Prompts mejorados — específicos, sin frases genéricas, vinculados a actividades reales
        with ThreadPoolExecutor(max_workers=4) as executor:

            # ── ANTECEDENTES ──────────────────────────────────────────────────────────────
            futuro_intro = executor.submit(
                generar_texto_ia,
                (
                    f'Eres un redactor técnico profesional de informes institucionales. '
                    f'ESTILO: Lenguaje formal, técnico, claro y objetivo. '
                    f'REGLAS: '
                    f'1) Escribe un párrafo técnico corto de exactamente 7 líneas. '
                    f'2) Es OBLIGATORIO que sea breve y conciso para no ocupar espacio excesivo. '
                    f'3) Usa un tono formal, técnico, claro y objetivo. '
                    f'4) Escribe SIEMPRE "unidad {unidad.upper()}" sin la preposición "de". '
                    f'5) Escribe SIEMPRE el nombre del proyecto "{proyecto}" en MAYÚSCULAS. '
                    f'6) El párrafo debe ser continuo, sin viñetas ni numeración.'
                ),
                (
                    f'Genera la sección "ANTECEDENTES" del informe mensual de {nombre} para el periodo {periodo_texto}. '
                    f'CONTENIDO: '
                    f'Describe brevemente el contexto del {proyecto}, las actividades previas desarrolladas '
                    f'y la importancia de este informe dentro del seguimiento o evaluación de las acciones realizadas. '
                    f'Básate en estas actividades reales para dar contexto:\n'
                    f'{contexto_ia}'
                )
            )

            # ── OBJETIVO GENERAL ──────────────────────────────────────────────────────────
            futuro_obj_gral = executor.submit(
                generar_texto_ia,
                (
                    f'Eres un consultor estratégico del {proyecto}. '
                    f'REGLAS: '
                    f'1) El objetivo inicia con un verbo en infinitivo (Garantizar, Fortalecer, Consolidar, Impulsar...). '
                    f'2) Es un único párrafo de 2-3 líneas. '
                    f'3) Usa "unidad {unidad.upper()}" sin la preposición "de". '
                    f'4) Usa el nombre del proyecto "{proyecto}" siempre en MAYÚSCULAS. '
                    f'5) Vincula el objetivo a las actividades reales del periodo, no a frases abstractas.'
                ),
                (
                    f'Genera el OBJETIVO GENERAL del informe mensual de {nombre} para el periodo {periodo_texto}. '
                    f'Debe reflejar el propósito de las siguientes actividades realizadas:\n'
                    f'{contexto_ia}'
                )
            )

            # ── OBJETIVOS ESPECÍFICOS ─────────────────────────────────────────────────────
            futuro_obj_esp = executor.submit(
                generar_texto_ia,
                (
                    f'Eres un especialista en planificación del {proyecto}. '
                    f'REGLAS: '
                    f'1) Redacta EXACTAMENTE 3 objetivos específicos. '
                    f'2) Cada uno debe estar vinculado a una actividad DISTINTA del listado. '
                    f'3) Cada objetivo es un párrafo breve (1-2 líneas) que inicia con verbo en infinitivo. '
                    f'4) NO uses numeración ni viñetas (la plantilla ya las tiene). '
                    f'5) Usa "unidad {unidad.upper()}" sin la preposición "de". '
                    f'6) Que sean medibles y observables, no abstractos.'
                ),
                (
                    f'Redacta los 3 OBJETIVOS ESPECÍFICOS del informe de {nombre} para {periodo_texto}, '
                    f'basándote en estas actividades realizadas:\n'
                    f'{contexto_ia}'
                )
            )

            # ── CONCLUSIONES ──────────────────────────────────────────────────────────────
            futuro_concl = executor.submit(
                generar_texto_ia,
                (
                    f'Eres un analista técnico del {proyecto}. '
                    f'REGLAS: '
                    f'1) Redacta EXACTAMENTE 3 conclusiones. '
                    f'2) Cada conclusión tiene entre 4 y 6 líneas. '
                    f'3) Cada una debe hacer referencia EXPLÍCITA al avance logrado vs la meta, '
                    f'usando los datos reales provistos. '
                    f'4) NO repitas la misma idea entre conclusiones. '
                    f'5) NO uses frases genéricas como "Se puede concluir que" o "En resumen". '
                    f'6) Comienza cada conclusión directamente con el hecho técnico. '
                    f'7) Escribe "unidad {unidad.upper()}" sin la preposición "de". '
                    f'8) Sin numeración ni viñetas.'
                ),
                (
                    f'Genera las 3 CONCLUSIONES del informe mensual de {nombre} para el periodo {periodo_texto}. '
                    f'Basa cada conclusión en los avances y metas reales del siguiente listado:\n'
                    f'{contexto_ia}'
                )
            )

            # Obtener resultados
            parrafo_unidad_IA = futuro_intro.result()
            objetivo_general_prompt = futuro_obj_gral.result()
            objetivos_especificos_prompt = futuro_obj_esp.result()
            conclusiones_raw = futuro_concl.result()

        # 2.2 Procesar resultados de Introducción
        if parrafo_unidad_IA.startswith("ERROR"):
            parrafo_unidad = (
                f"Durante el periodo de {periodo_texto}, la unidad {unidad.upper()} del {proyecto} ha mantenido una ejecución técnica rigurosa, "
                "asegurando que cada acción técnica se alinee con los estándares de calidad institucional. Se ha priorizado el fortalecimiento "
                "de los mecanismos de coordinación y la optimización de recursos para garantizar el cumplimiento de las metas estratégicas. "
                "A través de una supervisión continua, se logró dar seguimiento a los procesos clave, impactando de manera positiva en los objetivos "
                "del proyecto. Este informe permite documentar los avances técnicos y facilitar la toma de decisiones para los ciclos de trabajo "
                f"subsiguientes en el marco del {proyecto}."
            )
        else:
            txt_ia = parrafo_unidad_IA.strip()
            # Reemplazo de "unidad de [Nombre]" por "unidad [Nombre]"
            txt_ia = re.sub(r"(?i)unidad de " + re.escape(unidad), f"unidad {unidad.upper()}", txt_ia)
            txt_ia = re.sub(r"(?i)unidad de ", f"unidad ", txt_ia)
            parrafo_unidad = txt_ia

        # CONTROL DE EXTENSIÓN ESTRICTO: Máximo 7 líneas (aprox 700 caracteres)
        # Se aplica tanto al texto de la IA como al de respaldo para garantizar el formato
        if len(parrafo_unidad) > 700:
            parrafo_unidad = parrafo_unidad[:700]
            ultimo_punto = parrafo_unidad.rfind('.')
            if ultimo_punto != -1:
                parrafo_unidad = parrafo_unidad[:ultimo_punto + 1]
        
        # 2.3 Procesar Objetivo General
        if objetivo_general_prompt.startswith("ERROR"):
            objetivo_general = f"Garantizar la ejecución integral, eficiente y oportuna de todas las actividades programadas para el proyecto {proyecto} dentro de la unidad {unidad.upper()}, mediante la aplicación rigurosa de metodologías técnicas de vanguardia que permitan alcanzar satisfactoriamente los indicadores de impacto propuestos y asegurar la sostenibilidad a largo plazo de las intervenciones realizadas en beneficio directo de la población objetivo."
        else:
            txt_ia = objetivo_general_prompt.strip()
            txt_ia = re.sub(r"(?i)unidad de " + re.escape(unidad), f"unidad {unidad.upper()}", txt_ia)
            txt_ia = re.sub(r"(?i)unidad de ", f"unidad ", txt_ia)
            objetivo_general = txt_ia

        # 2.4 Procesar Objetivos Específicos
        if objetivos_especificos_prompt.startswith("ERROR"):
            obj1 = f"Implementar de manera efectiva y oportuna todas las actividades programadas en el cronograma mensual del proyecto {proyecto}, asegurando que se cumplan los estándares de calidad y los plazos establecidos para cada una de las tareas asignadas en la unidad {unidad.upper()}."
            obj2 = f"Fortalecer las capacidades técnicas y operativas del equipo de trabajo mediante la aplicación de metodologías innovadoras y el uso eficiente de los recursos disponibles, permitiendo así una mejora continua en los procesos de ejecución y reporte de resultados en el marco del proyecto."
            obj3 = f"Dar seguimiento sistemático y documentar de forma exhaustiva los avances y desafíos encontrados durante la fase de ejecución, facilitando la toma de decisiones informadas y la implementación de acciones correctivas necesarias para garantizar el éxito integral de los objetivos planteados."
        else:
            txt_ia = objetivos_especificos_prompt
            txt_ia = re.sub(r"(?i)unidad de " + re.escape(unidad), f"unidad {unidad.upper()}", txt_ia)
            txt_ia = re.sub(r"(?i)unidad de ", f"unidad ", txt_ia)
            
            lineas = [l.strip() for l in txt_ia.splitlines() if l.strip()]
            lista_objetivos = []
            for linea in lineas:
                l_limpia = re.sub(r'^([•\\-\\*]|\\d+[\\.\\)])\\s*', '', linea)
                if l_limpia:
                    lista_objetivos.append(l_limpia)
            
            if len(lista_objetivos) < 3:
                obj1 = f"Implementar de manera efectiva las actividades..."
                obj2 = f"Fortalecer las capacidades técnicas..."
                obj3 = f"Dar seguimiento sistemático..."
            else:
                obj1 = lista_objetivos[0]
                obj2 = lista_objetivos[1] if len(lista_objetivos) > 1 else "Fortalecer las capacidades..."
                obj3 = lista_objetivos[2] if len(lista_objetivos) > 2 else "Evaluar y documentar..."

        # 2.5 Procesar Conclusiones
        if conclusiones_raw.startswith("ERROR"):
            conc1 = "Se ha logrado alcanzar un nivel de ejecución altamente satisfactorio durante el periodo evaluado, logrando completar la totalidad de las actividades planificadas con un alto grado de precisión técnica. La coordinación efectiva entre los diferentes actores involucrados permitió optimizar los tiempos de respuesta y garantizar que los resultados obtenidos se alineen perfectamente con los objetivos estratégicos definidos para esta etapa del proyecto institucional."
            conc2 = "La implementación de las estrategias técnicas en las actividades desarrolladas ha fortalecido significativamente la capacidad operativa del área, evidenciando una mejora tangible en la calidad de los productos entregados. El compromiso del personal técnico y la correcta administración de los insumos tecnológicos han sido pilares fundamentales para mantener la continuidad de los procesos y superar los retos encontrados durante el transcurso del mes laboral."
            conc3 = "Se recomienda continuar con el esquema de seguimiento y monitoreo actual, ya que ha demostrado ser la herramienta más eficaz para detectar desviaciones de manera temprana y asegurar la transparencia en el reporte de avances. Es imperativo consolidar las lecciones aprendidas durante este ciclo para replicar las buenas prácticas en los periodos subsiguientes, garantizando así la sostenibilidad y el impacto positivo de las intervenciones realizadas."
        else:
            txt_ia = conclusiones_raw
            txt_ia = re.sub(r"(?i)unidad de " + re.escape(unidad), f"unidad {unidad.upper()}", txt_ia)
            txt_ia = re.sub(r"(?i)unidad de ", f"unidad ", txt_ia)
            
            lineas = [l.strip() for l in txt_ia.splitlines() if l.strip()]
            lista_conclusiones = [re.sub(r'^([•\-\*]|\d+[\.\)])\s*', '', l) for l in lineas]
            while len(lista_conclusiones) < 3:
                lista_conclusiones.append("Se continúa trabajando de manera diligente en el cumplimiento de los objetivos establecidos, asegurando que cada proceso técnico sea documentado correctamente para facilitar la auditoría posterior y el análisis de impacto de las actividades desarrolladas en beneficio del proyecto.")
            conc1, conc2, conc3 = lista_conclusiones[:3]
    
    if lista_meses and anio_manual:
        if len(lista_meses) == 1:
            mes_texto = lista_meses[0]
        else:
            meses_ordenados = sorted(lista_meses, key=lambda x: meses_map.get(x, 0))
            if len(meses_ordenados) == 2:
                mes_texto = f"{meses_ordenados[0]} y {meses_ordenados[1]}"
            else:
                mes_texto = f"{meses_ordenados[0]} - {meses_ordenados[-1]}"
            
        mes_español = mes_texto
        año_actual = str(anio_manual)
    else:
        fecha_actual = datetime.now()
        mes_actual = fecha_actual.strftime("%B")
        año_actual = fecha_actual.strftime("%Y")
        meses_español = {
            "January": "Enero", "February": "Febrero", "March": "Marzo", "April": "Abril",
            "May": "Mayo", "June": "Junio", "July": "Julio", "August": "Agosto",
            "September": "Septiembre", "October": "Octubre", "November": "Noviembre", "December": "Diciembre"
        }
        mes_español = meses_español.get(mes_actual, mes_actual)

    # 3. Llenar Plantilla
    ruta_plantilla = os.getenv("PLANTILLA_PATH")
    if not ruta_plantilla:
        ruta_plantilla = os.path.join(RESOURCES_DIR, "plantilla_informe.docx")
    
    if not os.path.exists(ruta_plantilla):
        logger.error(f"No se encontró la plantilla de Word en: {ruta_plantilla}")
        return

    doc = Document(ruta_plantilla)
    llenar_tabla_actividades(doc, actividades, proyecto)

    datos = {
        "{{parrafo_unidad}}": parrafo_unidad,
        "{{objetivo_general}}": objetivo_general,
        "{{objetivo_especifico_l}}": obj1,
        "{{objetivo_especifico_2}}": obj2,
        "{{objetivo_especifico_3}}": obj3,
        "{{conclusion_I}}": conc1,
        "{{conclusion_2}}": conc2,
        "{{conclusion_3}}": conc3,
        "{{NOMBRE_TECNICO}}": nombre.upper(),
        "{{unidad}}": unidad.upper(),
        "XXXX": unidad.upper(),
        "{{mes_año}}": f"{mes_español} {año_actual}",
        "NOMBRE DEL TÉCNICO": nombre.upper(),
        "UNIDAD XXXX": f"UNIDAD {unidad.upper()}",
        "Mes": mes_español,
        "Año": año_actual,
        "{{nombre_proyecto}}": proyecto.upper(),
        "{{proyecto}}": proyecto.upper(),
        "{{PROYECTO}}": proyecto.upper(),
        "{{nombre_del_proyecto}}": proyecto.upper(),
        "DINAMICA": proyecto.upper(),
        "DINÁMICA": proyecto.upper(),
    }
    
    reemplazar_placeholders_globales(doc, datos)
    
    # 2.8 Insertar Galería Fotográfica si existen imágenes
    if imagenes:
        insertar_galeria_fotografica(doc, imagenes, contexto_ia, proyecto, img_descs, mes_español, año_actual)
    
    # Ajustes de paginación para respetar la estructura solicitada
    ajustar_formato_paginacion(doc)
    
    nombre_archivo = f"Formato de Informe Mensual ({nombre}) {proyecto}.docx"
    
    if ruta_personalizada:
        try:
            ruta_personalizada = os.path.abspath(ruta_personalizada)
            if os.path.isdir(ruta_personalizada):
                ruta_completa = os.path.join(ruta_personalizada, nombre_archivo)
            else:
                ruta_completa = ruta_personalizada
        except Exception:
             ruta_completa = os.path.abspath(nombre_archivo)
    else:
        ruta_completa = os.path.abspath(nombre_archivo)

    # Lógica para evitar sobrescribir (Nombre (1).docx, Nombre (2).docx, etc.)
    if os.path.exists(ruta_completa):
        base, ext = os.path.splitext(ruta_completa)
        counter = 1
        while os.path.exists(f"{base} ({counter}){ext}"):
            counter += 1
        ruta_completa = f"{base} ({counter}){ext}"
        
    # Aplicar interlineado 1.15 a todos los párrafos que NO sean de la galería
    for parrafo in doc.paragraphs:
        xml_content = parrafo._element.xml
        if 'w:instrText' in xml_content and 'TOC' in xml_content:
            continue
        style_name = parrafo.style.name if parrafo.style else ""
        if any(x in style_name for x in ["TOC", "Índice", "Index"]):
            continue
        configurar_formato(parrafo, line_spacing=1.15)
        
        # Evitar que el párrafo de antecedentes se parta entre dos páginas
        if "{{parrafo_unidad}}" in parrafo.text or "ANTECEDENTES" in parrafo.text.upper():
            configurar_formato(parrafo, keep_together=True, keep_with_next=True, line_spacing=1.15)

    for tabla in doc.tables:
        # Detectar si es la tabla de galería para NO poner interlineado 1.15
        es_galeria = any("XX/I/I" in c.text or "XX/XXXX/XXXX" in c.text for r in tabla.rows for c in r.cells)
        if es_galeria: continue

        for fila in tabla.rows:
            for celda in fila.cells:
                for parrafo in celda.paragraphs:
                    configurar_formato(parrafo, line_spacing=1.15)
                    # No se fuerza justificación: se respeta el formato original de la plantilla

    # ELIMINACIÓN AGRESIVA DE CUALQUIER RESALTADO (AMARILLO) RESTANTE
    for p in doc.paragraphs:
        for r in p.runs:
            r.font.highlight_color = None
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        r.font.highlight_color = None

    # Eliminar última página en blanco antes de guardar
    eliminar_ultima_pagina_en_blanco(doc)

    doc.save(ruta_completa)
    logger.info(f"Reporte generado exitosamente en: {ruta_completa}")
    
    threading.Thread(target=actualizar_toc_background, args=(ruta_completa,)).start()
    logger.info("Iniciada actualización de índice en segundo plano...")
    
    return ruta_completa

def actualizar_toc_background(ruta_completa):
    """Actualiza la Tabla de Contenido usando Word en segundo plano (Solo Windows)."""
    if os.name != 'nt' or os.getenv("SKIP_WORD_UPDATE", "False").lower() == "true":
        return

    # Esperamos 5 segundos (suficiente para liberar el archivo)
    logger.info(f"HILO INICIADO: Esperando 5s para procesar {os.path.basename(ruta_completa)}")
    threading.Event().wait(5) 
    
    try:
        if pythoncom is not None:
            pythoncom.CoInitialize()
        word = None
        doc_word = None
        try:
            if win32com is not None:
                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
            else:
                logger.warning("No se pudo iniciar Word: win32com no está disponible.")
                return
            
            ruta_win = os.path.normpath(os.path.abspath(ruta_completa))
            logger.info(f"Abriendo para TOC: {ruta_win}")
            doc_word = word.Documents.Open(ruta_win)
            
            # Forzar vista de diseño de impresión (wdPrintView = 3) para mostrar encabezados
            try:
                word.ActiveWindow.View.Type = 3 
            except Exception: pass

            # 1. Sincronización completa
            doc_word.Repaginate()
            doc_word.Fields.Update()
            
            # 2. Forzar actualización de TOCs
            count = doc_word.TablesOfContents.Count
            logger.info(f"TOCs encontradas: {count}")
            
            if count > 0:
                for toc in doc_word.TablesOfContents:
                    toc.Update()
                    try:
                        toc.Range.Font.ColorIndex = 1
                        toc.Range.Font.Bold = True
                    except Exception: pass
            
            doc_word.Save() 
            logger.info("ACTUALIZACIÓN DE ÍNDICE Y VISTA EXITOSA")
            
        except Exception as e_inner:
            logger.error(f"ERROR EN HILO WORD: {str(e_inner)}")
        finally:
            if doc_word: # type: ignore
                try: doc_word.Close(SaveChanges=True) # type: ignore
                except Exception: pass
            if word: # type: ignore
                try: word.Quit() # type: ignore
                except Exception: pass
            if pythoncom is not None:
                pythoncom.CoUninitialize() # type: ignore
            
    except Exception as e:
        logger.error(f"ERROR CRÍTICO HILO: {str(e)}")

def main(codigo_especifico=None, ruta_guardado=None, lista_meses=None, anio_manual=None, imagenes=None, img_descs=None, id_proyecto=1):
    conexion = conectar_bd()
    if not conexion:
        return

    try:
        cursor = conexion.cursor(buffered=True)
        
        # Obtener nombre del proyecto desde la BD
        nombre_proyecto = None
        try:
            cursor.execute("SELECT nombre FROM proyectos WHERE id_proyecto = %s LIMIT 1", (id_proyecto,))
            row = cursor.fetchone()
            if row and row[0]:
                nombre_proyecto = row[0].upper()
                logger.info(f"Proyecto identificado: {nombre_proyecto} (id={id_proyecto})")
            else:
                nombre_proyecto = "PROYECTO DINÁMICA"
                logger.warning(f"No se encontró proyecto con id={id_proyecto}, usando nombre por defecto.")
        except Exception as e:
            nombre_proyecto = "PROYECTO DINÁMICA"
            logger.warning(f"Error consultando nombre de proyecto: {e}")
        
        if codigo_especifico:
            cursor.execute("SELECT codigo, nombre_del_tecnico, nombre_del_proyecto, unidad FROM tecnicos_de_proyectos WHERE codigo = %s", (codigo_especifico,))
        else:
            cursor.execute("SELECT codigo, nombre_del_tecnico, nombre_del_proyecto, unidad FROM tecnicos_de_proyectos")
            
        tecnicos = cursor.fetchall()
        cursor.execute("""
            SELECT descripcion, meta, ejecucion, avances, fecha_inicio 
            FROM actividades 
            WHERE fk_proyecto_id = %s
        """, (id_proyecto,))
        actividades_comunes = cursor.fetchall()

        if not actividades_comunes:
            msg = f"No se encontraron actividades para el proyecto {id_proyecto}. Asegúrate de que el proyecto tenga actividades registradas en la base de datos."
            logger.error(msg)
            raise ValueError(msg)

        if not ruta_guardado:
            ruta_guardado = OUTPUT_PATH
            if not os.path.exists(ruta_guardado):
                os.makedirs(ruta_guardado)
            logger.info(f"Ruta de guardado por defecto: {ruta_guardado}")

        generated_files = []
        for tec in tecnicos:
            actual_path = generar_reporte_por_tecnico(cursor, tec, ruta_guardado, actividades_comunes, lista_meses, anio_manual, imagenes, img_descs, nombre_proyecto)
            generated_files.append(actual_path)
            
        return generated_files

    except Exception as e:
        logger.error(f"Error general: {e}")
        raise e
    finally:
        if conexion and conexion.is_connected():
            conexion.close()


if __name__ == "__main__":
    main()
