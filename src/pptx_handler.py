
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx.util import Pt

# ─── Extraction PPTX ─────────────────────────────────────────────────────────

def get_shape_text(shape):
    """Devuelve el texto de un cuadro de texto (tf), limpio."""
    if not shape.has_text_frame:
        return ""
    lines = []
    for para in shape.text_frame.paragraphs:
        line = "".join(run.text for run in para.runs).strip()
        if line:
            lines.append(line)
    return "\n".join(lines)


def get_table_data(shape):
    """Devuelve lista de listas con el contenido de cada celda."""
    table = shape.table
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            text = str(cell.text).strip().replace("\n", " ")
            cells.append(text)
        rows.append(cells)
    return rows


def get_chart_data(shape):
    """
    Extrae los datos de un gráfico como una lista de listas (estilo tabla).
    Fila 1: ["", Serie1, Serie2, ...]
    Filas siguientes: [Categoría/X, Val1, Val2, ...]
    """
    chart = shape.chart
    
    # Identificar si es un gráfico de dispersión (XY) o burbujas
    is_xy = "XY_SCATTER" in str(chart.chart_type) or "BUBBLE" in str(chart.chart_type)
    
    series = chart.series
    if not series:
        return []

    # Obtener categorías (o valores X para dispersión)
    categories = []
    if is_xy:
        # Para dispersión, usamos los valores X de la primera serie como "categorías"
        # Nota: Esto asume que todas las series comparten los mismos valores X
        try:
            # En XY, 'values' suelen ser Y, y 'x_values' son X.
            if hasattr(series[0], 'x_values'):
                categories = list(series[0].x_values)
            else:
                categories = list(series[0].values) if hasattr(series[0], 'values') else []
        except:
            categories = ["X"] * 10
    else:
        # Para gráficos de categorías (Bar, Column, Line, Pie, Doughnut)
        try:
            plots = chart.plots
            raw_categories = plots[0].categories
            for c in raw_categories:
                label = c.label if hasattr(c, 'label') else c
                # Si el label es un objeto extraño de pptx, intentamos convertirlo
                if "<pptx.chart.data" in str(label):
                    label = "Cat " + str(len(categories) + 1)
                categories.append(label)
        except Exception as e:
            print(f"Error extrayendo categorías: {e}")
            categories = ["Error"] * 10
    
    # Crear encabezado: vacío + nombres de series
    header = [""] + [str(s.name) if s.name else f"Serie {i+1}" for i, s in enumerate(series)]
    rows = [header]
    
    # Crear filas
    for i, cat in enumerate(categories):
        row = [cat]
        for s in series:
            try:
                # En XY, values son Y. En categorías, values son los valores.
                val = s.values[i]
                # Asegurar que los valores sean números o None, nunca objetos raros
                if val is not None and not isinstance(val, (int, float)):
                    try: val = float(str(val))
                    except: val = None
                row.append(val)
            except (IndexError, TypeError):
                row.append(None)
        rows.append(row)
    return rows


# ─── Update PPTX (Preserving Format) ──────────────────────────────────────────

def get_shape_current_text(shape):
    """Obtiene el texto actual de un shape para comparación."""
    return get_shape_text(shape)


def get_cell_current_text(table, fila, col):
    """Obtiene el texto actual de una celda de tabla."""
    return str(table.cell(fila, col).text).strip()

def _get_paragraph_font_size(paragraph):
    """Intenta obtener el tamano de fuente base del parrafo, incluso desde XML."""
    if paragraph.font.size is not None:
        return paragraph.font.size

    # Fallback a propiedades de parrafo serializadas en OOXML.
    for tag in ("pPr", "endParaRPr"):
        node = paragraph._p.find(qn(f"a:{tag}"))
        if node is None:
            continue
        if tag == "pPr":
            node = node.find(qn("a:defRPr"))
            if node is None:
                continue
        sz = node.get("sz")
        if sz:
            try:
                return Pt(int(sz) / 100.0)
            except ValueError:
                pass
    return None

def _apply_base_paragraph_style_to_new_run(paragraph, run):
    """Asegura que un run nuevo herede el tamano/nombre base del parrafo."""
    base_size = _get_paragraph_font_size(paragraph)
    if base_size is not None:
        run.font.size = base_size
    if paragraph.font.name is not None:
        run.font.name = paragraph.font.name


def replace_text_preserving_format(text_frame, nuevo_texto):
    """Reemplaza el texto de un text_frame preservando el formato lo mejor posible."""
    all_runs = []
    for para in text_frame.paragraphs:
        for run in para.runs:
            all_runs.append(run)
    
    if not all_runs:
        if text_frame.paragraphs:
            target_paragraph = text_frame.paragraphs[0]
        else:
            target_paragraph = text_frame.add_paragraph()
        new_run = target_paragraph.add_run()
        _apply_base_paragraph_style_to_new_run(target_paragraph, new_run)
        new_run.text = str(nuevo_texto)
        return
    
    # Colocamos todo el texto en el primer run del primer párrafo para mantener su estilo
    all_runs[0].text = str(nuevo_texto)
    
    # Vaciamos el resto de runs para que no se duplique el texto
    for i in range(1, len(all_runs)):
        all_runs[i].text = ""
    
    # Si había más de un párrafo, los eliminamos para evitar saltos de línea vacíos extraños
    # pero mantenemos el primero que ahora contiene todo el texto
    while len(text_frame.paragraphs) > 1:
        p = text_frame.paragraphs[-1]
        p_element = p._p
        p_element.getparent().remove(p_element)


def replace_table_cell_preserving_format(cell, nuevo_valor):
    """Reemplaza el texto de una celda de tabla preservando el formato."""
    all_runs = []
    for para in cell.text_frame.paragraphs:
        for run in para.runs:
            all_runs.append(run)
    
    if all_runs:
        all_runs[0].text = str(nuevo_valor)
        for run in all_runs[1:]:
            run.text = ""
    else:
        if cell.text_frame.paragraphs:
            target_paragraph = cell.text_frame.paragraphs[0]
        else:
            target_paragraph = cell.text_frame.add_paragraph()
        new_run = target_paragraph.add_run()
        _apply_base_paragraph_style_to_new_run(target_paragraph, new_run)
        new_run.text = str(nuevo_valor)


# ─── Indexación ───────────────────────────────────────────────────────────────

def build_shape_index(prs):
    """
    Recorre el PPTX y devuelve un índice {(shape_name, slide_num, order): shape}
    siguiendo la lógica de extracción original.
    """
    index = {}
    for slide_idx, slide in enumerate(prs.slides, start=1):
        element_order = 0
        
        # Título de la diapositiva (si existe)
        slide_title_shape = slide.shapes.title
        
        for shape in slide.shapes:
            if shape.has_table:
                element_order += 1
                index[(shape.name, slide_idx, element_order)] = shape
            elif shape.has_chart:
                element_order += 1
                index[(shape.name, slide_idx, element_order)] = shape
            elif shape.has_text_frame:
                if shape == slide_title_shape:
                    continue
                element_order += 1
                index[(shape.name, slide_idx, element_order)] = shape
    return index
