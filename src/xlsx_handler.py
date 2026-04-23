import re
from openpyxl.styles import Font, PatternFill, Alignment
from src.constants import thin_border, COLOR_FONT_DARK, COLOR_FONT_LIGHT, COLOR_WHITE, COLOR_HEADER_BG

# ─── Utilidades XLSX ───────────────────────────────────────────────────────────

def clean_value(value):
    """Elimina caracteres de control ilegales para openpyxl."""
    if not isinstance(value, str):
        return value
    value = re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', '', value)
    value = value.replace('\v', '\n').replace('\f', '\n')
    return value


def apply_header(ws, row, col, value, bg=COLOR_HEADER_BG, font_color=COLOR_FONT_LIGHT,
                    bold=True, size=11, wrap=True, merge_to=None):
    """Aplica formato de cabecera a una celda."""
    value = clean_value(value)
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(bold=bold, color=font_color, size=size, name="Arial")
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    cell.border = thin_border()
    if merge_to:
        ws.merge_cells(
            start_row=row, start_column=col,
            end_row=merge_to[0], end_column=merge_to[1]
        )
    return cell


def data_cell(ws, row, col, value, bg=COLOR_WHITE, bold=False, size=10,
                halign="left", wrap=True):
    """Aplica formato de celda de datos."""
    value = clean_value(value)
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(bold=bold, color=COLOR_FONT_DARK, size=size, name="Arial")
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=halign, vertical="top", wrap_text=wrap)
    cell.border = thin_border()
    return cell


# ─── Parsing XLSX ─────────────────────────────────────────────────────────────

def parse_detalle(ws):
    """
    Lee la hoja 'Detalle por diapositiva' y devuelve:
        textbox_map: {(shape_name, slide_num, order): texto}
        table_map:   {(shape_name, slide_num, order): {(fila, col): valor}}
        chart_map:   {(shape_name, slide_num, order): list(list)}
    """
    textbox_map = {}
    table_map   = {}
    chart_map   = {}

    # Regex para detectar banners y cabeceras
    re_slide   = re.compile(r'Diapositiva\s+(\d+)\s+[—-]')
    re_element = re.compile(r'\[(\d+)\]\s+(Tabla|Cuadro de texto|Gráfico):\s+(.+)')

    current_slide  = None
    current_order  = None
    current_type   = None
    current_name   = None
    current_rows   = []
    in_element     = False

    def flush():
        if not in_element or current_slide is None:
            return
        key = (current_name, current_slide, current_order)
        if current_type == "Cuadro de texto":
            if current_rows:
                textbox_map[key] = str(current_rows[0])
        elif current_type == "Tabla":
            cell_dict = {}
            for r_idx, row_data in enumerate(current_rows):
                for c_idx, val in enumerate(row_data):
                    if val is not None:
                        cell_dict[(r_idx, c_idx)] = str(val)
            if cell_dict:
                table_map[key] = cell_dict
        elif current_type == "Gráfico":
            if current_rows:
                chart_map[key] = current_rows

    rows = list(ws.iter_rows(values_only=True))

    for row in rows:
        col0 = row[0]
        col0_str = str(col0).strip() if col0 is not None else ""

        # Banner de diapositiva
        m_slide = re_slide.search(col0_str)
        if m_slide and all(c is None for c in row[1:]):
            flush()
            current_slide  = int(m_slide.group(1))
            current_order, current_type, current_name = None, None, None
            current_rows, in_element = [], False
            continue

        # Cabecera de elemento
        m_elem = re_element.search(col0_str)
        if m_elem and all(c is None for c in row[1:]):
            flush()
            current_order  = int(m_elem.group(1))
            current_type   = m_elem.group(2)
            current_name   = m_elem.group(3).strip()
            current_rows, in_element = [], True
            continue

        # Fila vacía: cierra el elemento actual
        if all(c is None for c in row):
            if in_element:
                flush()
                in_element, current_rows = False, []
            continue

        # Fila de datos
        if in_element:
            if current_type == "Cuadro de texto":
                current_rows.append(col0)
            elif current_type in ("Tabla", "Gráfico"):
                row_data = [c for c in row]
                while row_data and row_data[-1] is None:
                    row_data.pop()
                if row_data:
                    current_rows.append(row_data)

    flush()
    return textbox_map, table_map, chart_map
