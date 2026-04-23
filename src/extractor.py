from pptx import Presentation
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from src.constants import (
    COLOR_HEADER_BG, COLOR_SLIDE_BG, COLOR_TEXTBOX_BG,
    COLOR_TABLE_BG, COLOR_TABLE_CELL, COLOR_WHITE, COLOR_FONT_DARK
)
from src.pptx_handler import get_shape_text, get_table_data, get_chart_data
from src.xlsx_handler import apply_header, data_cell

def extract_from_pptx(pptx_path):
    """Recorre las diapositivas y extrae cuadros de texto, tablas y gráficos."""
    prs = Presentation(pptx_path)
    results = []

    for slide_idx, slide in enumerate(prs.slides, start=1):
        slide_title = slide.shapes.title.text.strip() if slide.shapes.title else ""
        element_order = 0

        for shape in slide.shapes:
            if shape.has_table:
                element_order += 1
                results.append({
                    "slide_num": slide_idx,
                    "slide_title": slide_title,
                    "element_order": element_order,
                    "element_type": "Tabla",
                    "element_name": shape.name,
                    "content": get_table_data(shape),
                })
            elif shape.has_chart:
                element_order += 1
                results.append({
                    "slide_num": slide_idx,
                    "slide_title": slide_title,
                    "element_order": element_order,
                    "element_type": "Gráfico",
                    "element_name": shape.name,
                    "content": get_chart_data(shape),
                })
            elif shape.has_text_frame:
                if shape == slide.shapes.title:
                    continue
                text = get_shape_text(shape)
                if not text:
                    continue
                element_order += 1
                results.append({
                    "slide_num": slide_idx,
                    "slide_title": slide_title,
                    "element_order": element_order,
                    "element_type": "Cuadro de texto",
                    "element_name": shape.name,
                    "content": text,
                })
    return results

def write_excel(data, output_path):
    """Genera el Excel con las hojas Resumen y Detalle."""
    wb = Workbook()
    
    # ── Hoja 1: Resumen ───────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Resumen"
    headers = ["Diapositiva", "Título diapositiva", "Nº elemento", "Tipo", "Nombre forma", "Contenido / Celda", "Valor celda"]
    
    for col, h in enumerate(headers, start=1):
        apply_header(ws_sum, 1, col, h, size=10)

    row = 2
    for item in data:
        base_vals = [item["slide_num"], item["slide_title"], item["element_order"], item["element_type"], item["element_name"]]
        
        if item["element_type"] == "Cuadro de texto":
            bg = COLOR_TEXTBOX_BG
            for col_idx, val in enumerate(base_vals + ["—", item["content"]], start=1):
                data_cell(ws_sum, row, col_idx, val, bg=bg, bold=(col_idx == 1),
                          halign="center" if col_idx in (1, 3) else "left")
            row += 1
        elif item["element_type"] in ("Tabla", "Gráfico"):
            bg_base = COLOR_TABLE_BG if item["element_type"] == "Tabla" else COLOR_SLIDE_BG # Diferenciar color
            for r_idx, table_row in enumerate(item["content"]):
                for c_idx, cell_val in enumerate(table_row):
                    if item["element_type"] == "Tabla":
                        coord = f"Fila {r_idx+1} × Col {c_idx+1}"
                        bg_cell = COLOR_TABLE_BG if r_idx == 0 else COLOR_TABLE_CELL
                    else: # Gráfico
                        coord = f"Dato {r_idx+1} × {c_idx+1}"
                        bg_cell = COLOR_SLIDE_BG if r_idx == 0 else COLOR_WHITE
                    
                    for col_idx, val in enumerate(base_vals + [coord, cell_val], start=1):
                        data_cell(ws_sum, row, col_idx, val, bg=bg_cell, bold=(r_idx==0 or col_idx==1),
                                  halign="center" if col_idx in (1, 3) else "left")
                    row += 1

    for i, w in enumerate([12, 30, 12, 18, 25, 22, 60], start=1):
        ws_sum.column_dimensions[get_column_letter(i)].width = w
    ws_sum.freeze_panes = "A2"

    # ── Hoja 2: Detalle por diapositiva ───────────────────────────────
    ws_det = wb.create_sheet("Detalle por diapositiva")
    det_row = 1
    slides = {}
    for item in data:
        slides.setdefault(item["slide_num"], []).append(item)

    for slide_num, items in slides.items():
        slide_title = items[0]["slide_title"] or f"Diapositiva {slide_num}"
        apply_header(ws_det, det_row, 1, f"  Diapositiva {slide_num}  —  {slide_title}", bg=COLOR_SLIDE_BG, size=12, merge_to=(det_row, 6))
        det_row += 1

        for item in items:
            if item["element_type"] == "Cuadro de texto":
                bg_h = COLOR_TEXTBOX_BG
            elif item["element_type"] == "Tabla":
                bg_h = COLOR_TABLE_BG
            else: # Gráfico
                bg_h = COLOR_SLIDE_BG

            apply_header(ws_det, det_row, 1, f"  [{item['element_order']}] {item['element_type']}: {item['element_name']}",
                         bg=bg_h, font_color=COLOR_FONT_DARK, bold=True, size=10, merge_to=(det_row, 6))
            det_row += 1

            if item["element_type"] == "Cuadro de texto":
                data_cell(ws_det, det_row, 1, item["content"], bg=COLOR_WHITE, wrap=True)
                ws_det.merge_cells(start_row=det_row, start_column=1, end_row=det_row, end_column=6)
                det_row += 1
            else: # Tabla o Gráfico
                num_cols = max(len(r) for r in item["content"])
                for r_idx, table_row in enumerate(item["content"]):
                    for c_idx in range(num_cols):
                        val = table_row[c_idx] if c_idx < len(table_row) else ""
                        if item["element_type"] == "Tabla":
                            bg = COLOR_TABLE_BG if r_idx == 0 else COLOR_TABLE_CELL
                        else: # Gráfico
                            bg = COLOR_SLIDE_BG if r_idx == 0 else COLOR_WHITE
                        data_cell(ws_det, det_row, c_idx + 1, val, bg=bg, bold=(r_idx == 0), wrap=True)
                    det_row += 1
            det_row += 1
        det_row += 1

    for i in range(1, 7):
        ws_det.column_dimensions[get_column_letter(i)].width = 30
    ws_det.freeze_panes = "A1"
    
    wb.save(output_path)
