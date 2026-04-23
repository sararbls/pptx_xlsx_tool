import openpyxl
from pptx import Presentation

from src.pptx_handler import (
    build_shape_index, get_shape_current_text, get_cell_current_text,
    replace_text_preserving_format, replace_table_cell_preserving_format
)
from pptx.chart.data import CategoryChartData, XyChartData, BubbleChartData
from pptx.enum.chart import XL_CHART_TYPE
from src.xlsx_handler import parse_detalle

def rellenar_pptx(plantilla_path, excel_path, salida_path):
    """Actualiza una plantilla PPTX con datos de un Excel."""
    prs = Presentation(plantilla_path)
    # Cargamos con data_only=True para leer valores finales de fórmulas
    wb  = openpyxl.load_workbook(excel_path, data_only=True)
    ws  = wb["Detalle por diapositiva"]

    print("📖  Leyendo 'Detalle por diapositiva'...")
    textbox_map, table_map, chart_map = parse_detalle(ws)
    
    debug_log = []

    print("🗂️   Indexando shapes del PPTX...")
    shape_index = build_shape_index(prs)

    cambios = 0

    for key, shape in shape_index.items():
        shape_name, slide_idx, order = key

        # ── Cuadro de texto ──────────────────────────────────────────
        if shape.has_text_frame and key in textbox_map:
            nuevo  = str(textbox_map[key]).strip()
            actual = get_shape_current_text(shape).strip()
            
            if nuevo != actual:
                print(f"  ✏️  Actualizando texto: Slide {slide_idx} | {shape_name}")
                replace_text_preserving_format(shape.text_frame, nuevo)
                cambios += 1

        # ── Tabla ────────────────────────────────────────────────────
        elif shape.has_table and key in table_map:
            cell_data = table_map[key]
            table     = shape.table
            for (fila, col), nuevo in cell_data.items():
                if fila < len(table.rows) and col < len(table.columns):
                    actual = get_cell_current_text(table, fila, col).strip()
                    nuevo_str = str(nuevo).strip()
                    if nuevo_str != actual:
                        replace_table_cell_preserving_format(table.cell(fila, col), nuevo_str)
                        cambios += 1
        
        # ── Gráfico ──────────────────────────────────────────────────
        elif shape.has_chart and key in chart_map:
            excel_rows = chart_map[key]
            chart = shape.chart
            
            if not excel_rows or len(excel_rows) < 2:
                continue

            try:
                # Identificar tipo de gráfico
                chart_type_str = str(chart.chart_type)
                is_xy = "XY_SCATTER" in chart_type_str
                is_bubble = "BUBBLE" in chart_type_str
                
                # Categorías / Valores X (mantenemos tipo original si es posible)
                cats = [r[0] for r in excel_rows[1:]]
                # Limpiar categorías de objetos raros
                cats = [c if "<pptx.chart.data" not in str(c) else f"Cat {i+1}" for i, c in enumerate(cats)]
                
                series_names = [str(n).strip() if n else f"Serie {i+1}" for i, n in enumerate(excel_rows[0][1:])]
                
                if is_xy:
                    chart_data = XyChartData()
                elif is_bubble:
                    chart_data = BubbleChartData()
                else:
                    chart_data = CategoryChartData()
                    chart_data.categories = cats
                
                for i, s_name in enumerate(series_names):
                    col_idx = i + 1
                    series_values = []
                    for r in excel_rows[1:]:
                        val = r[col_idx] if col_idx < len(r) else None
                        # Limpieza de valores numéricos
                        if val is not None and not isinstance(val, (int, float)):
                            try:
                                val = float(str(val).replace(',', '.'))
                            except:
                                val = None
                        series_values.append(val)
                    
                    if is_xy:
                        series = chart_data.add_series(s_name)
                        for x, y in zip(cats, series_values):
                            series.add_data_point(x, y)
                    elif is_bubble:
                        # Para burbujas, el tercer valor (tamaño) es difícil de inferir del formato tabla actual
                        # pero al menos inyectamos X e Y.
                        series = chart_data.add_series(s_name)
                        for x, y in zip(cats, series_values):
                            series.add_data_point(x, y, 10) # Tamaño por defecto 10
                    else:
                        chart_data.add_series(s_name, series_values)
                
                # Inyectar datos
                chart.replace_data(chart_data)
                cambios += 1
                print(f"  📊  Slide {slide_idx} [{order}] '{shape_name}': Datos inyectados")

            except Exception as e:
                debug_log.append(f"ERROR Slide {slide_idx} | {shape_name}: {str(e)}")

    if debug_log:
        with open("debug_charts.txt", "w", encoding="utf-8") as f:
            f.write("=== LOG DE ERRORES DE GRÁFICOS ===\n")
            f.write("\n".join(debug_log))

    if cambios > 0:
        prs.save(salida_path)
        print(f"\n✅  Proceso finalizado. Se han aplicado {cambios} cambios.")
    else:
        print("\nℹ️  No se detectaron cambios (el Excel y el PPTX ya son iguales).")
