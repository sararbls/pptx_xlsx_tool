import openpyxl
from pptx import Presentation
from src.pptx_handler import build_shape_index

def diagnostico(pptx_path, excel_path):
    wb = openpyxl.load_workbook(excel_path)
    resumen = wb["Resumen"]
    
    print("\n=== ANÁLISIS DEL EXCEL (Resumen) ===")
    # Mostrar una muestra de las filas relevantes del resumen
    for i, row in enumerate(resumen.iter_rows(min_row=437, max_row=457, values_only=True)):
        print(f"  Fila {i+1}: {row}")

    prs = Presentation(pptx_path)
    print("\n=== ÍNDICE DE SHAPES DEL PPTX ===")
    shape_index = build_shape_index(prs)
    print(f"  Total shapes indexados: {len(shape_index)}")
    
    # Mostrar los primeros 10 elementos del índice
    for i, (key, shape) in enumerate(list(shape_index.items())[:10]):
        shape_name, slide_idx, order = key
        print(f"  - Slide {slide_idx} [{order}]: {shape_name} (tipo: {'Tabla' if shape.has_table else 'Texto'})")

if __name__ == "__main__":
    # Estos valores son de ejemplo, el usuario debería cambiarlos o usarse como test
    pptx_path = r"data/Hospitales_Diagnóstico de reputación 2025 - Servicios clínicos.pptx"
    excel_path = r"processed_data/Hospitales_Diagnóstico de reputación 2025 - Servicio Clínico.xlsx"
    
    import os
    if os.path.exists(pptx_path) and os.path.exists(excel_path):
        diagnostico(pptx_path, excel_path)
    else:
        print("⚠️  Archivos de ejemplo no encontrados para diagnóstico.")
