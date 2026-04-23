from openpyxl.styles import Side, Border

# ─── Paleta de colores ────────────────────────────────────────────────────────
COLOR_HEADER_BG   = "1F4E79"   # azul oscuro  → cabecera principal
COLOR_SLIDE_BG    = "2E75B6"   # azul medio   → fila de diapositiva
COLOR_TEXTBOX_BG  = "D6E4F0"   # azul claro   → cuadro de texto
COLOR_TABLE_BG    = "E2EFDA"   # verde claro  → tabla
COLOR_TABLE_CELL  = "F2F9EE"   # verde muy cl → celda de tabla
COLOR_WHITE       = "FFFFFF"
COLOR_FONT_LIGHT  = "FFFFFF"
COLOR_FONT_DARK   = "1A1A1A"


def thin_border():
    s = Side(style="thin", color="AAAAAA")
    return Border(left=s, right=s, top=s, bottom=s)
