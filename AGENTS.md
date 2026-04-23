# Proyecto: PPTX a XLSX y Viceversa (Refactorizado)

Este proyecto proporciona un flujo de trabajo bidireccional para extraer contenido (cuadros de texto y tablas) de presentaciones de PowerPoint a Excel y rellenar presentaciones a partir de los datos modificados en Excel, preservando el formato original.

## Arquitectura

El proyecto está organizado en una estructura modular dentro de `src/`:

- `src/constants.py`: Estilos compartidos, colores y configuraciones visuales.
- `src/pptx_handler.py`: Lógica para leer, buscar e indexar formas dentro de archivos PPTX.
- `src/xlsx_handler.py`: Lógica para dar formato a celdas de Excel y procesar la hoja "Detalle".
- `src/extractor.py`: Flujo de alto nivel para la extracción de PPTX -> XLSX.
- `src/refiller.py`: Flujo de alto nivel para el rellenado de XLSX -> PPTX.
- `src/gui_handler.py`: Implementación de la interfaz gráfica moderna usando `customtkinter`.
- `main.py`: Punto de entrada unificado para CLI y GUI.

## Flujos de Trabajo Principales

### 1. Extracción de PPTX a XLSX
- **Comando**: `uv run main.py extract <entrada.pptx> [-o salida.xlsx]`
- **Acción**: Extrae todos los cuadros de texto y tablas de un archivo `.pptx`.
- **Salida**: Un archivo `.xlsx` con las hojas "Resumen" y "Detalle por diapositiva".

### 2. Rellenado de XLSX a PPTX
- **Comando**: `uv run main.py fill <plantilla.pptx> <datos.xlsx> <salida.pptx>`
- **Acción**: Actualiza la plantilla `.pptx` con los datos de la hoja "Detalle por diapositiva".
- **Característica Clave**: Preserva el formato original reemplazando únicamente los fragmentos de texto (text runs).

### 3. Interfaz Gráfica (GUI)
- **Ejecución**: `uv run main.py` (sin argumentos adicionales).
- **Características**:
  - Diseño moderno basado en `customtkinter`.
  - Panel lateral con selección de tema (Claro/Oscuro/Sistema).
  - Indicadores de estado en tiempo real.
  - Selectores de archivos integrados para mayor facilidad de uso.

## Generación del Ejecutable (.exe)
- **Comando**: `uv run build_exe.py`
- **Opciones**: `uv run build_exe.py --console` (si se desea mantener la terminal para depuración).
- **Salida**: Se genera en la carpeta `dist/pptx_xlsx_tool.exe`.

## Estándares Técnicos

- **Versión de Python**: `>=3.14`.
- **Dependencias**: `python-pptx`, `openpyxl`, `customtkinter`. Gestionado mediante `uv`.
- **Emparejamiento de Elementos**: Utiliza la tupla `(nombre_de_forma, numero_de_diapositiva, orden)` para asegurar actualizaciones precisas.

## Desarrollo y Utilidades
- `diagnostico.py`: Utilidad para inspeccionar el mapeo entre un PPTX y su correspondiente extracción en Excel.
- `progress.md`: Seguimiento de tareas, características pendientes y estado del proyecto.
- `errors_log.md`: Registro persistente de problemas técnicos y sus resoluciones.
