# Progreso del Proyecto: PPTX a XLSX y Viceversa

Este documento detalla la evolución del proyecto, las tareas completadas y la hoja de ruta para futuras mejoras.

## Arquitectura Actual del Proyecto

```text
C:\Users\Sara\Desktop\proyectos\pptx_to_xlsx_and_viceversa\
├── src/
│   ├── __init__.py
│   ├── constants.py       # Colores, estilos y configuraciones compartidas.
│   ├── pptx_handler.py    # Lectura, búsqueda e indexación de formas (shapes) y gráficos en PPTX.
│   ├── xlsx_handler.py    # Formateo de celdas, escritura y procesamiento de hojas Excel.
│   ├── extractor.py       # Lógica del flujo de extracción PPTX -> XLSX.
│   ├── refiller.py        # Lógica del flujo de rellenado XLSX -> PPTX.
│   └── gui_handler.py     # Interfaz gráfica moderna con CustomTkinter.
├── main.py                # Punto de entrada unificado (CLI / GUI).
├── build_exe.py           # Script para generar el ejecutable (.exe).
├── diagnostico.py         # Herramienta de utilidad para inspeccionar mapeos.
├── GEMINI.md              # Documentación técnica y estándares del proyecto.
├── progress.md            # Seguimiento del estado del proyecto (este archivo).
└── errors_log.md          # Registro de errores y soluciones técnicas.
```

## Tareas Completadas

### ✅ Fase 1 a 5: Refactorización y Modularización
- [x] Creación de la estructura de paquetes en `src/`.
- [x] Centralización de constantes y estilos en `src/constants.py`.
- [x] Desacoplamiento de la lógica de PowerPoint (`pptx_handler.py`) y Excel (`xlsx_handler.py`).
- [x] Migración de los flujos principales a `extractor.py` y `refiller.py`.
- [x] Implementación de un CLI robusto en `main.py` con `argparse`.
- [x] Eliminación de código redundante y rutas "hardcodeadas".

### ✅ Fase 6 y 7: Experiencia de Usuario y Distribución
- [x] Implementación de un modo interactivo para el CLI.
- [x] Validación automática de rutas y sugerencia de nombres de archivos de salida.
- [x] Integración de `PyInstaller` para la generación de ejecutables.
- [x] Creación de `build_exe.py` para automatizar la compilación del `.exe`.

### ✅ Fase 8 y 9: Interfaz Gráfica (GUI) Moderna
- [x] Creación de `src/gui_handler.py` con `customtkinter`.
- [x] Diseño de una interfaz limpia con barra lateral, selección de temas y feedback en tiempo real.
- [x] Integración de selectores de archivos nativos.
- [x] Soporte para generación de ejecutables con o sin consola (`--console`).
- [x] Traducción y unificación de toda la documentación técnica (`GEMINI.md`) al español.

### ✅ Fase 10: Soporte para Gráficos (Charts) - Mejora Crítica
- [x] Mapeo de la estructura de gráficos de `python-pptx`.
- [x] Modificación de `src/pptx_handler.py` para detectar y extraer datos de gráficos (`has_chart`).
- [x] **Corrección de Errores**: Se forzó la conversión de categorías a texto (`str(c.label)`) para evitar objetos corruptos en Excel.
- [x] Limpieza profunda de strings en el rellenador para asegurar compatibilidad.

---

## 🚀 Próximas Mejoras y Futuras Funcionalidades

### 📋 Fase 11: Robustez y Validación de Gráficos
- [ ] Implementar validación de datos para gráficos antes del rellenado (asegurar que las dimensiones coincidan).
- [ ] Añadir soporte para más tipos de gráficos (actualmente optimizado para barras y líneas).
- [ ] Crear un sistema de log detallado dentro de la GUI para mostrar qué formas/gráficos se actualizaron con éxito.

### 📋 Fase 12: Optimización y Nuevas Funcionalidades
- [ ] **Procesamiento por Lotes**: Permitir seleccionar una carpeta completa de PPTX para extraerlos todos a un único Excel (o archivos separados).
- [ ] **Previsualización**: Añadir una pequeña vista previa de las diapositivas en la GUI al seleccionar un PPTX.
- [ ] **Internacionalización (i18n)**: Soporte para cambiar el idioma de la interfaz (Español/Inglés) desde la configuración.
- [ ] **Actualizador Automático**: Implementar una comprobación básica de versiones para notificar nuevas compilaciones del ejecutable.

### 📋 Fase 13: Refactorización Continua
- [ ] Implementar pruebas unitarias (`pytest`) para los handlers de PPTX y XLSX.
- [ ] Mejorar el manejo de excepciones en la GUI para capturar errores de formato de archivo específicos.
- [ ] Optimizar la velocidad de apertura de archivos grandes mediante el uso de hilos (threading) en la GUI para no bloquear la interfaz.

---

## Historial de Cambios Recientes (Abril 2026)
- **Unificación de Documentación**: Se consolidó `GEMINI.md` en español para mantener la coherencia lingüística del proyecto.
- **Corrección de Gráficos**: Se resolvió el problema de las categorías "vacías" u objetos de memoria mediante el casteo explícito a string durante la extracción.
- **Sincronización de Archivos**: Se actualizaron `progress.md` y `errors_log.md` para reflejar el estado actual de la refactorización.
