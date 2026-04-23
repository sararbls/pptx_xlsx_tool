# PPTX ↔ XLSX Tool

Una herramienta potente y modular para la extracción de contenido de presentaciones de PowerPoint a Excel y su posterior rellenado automatizado, preservando estrictamente el formato original.

![Python Version](https://img.shields.io/badge/python-3.14%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)
![Build](https://img.shields.io/badge/build-executable-orange)

## 🚀 Características Principales

- **Extracción Inteligente**: Obtiene cuadros de texto, tablas y datos de gráficos (categorías y valores) desde archivos `.pptx`.
- **Rellenado con Preservación de Formato**: Actualiza presentaciones existentes desde un Excel modificado sin alterar fuentes, colores, tamaños o estilos de párrafo.
- **Interfaz Gráfica Moderna**: Diseñada con `CustomTkinter` para una experiencia de usuario fluida y visualmente atractiva.
- **CLI Versátil**: Soporte completo para línea de comandos, ideal para automatización.
- **Gestión con UV**: Configurado para funcionar con el gestor de paquetes `uv`, garantizando un entorno reproducible y rápido.

## 🛠️ Instalación y Configuración

1. **Clonar el repositorio**:
   ```bash
   git clone https://github.com/tu-usuario/pptx_to_xlsx_and_viceversa.git
   cd pptx_to_xlsx_and_viceversa
   ```

2. **Instalar dependencias**:
   Este proyecto utiliza `uv` para una gestión de dependencias eficiente.
   ```bash
   uv sync
   ```

## 💻 Uso

### Interfaz Gráfica (GUI)
Para lanzar la aplicación visual:
```bash
uv run main.py
```

### Línea de Comandos (CLI)
La herramienta ofrece dos comandos principales:

- **Extraer contenido**:
  ```bash
  uv run main.py extract mi_presentacion.pptx -o datos_extraidos.xlsx
  ```

- **Rellenar plantilla**:
  ```bash
  uv run main.py fill plantilla.pptx datos_modificados.xlsx resultado.pptx
  ```

## 🏗️ Estructura del Proyecto

- `src/`: Código fuente modular (handlers de PPTX, XLSX, GUI y lógica de flujo).
- `main.py`: Punto de entrada unificado.
- `build_exe.py`: Script para generar el archivo ejecutable `.exe`.
- `data/`: Directorio recomendado para archivos de entrada.
- `processed_data/`: Directorio recomendado para archivos generados.

## 📦 Generación del Ejecutable

Si deseas distribuir la herramienta como un archivo `.exe` independiente para Windows:

```bash
uv run build_exe.py
```
El ejecutable se generará en la carpeta `dist/`.

## 📝 Documentación Adicional

Para más detalles técnicos, consulta los siguientes archivos:
- [GEMINI.md](./GEMINI.md): Estándares técnicos y arquitectura detallada.
- [progress.md](./progress.md): Historial de cambios y hoja de ruta.
- [errors_log.md](./errors_log.md): Registro de soluciones técnicas.

## 🤝 Contribuciones

Las contribuciones son bienvenidas. Por favor, abre un *issue* primero para discutir los cambios que deseas realizar.

---
Desarrollado con ❤️ para optimizar el flujo de trabajo entre PowerPoint y Excel.
