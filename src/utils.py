import os
import sys
from datetime import datetime

def get_resource_path(relative_path):
    """ Obtiene la ruta absoluta para recursos, compatible con PyInstaller """
    try:
        # PyInstaller crea una carpeta temporal y guarda la ruta en _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

def generate_output_path(input_path, extension):
    """
    Genera una ruta de salida basada en la de entrada, añadiendo un timestamp.
    Ejemplo: data/test.pptx -> data/test_20231027_103005.xlsx
    """
    directory = os.path.dirname(input_path)
    filename = os.path.basename(input_path)
    base_name, _ = os.path.splitext(filename)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    new_filename = f"{base_name}_{timestamp}{extension}"
    
    return os.path.join(directory, new_filename)
