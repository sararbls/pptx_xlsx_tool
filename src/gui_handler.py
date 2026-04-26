import sys
import os
import ctypes
from PyQt6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QLineEdit, QPushButton, QComboBox, QFileDialog,
    QMessageBox, QFrame
)
from PyQt6.QtCore import Qt, QSize
from PyQt6.QtGui import QIcon, QFont, QPixmap

from src.extractor import extract_from_pptx, write_excel
from src.refiller import rellenar_pptx
from src.utils import generate_output_path, get_resource_path

class AppGUI(QMainWindow):
    def __init__(self):
        super().__init__()

        self.setWindowTitle("PPTX <-> XLSX Tool")
        self.setMinimumSize(900, 600)

        # Configurar icono
        icon_path = get_resource_path(os.path.join("img", "app.ico"))
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
            # Para que aparezca en la barra de tareas de Windows correctamente
            try:
                myappid = 'mycompany.myproduct.subproduct.version'
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
            except Exception:
                pass

        # Main Widget and Layout
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QGridLayout(self.central_widget)
        self.main_layout.setContentsMargins(0, 0, 0, 0)
        self.main_layout.setSpacing(0)

        # --- SIDEBAR ---
        self.sidebar_frame = QFrame()
        self.sidebar_frame.setObjectName("sidebar")
        self.sidebar_frame.setFixedWidth(250)
        self.sidebar_layout = QVBoxLayout(self.sidebar_frame)
        self.sidebar_layout.setContentsMargins(20, 40, 20, 20)
        self.sidebar_layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        # Header Banner
        self.header_frame = QFrame()
        self.header_frame.setObjectName("headerFrame")
        self.header_layout = QHBoxLayout(self.header_frame)
        self.header_layout.setContentsMargins(0, 0, 0, 0)
        self.header_layout.setSpacing(10)
        self.header_layout.setAlignment(Qt.AlignmentFlag.AlignVCenter)

        self.header_icon = QLabel()
        self.header_icon.setObjectName("headerIcon")
        self.header_icon.setFixedSize(32, 32)
        self.header_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_path = get_resource_path(os.path.join("img", "app.ico"))
        if os.path.exists(icon_path):
            pixmap = QPixmap(icon_path).scaled(32, 32, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            self.header_icon.setPixmap(pixmap)
        
        self.header_title = QLabel("PPTX ↔ XLSX")
        self.header_title.setObjectName("headerTitle")
        
        self.header_layout.addWidget(self.header_icon)
        self.header_layout.addWidget(self.header_title)
        
        self.sidebar_layout.addWidget(self.header_frame)

        self.sidebar_layout.addSpacing(40)

        self.theme_label = QLabel("Tema:")
        self.theme_label.setObjectName("sidebarLabel")
        self.sidebar_layout.addWidget(self.theme_label)

        self.theme_combo = QComboBox()
        self.theme_combo.addItems(["System", "Light", "Dark"])
        self.theme_combo.currentTextChanged.connect(self.change_appearance_mode_event)
        self.sidebar_layout.addWidget(self.theme_combo)

        self.sidebar_layout.addStretch()

        self.status_label = QLabel("Listo")
        self.status_label.setObjectName("status")
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.sidebar_layout.addWidget(self.status_label)

        self.main_layout.addWidget(self.sidebar_frame, 0, 0)

        # --- MAIN CONTENT ---
        self.content_container = QWidget()
        self.content_layout = QVBoxLayout(self.content_container)
        self.content_layout.setContentsMargins(40, 40, 40, 40)
        self.content_layout.setSpacing(30)

        # Extraction Section
        self.extract_frame = QFrame()
        self.extract_frame.setObjectName("section")
        self.extract_layout = QVBoxLayout(self.extract_frame)
        self.extract_layout.setContentsMargins(25, 25, 25, 25)

        self.extract_title = QLabel("1. Generar Plantilla Excel")
        self.extract_title.setObjectName("sectionTitle")
        self.extract_layout.addWidget(self.extract_title)

        self.extract_desc = QLabel("Extrae cuadros de texto y tablas de un PPTX para editarlos en Excel.")
        self.extract_desc.setObjectName("sectionDesc")
        self.extract_layout.addWidget(self.extract_desc)

        self.extract_file_layout = QHBoxLayout()
        self.extract_path_edit = QLineEdit()
        self.extract_path_edit.setPlaceholderText("Seleccione un archivo PPTX...")
        self.extract_path_edit.setFixedHeight(35)
        self.extract_btn_browse = QPushButton("Examinar PPTX")
        self.extract_btn_browse.setFixedWidth(120)
        self.extract_btn_browse.setFixedHeight(35)
        self.extract_btn_browse.clicked.connect(self.browse_pptx_extract)
        self.extract_file_layout.addWidget(self.extract_path_edit)
        self.extract_file_layout.addWidget(self.extract_btn_browse)
        self.extract_layout.addLayout(self.extract_file_layout)

        self.extract_run_btn = QPushButton("Generar XLSX")
        self.extract_run_btn.setObjectName("runBtn")
        self.extract_run_btn.setFixedWidth(150)
        self.extract_run_btn.setFixedHeight(40)
        self.extract_run_btn.clicked.connect(self.run_extraction)
        self.extract_layout.addWidget(self.extract_run_btn, 0, Qt.AlignmentFlag.AlignRight)

        self.content_layout.addWidget(self.extract_frame)

        # Refilling Section
        self.refill_frame = QFrame()
        self.refill_frame.setObjectName("section")
        self.refill_layout = QVBoxLayout(self.refill_frame)
        self.refill_layout.setContentsMargins(25, 25, 25, 25)

        self.refill_title = QLabel("2. Rellenar PowerPoint")
        self.refill_title.setObjectName("sectionTitle")
        self.refill_layout.addWidget(self.refill_title)

        self.refill_desc = QLabel("Vuelca los datos del Excel modificado de vuelta al PPTX original.")
        self.refill_desc.setObjectName("sectionDesc")
        self.refill_layout.addWidget(self.refill_desc)

        # Template Row
        self.tmpl_layout = QHBoxLayout()
        self.tmpl_path_edit = QLineEdit()
        self.tmpl_path_edit.setPlaceholderText("Plantilla PPTX original...")
        self.tmpl_path_edit.setFixedHeight(35)
        self.tmpl_btn_browse = QPushButton("Examinar PPTX")
        self.tmpl_btn_browse.setFixedWidth(120)
        self.tmpl_btn_browse.setFixedHeight(35)
        self.tmpl_btn_browse.clicked.connect(self.browse_pptx_template)
        self.tmpl_layout.addWidget(self.tmpl_path_edit)
        self.tmpl_layout.addWidget(self.tmpl_btn_browse)
        self.refill_layout.addLayout(self.tmpl_layout)

        # Data Row
        self.data_layout = QHBoxLayout()
        self.data_path_edit = QLineEdit()
        self.data_path_edit.setPlaceholderText("Excel con datos rellenados...")
        self.data_path_edit.setFixedHeight(35)
        self.data_btn_browse = QPushButton("Examinar XLSX")
        self.data_btn_browse.setFixedWidth(120)
        self.data_btn_browse.setFixedHeight(35)
        self.data_btn_browse.clicked.connect(self.browse_xlsx_data)
        self.data_layout.addWidget(self.data_path_edit)
        self.data_layout.addWidget(self.data_btn_browse)
        self.refill_layout.addLayout(self.data_layout)

        self.refill_run_btn = QPushButton("Actualizar PPTX")
        self.refill_run_btn.setObjectName("runBtn")
        self.refill_run_btn.setFixedWidth(150)
        self.refill_run_btn.setFixedHeight(40)
        self.refill_run_btn.clicked.connect(self.run_refilling)
        self.refill_layout.addWidget(self.refill_run_btn, 0, Qt.AlignmentFlag.AlignRight)

        self.content_layout.addWidget(self.refill_frame)
        self.main_layout.addWidget(self.content_container, 0, 1)

        self.apply_styles("Dark")

    def apply_styles(self, mode="Dark"):
        arrow_path = get_resource_path(os.path.join("img", "down_arrow.svg")).replace("\\", "/")
        if mode == "Light":
            self.setStyleSheet(f"""
                QMainWindow {{
                    background-color: #f4f7f4;
                }}
                #sidebar {{
                    background-color: #006414;
                    border-right: 2px solid #004d0f;
                }}
                #headerFrame {{
                    background-color: transparent;
                }}
                #headerIcon {{
                    background-color: transparent;
                }}
                #headerTitle {{
                    background-color: transparent;
                    color: #ffffff;
                    font-family: 'Segoe UI';
                    font-size: 18px;
                    font-weight: bold;
                }}
                #sidebarLabel {{
                    background-color: transparent;
                    color: #ffffff;
                    font-family: 'Segoe UI';
                    font-size: 13px;
                }}
                #status {{
                    background-color: transparent;
                    color: #c8e6c9;
                    font-family: 'Segoe UI';
                    font-style: italic;
                    font-size: 13px;
                }}
                #sidebar QComboBox {{
                    background-color: #007828;
                    border: 1px solid #005c1e;
                    border-radius: 5px;
                    color: #ffffff;
                    padding: 5px;
                    padding-right: 25px;
                    selection-background-color: #005c1e;
                }}
                #sidebar QComboBox QAbstractItemView {{
                    background-color: #007828;
                    color: #ffffff;
                    selection-background-color: #005c1e;
                    border: 1px solid #005c1e;
                }}
                #sidebar QComboBox::drop-down {{
                    subcontrol-origin: padding;
                    subcontrol-position: top right;
                    width: 20px;
                    border: none;
                }}
                #sidebar QComboBox::down-arrow {{
                    image: url("{arrow_path}");
                    width: 12px;
                    height: 12px;
                }}
                QWidget {{
                    background-color: #f4f7f4;
                    font-family: 'Segoe UI';
                }}
                QLabel {{
                    color: #1a3a1a;
                    font-family: 'Segoe UI';
                    font-size: 13px;
                }}
                #section {{
                    background-color: #ffffff;
                    border-radius: 12px;
                    border: 1px solid #c8dcc8;
                }}
                #sectionTitle {{
                    color: #006414;
                    font-size: 17px;
                    font-weight: bold;
                }}
                #sectionDesc {{
                    color: #5a7a5a;
                    font-size: 12px;
                    margin-bottom: 8px;
                }}
                QLineEdit {{
                    background-color: #f9fdf9;
                    border: 2px solid #a0b4a0;
                    border-radius: 6px;
                    color: #1a3a1a;
                    padding-left: 10px;
                    selection-background-color: #007828;
                }}
                QLineEdit:focus {{
                    border: 2px solid #007828;
                }}
                QPushButton {{
                    background-color: #007828;
                    border: 1px solid #005c1e;
                    border-radius: 6px;
                    color: #ffffff;
                    font-family: 'Segoe UI';
                }}
                QPushButton:hover {{
                    background-color: #006414;
                    border-color: #004d0f;
                }}
                #runBtn {{
                    background-color: #dc2800;
                    border: none;
                    color: #ffffff;
                    font-weight: bold;
                    border-radius: 6px;
                }}
                #runBtn:hover {{
                    background-color: #b82000;
                }}
            """)
        else:  # Dark
            self.setStyleSheet(f"""
                QMainWindow {{
                    background-color: #1a2a1a;
                }}
                #sidebar {{
                    background-color: #0d1f0d;
                    border-right: 2px solid #003a0a;
                }}
                #headerFrame {{
                    background-color: transparent;
                }}
                #headerIcon {{
                    background-color: transparent;
                }}
                #headerTitle {{
                    background-color: transparent;
                    color: #ffffff;
                    font-family: 'Segoe UI';
                    font-size: 18px;
                    font-weight: bold;
                }}
                #sidebarLabel {{
                    background-color: transparent;
                    color: #c8e6c9;
                    font-family: 'Segoe UI';
                    font-size: 13px;
                }}
                #sidebar QComboBox {{
                    background-color: #1a3a1a;
                    border: 1px solid #2e6b2e;
                    border-radius: 5px;
                    color: #ffffff;
                    padding: 5px;
                    padding-right: 25px;
                    selection-background-color: #007828;
                }}
                #sidebar QComboBox QAbstractItemView {{
                    background-color: #1a3a1a;
                    color: #ffffff;
                    selection-background-color: #007828;
                    border: 1px solid #2e6b2e;
                }}
                #sidebar QComboBox::drop-down {{
                    subcontrol-origin: padding;
                    subcontrol-position: top right;
                    width: 20px;
                    border: none;
                }}
                #sidebar QComboBox::down-arrow {{
                    image: url("{arrow_path}");
                    width: 12px;
                    height: 12px;
                }}
                #status {{
                    background-color: transparent;
                    color: #81a881;
                    font-family: 'Segoe UI';
                    font-style: italic;
                    font-size: 13px;
                }}
                QWidget {{
                    background-color: #1a2a1a;
                    font-family: 'Segoe UI';
                }}
                QLabel {{
                    color: #dcedc8;
                    font-family: 'Segoe UI';
                    font-size: 13px;
                }}
                #section {{
                    background-color: #1f321f;
                    border-radius: 12px;
                    border: 1px solid #2e5c2e;
                }}
                #sectionTitle {{
                    color: #66bb6a;
                    font-size: 17px;
                    font-weight: bold;
                }}
                #sectionDesc {{
                    color: #7a9e7a;
                    font-size: 12px;
                    margin-bottom: 8px;
                }}
                QLineEdit {{
                    background-color: #142814;
                    border: 2px solid #2e5c2e;
                    border-radius: 6px;
                    color: #dcedc8;
                    padding-left: 10px;
                    selection-background-color: #007828;
                }}
                QLineEdit:focus {{
                    border: 2px solid #4caf50;
                }}
                QPushButton {{
                    background-color: #1f3a1f;
                    border: 1px solid #2e5c2e;
                    border-radius: 6px;
                    color: #c8e6c9;
                    font-family: 'Segoe UI';
                }}
                QPushButton:hover {{
                    background-color: #2e5c2e;
                    border-color: #4caf50;
                }}
                #runBtn {{
                    background-color: #dc2800;
                    border: none;
                    color: #ffffff;
                    font-weight: bold;
                    border-radius: 6px;
                }}
                #runBtn:hover {{
                    background-color: #f05014;
                }}
            """)

    def change_appearance_mode_event(self, mode: str):
        if mode == "Light":
            self.apply_styles("Light")
        else:
            self.apply_styles("Dark")

    def set_status(self, text, color="#81a881"):
        self.status_label.setText(text)
        self.status_label.setStyleSheet(f"color: {color};")
        # Forzar actualización de la UI
        self.repaint()

    def browse_pptx_extract(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo PowerPoint (PPTX)", "", "PowerPoint files (*.pptx)"
        )
        if filename:
            self.extract_path_edit.setText(filename)
            self.set_status("PPTX seleccionado", "#4caf50")

    def browse_pptx_template(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar plantilla PowerPoint (PPTX)", "", "PowerPoint files (*.pptx)"
        )
        if filename:
            self.tmpl_path_edit.setText(filename)

    def browse_xlsx_data(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo de datos Excel (XLSX)", "", "Excel files (*.xlsx)"
        )
        if filename:
            self.data_path_edit.setText(filename)

    def run_extraction(self):
        pptx_path = self.extract_path_edit.text()
        if not pptx_path:
            QMessageBox.critical(self, "Error", "Por favor, elige un archivo PPTX.")
            return
        
        output_path = generate_output_path(pptx_path, ".xlsx")
            
        try:
            self.set_status("Extrayendo...", "#4caf50")
            data = extract_from_pptx(pptx_path)
            if not data:
                QMessageBox.warning(self, "Aviso", "No se encontró contenido extraíble.")
                self.set_status("Sin contenido", "#f05014")
                return
            write_excel(data, output_path)
            self.set_status("Completado", "#66bb6a")
            QMessageBox.information(self, "Éxito", f"Excel guardado en:\n{output_path}")
        except PermissionError:
            self.set_status("Error: Archivo abierto", "#dc2800")
            QMessageBox.critical(self, "Error de Permisos", 
                f"No se pudo guardar el archivo porque ya existe y está abierto.\n\n"
                f"👉 Por favor, cierra el archivo '{os.path.basename(output_path)}' y vuelve a intentarlo.")
        except Exception as e:
            self.set_status("Error", "#dc2800")
            QMessageBox.critical(self, "Error", f"Ocurrió un error inesperado: {str(e)}")

    def run_refilling(self):
        pptx_tmpl = self.tmpl_path_edit.text()
        xlsx_data = self.data_path_edit.text()
        
        if not pptx_tmpl or not xlsx_data:
            QMessageBox.critical(self, "Error", "Por favor, elige ambos archivos (PPTX y XLSX).")
            return
            
        output_path = generate_output_path(pptx_tmpl, ".pptx")
            
        try:
            self.set_status("Rellenando...", "#4caf50")
            rellenar_pptx(pptx_tmpl, xlsx_data, output_path)
            self.set_status("Completado", "#66bb6a")
            QMessageBox.information(self, "Éxito", f"PowerPoint generado en:\n{output_path}")
        except PermissionError:
            self.set_status("Error: Archivo abierto", "#dc2800")
            QMessageBox.critical(self, "Error de Permisos", 
                f"No se pudo generar el PowerPoint porque el archivo de destino está abierto.\n\n"
                f"👉 Por favor, cierra '{os.path.basename(output_path)}' y vuelve a intentarlo.")
        except Exception as e:
            self.set_status("Error", "#dc2800")
            QMessageBox.critical(self, "Error", f"Ocurrió un error inesperado: {str(e)}")

def start_gui():
    from PyQt6.QtWidgets import QApplication
    app = QApplication(sys.argv)
    window = AppGUI()
    window.show()
    sys.exit(app.exec())
