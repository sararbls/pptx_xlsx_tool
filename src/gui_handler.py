import customtkinter as ctk
from tkinter import filedialog, messagebox
import os
import ctypes
from src.extractor import extract_from_pptx, write_excel
from src.refiller import rellenar_pptx
from src.utils import generate_output_path, get_resource_path

# Configuración global del tema
ctk.set_appearance_mode("System")  # "System" (default), "Dark", "Light"
ctk.set_default_color_theme("blue")  # Themes: "blue" (standard), "green", "dark-blue"

class AppGUI(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("PPTX <-> XLSX Tool")
        self.geometry("900x600")

        # Configurar icono
        icon_path = get_resource_path(os.path.join("img", "app.ico"))
        if os.path.exists(icon_path):
            self.iconbitmap(icon_path)
            # Para que aparezca en la barra de tareas de Windows correctamente
            try:
                myappid = 'mycompany.myproduct.subproduct.version' # cadena arbitraria
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
            except Exception:
                pass

        # Configurar el layout del grid (1x2)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # --- SIDEBAR ---
        self.sidebar_frame = ctk.CTkFrame(self, width=200, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(4, weight=1)

        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="PPTX ↔ XLSX", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))

        self.appearance_mode_label = ctk.CTkLabel(self.sidebar_frame, text="Tema:", anchor="w")
        self.appearance_mode_label.grid(row=1, column=0, padx=20, pady=(20, 0))
        self.appearance_mode_optionemenu = ctk.CTkOptionMenu(self.sidebar_frame, values=["Light", "Dark", "System"],
                                                                       command=self.change_appearance_mode_event)
        self.appearance_mode_optionemenu.grid(row=2, column=0, padx=20, pady=(10, 10))
        self.appearance_mode_optionemenu.set("System")

        self.status_label = ctk.CTkLabel(self.sidebar_frame, text="Listo", text_color="gray")
        self.status_label.grid(row=5, column=0, padx=20, pady=20)

        # --- MAIN CONTENT ---
        self.main_content = ctk.CTkFrame(self, fg_color="transparent")
        self.main_content.grid(row=0, column=1, sticky="nsew", padx=20, pady=20)
        self.main_content.grid_columnconfigure(0, weight=1)
        self.main_content.grid_rowconfigure((0, 1), weight=1)

        # --- Section: Extraction ---
        self.extract_frame = ctk.CTkFrame(self.main_content, corner_radius=15)
        self.extract_frame.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")
        self.extract_frame.grid_columnconfigure(0, weight=1)

        self.extract_title = ctk.CTkLabel(self.extract_frame, text="1. Generar Plantilla Excel", font=ctk.CTkFont(size=18, weight="bold"))
        self.extract_title.grid(row=0, column=0, padx=25, pady=(20, 5), sticky="w")
        
        self.extract_desc = ctk.CTkLabel(self.extract_frame, text="Extrae cuadros de texto y tablas de un PPTX para editarlos en Excel.", font=ctk.CTkFont(size=12), text_color="gray")
        self.extract_desc.grid(row=1, column=0, padx=25, pady=(0, 15), sticky="w")

        self.pptx_extract_path = ctk.StringVar()
        self.extract_entry = ctk.CTkEntry(self.extract_frame, textvariable=self.pptx_extract_path, placeholder_text="Seleccione un archivo PPTX...", height=35)
        self.extract_entry.grid(row=2, column=0, padx=(25, 10), pady=10, sticky="ew")

        self.extract_btn_browse = ctk.CTkButton(self.extract_frame, text="Examinar PPTX", width=120, height=35, command=self.browse_pptx_extract)
        self.extract_btn_browse.grid(row=2, column=1, padx=(10, 25), pady=10)

        self.extract_btn_run = ctk.CTkButton(self.extract_frame, text="Generar XLSX", fg_color="#1F4E79", hover_color="#143452", height=40, font=ctk.CTkFont(weight="bold"), command=self.run_extraction)
        self.extract_btn_run.grid(row=3, column=0, columnspan=2, padx=25, pady=(15, 25), sticky="e")

        # --- Section: Refilling ---
        self.refill_frame = ctk.CTkFrame(self.main_content, corner_radius=15)
        self.refill_frame.grid(row=1, column=0, padx=10, pady=10, sticky="nsew")
        self.refill_frame.grid_columnconfigure(0, weight=1)

        self.refill_title = ctk.CTkLabel(self.refill_frame, text="2. Rellenar PowerPoint", font=ctk.CTkFont(size=18, weight="bold"))
        self.refill_title.grid(row=0, column=0, padx=25, pady=(20, 5), sticky="w")

        self.refill_desc = ctk.CTkLabel(self.refill_frame, text="Vuelca los datos del Excel modificado de vuelta al PPTX original.", font=ctk.CTkFont(size=12), text_color="gray")
        self.refill_desc.grid(row=1, column=0, padx=25, pady=(0, 15), sticky="w")

        # PPTX Template
        self.pptx_template_path = ctk.StringVar()
        self.template_entry = ctk.CTkEntry(self.refill_frame, textvariable=self.pptx_template_path, placeholder_text="Plantilla PPTX original...", height=35)
        self.template_entry.grid(row=2, column=0, padx=(25, 10), pady=5, sticky="ew")

        self.template_btn_browse = ctk.CTkButton(self.refill_frame, text="Examinar PPTX", width=120, height=35, command=self.browse_pptx_template)
        self.template_btn_browse.grid(row=2, column=1, padx=(10, 25), pady=5)

        # XLSX Data
        self.xlsx_data_path = ctk.StringVar()
        self.data_entry = ctk.CTkEntry(self.refill_frame, textvariable=self.xlsx_data_path, placeholder_text="Excel con datos rellenados...", height=35)
        self.data_entry.grid(row=3, column=0, padx=(25, 10), pady=5, sticky="ew")

        self.data_btn_browse = ctk.CTkButton(self.refill_frame, text="Examinar XLSX", width=120, height=35, command=self.browse_xlsx_data)
        self.data_btn_browse.grid(row=3, column=1, padx=(10, 25), pady=5)

        self.refill_btn_run = ctk.CTkButton(self.refill_frame, text="Actualizar PPTX", fg_color="#2E75B6", hover_color="#1F4E79", height=40, font=ctk.CTkFont(weight="bold"), command=self.run_refilling)
        self.refill_btn_run.grid(row=4, column=0, columnspan=2, padx=25, pady=(15, 25), sticky="e")

    def change_appearance_mode_event(self, new_appearance_mode: str):
        ctk.set_appearance_mode(new_appearance_mode)

    def set_status(self, text, color="gray"):
        self.status_label.configure(text=text, text_color=color)
        self.update_idletasks()

    def browse_pptx_extract(self):
        filename = filedialog.askopenfilename(
            title="Seleccionar archivo PowerPoint (PPTX)",
            filetypes=[("PowerPoint files", "*.pptx")]
        )
        if filename:
            self.pptx_extract_path.set(filename)
            self.set_status("PPTX seleccionado")

    def browse_pptx_template(self):
        filename = filedialog.askopenfilename(
            title="Seleccionar plantilla PowerPoint (PPTX)",
            filetypes=[("PowerPoint files", "*.pptx")]
        )
        if filename:
            self.pptx_template_path.set(filename)

    def browse_xlsx_data(self):
        filename = filedialog.askopenfilename(
            title="Seleccionar archivo de datos Excel (XLSX)",
            filetypes=[("Excel files", "*.xlsx")]
        )
        if filename:
            self.xlsx_data_path.set(filename)

    def run_extraction(self):
        pptx_path = self.pptx_extract_path.get()
        if not pptx_path:
            messagebox.showerror("Error", "Por favor, elige un archivo PPTX.")
            return
        
        output_path = generate_output_path(pptx_path, ".xlsx")
            
        try:
            self.set_status("Extrayendo...", "blue")
            data = extract_from_pptx(pptx_path)
            if not data:
                messagebox.showwarning("Aviso", "No se encontró contenido extraíble.")
                self.set_status("Sin contenido", "orange")
                return
            write_excel(data, output_path)
            self.set_status("Completado", "green")
            messagebox.showinfo("Éxito", f"Excel guardado en:\n{output_path}")
        except PermissionError:
            self.set_status("Error: Archivo abierto", "red")
            messagebox.showerror("Error de Permisos", 
                f"No se pudo guardar el archivo porque ya existe y está abierto.\n\n"
                f"👉 Por favor, cierra el archivo '{os.path.basename(output_path)}' y vuelve a intentarlo.")
        except Exception as e:
            self.set_status("Error", "red")
            messagebox.showerror("Error", f"Ocurrió un error inesperado: {str(e)}")

    def run_refilling(self):
        pptx_tmpl = self.pptx_template_path.get()
        xlsx_data = self.xlsx_data_path.get()
        
        if not pptx_tmpl or not xlsx_data:
            messagebox.showerror("Error", "Por favor, elige ambos archivos (PPTX y XLSX).")
            return
            
        output_path = generate_output_path(pptx_tmpl, ".pptx")
            
        try:
            self.set_status("Rellenando...", "blue")
            rellenar_pptx(pptx_tmpl, xlsx_data, output_path)
            self.set_status("Completado", "green")
            messagebox.showinfo("Éxito", f"PowerPoint generado en:\n{output_path}")
        except PermissionError:
            self.set_status("Error: Archivo abierto", "red")
            messagebox.showerror("Error de Permisos", 
                f"No se pudo generar el PowerPoint porque el archivo de destino está abierto.\n\n"
                f"👉 Por favor, cierra '{os.path.basename(output_path)}' y vuelve a intentarlo.")
        except Exception as e:
            self.set_status("Error", "red")
            messagebox.showerror("Error", f"Ocurrió un error inesperado: {str(e)}")

def start_gui():
    app = AppGUI()
    app.mainloop()
