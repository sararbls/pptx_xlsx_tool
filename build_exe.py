
import subprocess
import sys
import os
import shutil

def clean_build():
    """Limpia carpetas de compilación anteriores para evitar caché corrupta."""
    folders = ["build", "dist"]
    for folder in folders:
        if os.path.exists(folder):
            print(f"🧹 Limpiando carpeta '{folder}'...")
            try:
                shutil.rmtree(folder)
            except Exception as e:
                print(f"⚠️ No se pudo eliminar '{folder}': {e}")

def build(no_console=True):
    # Limpieza previa obligatoria
    clean_build()
    
    print("\n🚀 Iniciando proceso de creación del ejecutable...")
    
    # Nombre del ejecutable final
    app_name = "pptx_xlsx_tool"
    dist_path = os.path.join("dist", f"{app_name}.exe")
    
    # --- PRE-CHECK: ¿El archivo ya existe y está bloqueado? ---
    if os.path.exists(dist_path):
        try:
            # Intentamos abrirlo en modo escritura para ver si está bloqueado
            with open(dist_path, "ab") as f:
                pass
        except IOError:
            print(f"\n❌ ERROR: El archivo '{dist_path}' está en uso.")
            print("👉 Por favor, cierra cualquier instancia abierta del programa antes de compilar.")
            sys.exit(1)
    
    # Comando de PyInstaller
    cmd = [
        "pyinstaller",
        "--onefile",
        f"--name={app_name}",
        "--collect-submodules=src",
        "--add-data=img;img",  # Añadir carpeta de imágenes
        "--icon=img/app.ico",  # Añadir icono al .exe
    ]
    
    if no_console:
        # --noconsole: No abre ventana de terminal al ejecutar
        cmd.append("--noconsole")
        print("🖥️  Modo: Solo GUI (sin terminal)")
    else:
        print("🖥️  Modo: Con terminal (consola)")
        
    cmd.append("main.py")
    
    print(f"📦 Ejecutando: {' '.join(cmd)}")
    
    try:
        # Usamos uv para garantizar que pyinstaller y las dependencias estén presentes
        subprocess.run(["uv", "run"] + cmd, check=True)
        print(f"\n✅ Proceso completado con éxito.")
        print(f"📁 Encontrarás el ejecutable en la carpeta 'dist/{app_name}.exe'")
    except subprocess.CalledProcessError as e:
        print(f"\n❌ Error durante la compilación: {e}")
        sys.exit(1)

if __name__ == "__main__":
    # Si se pasa --console como argumento, se deja la terminal
    use_console = "--console" in sys.argv
    build(no_console=not use_console)
