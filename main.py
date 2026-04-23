import argparse
import sys
import os
from src.extractor import extract_from_pptx, write_excel
from src.refiller import rellenar_pptx
from src.gui_handler import start_gui

def get_input(prompt, default=None):
    """Auxiliar para pedir input con valor por defecto."""
    if default:
        res = input(f"{prompt} [{default}]: ").strip()
        return res if res else default
    return input(f"{prompt}: ").strip()

def run_interactive():
    """Flujo interactivo paso a paso por terminal."""
    print("\n--- MODO INTERACTIVO (TERMINAL) ---")
    print("1. Generar plantilla Excel (XLSX) desde PowerPoint (PPTX)")
    print("2. Rellenar PowerPoint (PPTX) desde Excel (XLSX)")
    print("3. Salir")
    
    choice = input("\nElige una opción: ").strip()
    
    if choice == "1":
        pptx_in = get_input("Ruta del archivo PPTX de origen")
        if not os.path.isfile(pptx_in):
            print(f"❌ Error: No se encuentra '{pptx_in}'")
            return
        
        default_out = os.path.splitext(pptx_in)[0] + ".xlsx"
        xlsx_out = get_input("Ruta del Excel a generar", default_out)
        
        print(f"\n📂  Extrayendo de: {pptx_in}")
        data = extract_from_pptx(pptx_in)
        write_excel(data, xlsx_out)
        print(f"✅  Plantilla generada: {xlsx_out}")

    elif choice == "2":
        pptx_tmpl = get_input("Ruta de la plantilla PPTX original")
        if not os.path.isfile(pptx_tmpl):
            print(f"❌ Error: No se encuentra '{pptx_tmpl}'")
            return
            
        xlsx_data = get_input("Ruta del archivo Excel rellenado")
        if not os.path.isfile(xlsx_data):
            print(f"❌ Error: No se encuentra '{xlsx_data}'")
            return
            
        default_out = os.path.splitext(pptx_tmpl)[0] + "_rellenado.pptx"
        pptx_out = get_input("Ruta del nuevo PowerPoint de salida", default_out)
        
        print("\n✏️  Iniciando volcado de datos...")
        rellenar_pptx(pptx_tmpl, xlsx_data, pptx_out)
        
    elif choice == "3":
        print("Hasta luego.")
    else:
        print("Opción no válida.")

def main():
    parser = argparse.ArgumentParser(description="Herramienta bi-direccional PPTX <-> XLSX")
    parser.add_argument("--cli", action="store_true", help="Forzar modo interactivo por terminal")
    
    subparsers = parser.add_subparsers(dest="command", help="Comandos disponibles")

    # Comando: extract
    extract_parser = subparsers.add_parser("extract", help="Extrae contenido de PPTX a Excel")
    extract_parser.add_argument("pptx", help="Ruta al archivo .pptx de entrada")
    extract_parser.add_argument("-o", "--output", help="Ruta al archivo .xlsx de salida (opcional)")

    # Comando: fill
    fill_parser = subparsers.add_parser("fill", help="Vuelca contenido de Excel a un PPTX")
    fill_parser.add_argument("template", help="Ruta al archivo .pptx original (plantilla)")
    fill_parser.add_argument("excel", help="Ruta al archivo .xlsx con los datos")
    fill_parser.add_argument("output", help="Ruta al archivo .pptx de salida")

    # Si no hay argumentos, por defecto abrimos la GUI
    if len(sys.argv) == 1:
        start_gui()
        return

    args = parser.parse_args()

    # Si el usuario pide explícitamente el modo CLI interactivo
    if args.cli and not args.command:
        run_interactive()
        return

    if args.command == "extract":
        if not os.path.isfile(args.pptx):
            print(f"❌ Error: No se encuentra el archivo {args.pptx}")
            sys.exit(1)
        
        output_path = args.output or os.path.splitext(args.pptx)[0] + ".xlsx"
        
        print(f"📂  Leyendo: {args.pptx}")
        data = extract_from_pptx(args.pptx)
        print(f"🔍  Elementos encontrados: {len(data)}")
        
        if not data:
            print("⚠️  No se encontró contenido extraíble.")
            sys.exit(0)
            
        write_excel(data, output_path)
        print(f"✅  Excel guardado en: {output_path}")

    elif args.command == "fill":
        if not os.path.isfile(args.template):
            print(f"❌ Error: No se encuentra la plantilla {args.template}")
            sys.exit(1)
        if not os.path.isfile(args.excel):
            print(f"❌ Error: No se encuentra el Excel {args.excel}")
            sys.exit(1)
            
        rellenar_pptx(args.template, args.excel, args.output)

    else:
        if not args.cli:
            start_gui()
        else:
            parser.print_help()

if __name__ == "__main__":
    main()
