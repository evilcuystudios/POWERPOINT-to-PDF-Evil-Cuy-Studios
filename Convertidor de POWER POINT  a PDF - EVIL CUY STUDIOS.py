import os
import win32com.client
import time
import tkinter as tk
from tkinter import filedialog
import subprocess

def clear_screen():
    os.system('cls' if os.name == 'nt' else 'clear')

def select_folder():
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    folder_selected = filedialog.askdirectory(title="EVIL CUY STUDIOS - SELECCIONA CARPETA DE POWERPOINT")
    root.destroy()
    return folder_selected

def print_hacker_cuy():
    print(r"""
    ____________________________________________________________

       _     _          
      (c).-.(c)         [ EVIL CUY STUDIOS ]
       / . . \          --------------------
      =\__Y__/=         USER: PRESENTER_CUY 
      /       \         TASK: PPT_TO_PDF
      \_______/         STATUS : PROJECTING...
       `"" ""`          AUTHOR : PROCYON
    ____________________________________________________________
    """)

def convert_pptx():
    clear_screen()
    print_hacker_cuy()
    
    print(" [>] Esperando selección de carpeta con diapositivas...")
    path = select_folder()

    if not path:
        print("\n [!] OPERACIÓN CANCELADA POR EL USUARIO.")
        time.sleep(2)
        return

    path = os.path.abspath(path)
    os.chdir(path)
    
    # Filtramos extensiones de PowerPoint (.pptx, .ppt, .pptm)
    files = [f for f in os.listdir(path) if f.lower().endswith(('.pptx', '.ppt', '.pptm'))]

    if not files:
        print(f"\n [!] ALERTA: No se encontraron presentaciones en: {path}")
        input("\n PRESIONA [ENTER] PARA SALIR...")
        return

    # Creamos la bóveda local para los PDF
    output_folder = os.path.join(path, "RESULTADOS_PPTX")
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    print(f" [+] CARPETA ORIGEN: {path}")
    print(f" [+] OBJETIVOS LOCALIZADOS: {len(files)}")
    print(f" [+] BÓVEDA LOCAL: {output_folder}")
    print(" ------------------------------------------------------------")

    powerpoint = None
    try:
        # Iniciamos el motor de PowerPoint en modo silencioso
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        
        for index, file in enumerate(files, 1):
            input_path = os.path.join(path, file)
            output_name = os.path.splitext(file)[0] + ".pdf"
            output_path = os.path.join(output_folder, output_name)
            
            print(f" > [{index}/{len(files)}] PROYECTANDO: {file[:25]}...", end="\r")
            
            # Abrimos la presentación
            # WithWindow=False evita que la ventana de PowerPoint salte al frente
            pres = powerpoint.Presentations.Open(input_path, WithWindow=False)
            
            # El formato 32 es el estándar para exportar a PDF en PowerPoint
            pres.SaveAs(output_path, 32)
            pres.Close()
            
            print(f" > [{index}/{len(files)}] PDF SELLADO: {output_name}            ")
            
        print("\n [+] ABRIENDO BÓVEDA DE RESULTADOS...")
        subprocess.Popen(f'explorer "{output_folder}"')
            
    except Exception as e:
        print(f"\n\n [X] ERROR EN LA MISIÓN: {e}")
    finally:
        if powerpoint:
            # PowerPoint requiere un comando de salida un poco diferente
            powerpoint.Quit()
            del powerpoint
        
        print("\n ------------------------------------------------------------")
        print(f" >> OPERACIÓN FINALIZADA CON ÉXITO.")
        print(" ------------------------------------------------------------")
        input(" PRESIONA [ENTER] PARA CERRAR...")

if __name__ == "__main__":
    convert_pptx()