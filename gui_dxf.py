# gui_dxf.py
"""
Interfaz gráfica principal del generador multiplanos.
Compatible con:
 - multiplanos_dxf.py
 - utils_dxf.py
 - config.json (ruta ODA persistente)
"""
import traceback
import multiplanos_dxf
print("USANDO ARCHIVO:", multiplanos_dxf.__file__)
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from pathlib import Path
import os

# IMPORTS CORRECTOS (con sufijo _dxf)
from multiplanos_dxf import (
    dwg_to_dxf_with_oda,
    leer_bloques_y_instances,
    exportar_plantilla_excel,
    generar_planos_desde_excel
)

from utils_dxf import load_config, save_config


class App:
    def __init__(self, root):
        self.root = root
        root.title("Generador Multiplanos (DXF ↔ DWG)")
        root.geometry("720x460")

        frm = ttk.Frame(root, padding=12)
        frm.pack(expand=True, fill="both")

        # ==============================================================
        #  CARGAR CONFIG (ODA PATH DESDE config.json)
        # ==============================================================
        cfg = load_config()
        self.oda_path = tk.StringVar(value=cfg.get("oda_path", ""))

        ttk.Label(frm, text="Ruta ODAFileConverter.exe:").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.oda_path, width=60).grid(row=0, column=1, sticky="w")
        ttk.Button(frm, text="Buscar exe", command=self.select_oda_exe).grid(row=0, column=2, sticky="w")

        ttk.Separator(frm).grid(row=1, column=0, columnspan=3, sticky="ew", pady=6)

        # ==============================================================
        #  BOTONES PRINCIPALES
        # ==============================================================
        ttk.Button(frm,
                   text="1) Cargar DWG (convierte internamente a DXF)",
                   command=self.cargar_dwg).grid(row=2, column=0, columnspan=3,
                                                 sticky="ew", pady=6)

        ttk.Button(frm,
                   text="2) Analizar DXF (mostrar bloques / atributos)",
                   command=self.analizar_dxf).grid(row=3, column=0, columnspan=3,
                                                   sticky="ew", pady=6)

        ttk.Button(frm,
                   text="3) Exportar plantilla Excel",
                   command=self.exportar_excel).grid(row=4, column=0, columnspan=3,
                                                     sticky="ew", pady=6)

        ttk.Button(frm,
                   text="4) Importar Excel y Generar Planos",
                   command=self.importar_excel_generar).grid(row=5, column=0,
                                                             columnspan=3,
                                                             sticky="ew", pady=6)

        # Estado info
        self.label_info = ttk.Label(frm, text="Estado: esperando acción", anchor="w")
        self.label_info.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(10,0))

        # Internos
        self.current_dwg = None
        self.current_dxf = None
        self.last_bloques = {}
        self.last_inserts = []


    # ==============================================================
    #  SELECCIONAR ODA EXE → GUARDAR EN config.json
    # ==============================================================
    def select_oda_exe(self):
        p = filedialog.askopenfilename(
            title="Selecciona ODAFileConverter.exe",
            filetypes=[("Executable", "*.exe"), ("Todos", "*.*")]
        )
        if p:
            self.oda_path.set(p)
            save_config({"oda_path": p})
            messagebox.showinfo("Guardado", "Ruta ODA guardada en config.json")


    # ==============================================================
    # 1) CARGAR DWG (→ convertir a DXF)
    # ==============================================================
    def cargar_dwg(self):
        oda = self.oda_path.get()
        if not oda or not Path(oda).exists():
            messagebox.showerror("ODA no encontrado",
                                 "Debe seleccionar el ejecutable ODAFileConverter.exe")
            return

        dwg = filedialog.askopenfilename(
            title="Selecciona archivo DWG",
            filetypes=[("DWG files", "*.dwg")]
        )
        if not dwg:
            return

        self.current_dwg = dwg
        salida_dir = Path(dwg).parent / "converted_dxf"

        try:
            self.label_info.config(text="Convirtiendo DWG → DXF (ODA)...")
            dxf = dwg_to_dxf_with_oda(dwg, oda, salida_dir)
            self.current_dxf = dxf

            messagebox.showinfo("OK", f"DXF generado:\n{dxf}")
            self.label_info.config(text=f"DXF generado: {dxf}")

        except Exception as e:
          import traceback
          traceback.print_exc()  # ✔ imprime error real en la consola
          print("ERROR:", repr(e))
          messagebox.showerror("Error", f"No se pudo generar la plantilla:\n{e}")
          self.label_info.config(text="Error exportando Excel")

    # ==============================================================
    # 2) ANALIZAR DXF
    # ==============================================================
    def analizar_dxf(self):
        if not self.current_dxf:
            messagebox.showwarning("No hay DXF",
                                   "Primero carga un DWG y conviértelo a DXF.")
            return

        try:
            bloques, inserts = leer_bloques_y_instances(self.current_dxf)
            self.last_bloques = bloques
            self.last_inserts = inserts

            resumen = (
                f"Bloques detectados: {len(bloques)}\n"
                f"Instancias INSERT: {len(inserts)}\n\n"
                f"Primeros bloques:\n{', '.join(list(bloques.keys())[:10])}"
            )

            messagebox.showinfo("Análisis DXF", resumen)
            self.label_info.config(text="DXF analizado correctamente")

        except Exception as e:
            messagebox.showerror("Error", f"No se pudo analizar DXF:\n{e}")
            self.label_info.config(text="Error analizando DXF")


    # ==============================================================
    # 3) EXPORTAR PLANTILLA EXCEL
    # ==============================================================
    def exportar_excel(self):
        if not self.current_dxf:
            messagebox.showwarning("Sin DXF",
                                   "Necesitas cargar y analizar un DXF primero.")
            return

        n = simpledialog.askinteger(
            "Número de planos",
            "¿Cuántos planos deseas generar?",
            minvalue=1,
            initialvalue=1
        )
        if not n:
            return

        out_excel = filedialog.asksaveasfilename(
            title="Guardar plantilla Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not out_excel:
            return

        try:
            # si no analizaste antes, analizo ahora
            if not self.last_bloques:
                b, i = leer_bloques_y_instances(self.current_dxf)
                self.last_bloques = b
                self.last_inserts = i
             

            exportar_plantilla_excel(out_excel, n,
                                     self.last_bloques, self.last_inserts)

            messagebox.showinfo("OK", f"Plantilla creada:\n{out_excel}")
            self.label_info.config(text=f"Plantilla Excel creada")

        except Exception as e:
            messagebox.showerror("Error",
                                 f"No se pudo generar la plantilla:\n{e}")
            self.label_info.config(text="Error exportando Excel")


    # ==============================================================
    # 4) IMPORTAR EXCEL → GENERAR N PLANOS
    # ==============================================================
    def importar_excel_generar(self):
        oda = self.oda_path.get()
        if not oda or not Path(oda).exists():
            messagebox.showerror("ODA no encontrado",
                                 "Debe seleccionar ODAFileConverter.exe primero.")
            return

        excel = filedialog.askopenfilename(
            title="Selecciona Excel de planos",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not excel:
            return

        salida = filedialog.askdirectory(
            title="Selecciona carpeta salida DXF/DWG"
        )
        if not salida:
            return

        # plantilla DXF origen
        if not self.current_dxf:
            tpl = filedialog.askopenfilename(
                title="Selecciona DXF plantilla",
                filetypes=[("DXF", "*.dxf")]
            )
            if not tpl:
                messagebox.showwarning("Falta plantilla",
                                       "Se necesita un DXF plantilla.")
                return
            template = tpl
        else:
            template = self.current_dxf

        try:
            self.label_info.config(text="Generando planos...")
            dxfs, dwgs = generar_planos_desde_excel(
                template,
                excel,
                salida,
                oda,
                generar_dwg=True
            )

            messagebox.showinfo(
                "Listo",
                f"Generados:\n{len(dxfs)} DXF\n{len(dwgs)} DWG\nCarpeta:\n{salida}"
            )
            self.label_info.config(text="Planos generados correctamente")

        except Exception as e:
            import traceback
            traceback.print_exc()                     # imprime traceback completo
            print("ERROR DETALLADO:", repr(e))        # detalle exacto
            messagebox.showerror("Error", f"No se generaron los planos:\n{e}")
            self.label_info.config(text="Error generando planos") 
            
def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
