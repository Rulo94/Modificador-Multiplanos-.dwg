# multiplanos_dxf.py
"""
Versión FINAL sin errores de .str en DataFrame.
"""
import tkinter as tk
from tkinter import filedialog
from pathlib import Path
import ezdxf
import pandas as pd
import shutil
import tempfile

from utils_dxf import run_oda_converter, ensure_folder


# ============================================================================
# 1) CONVERTIR DWG A DXF CON ODA
# ============================================================================
def dwg_to_dxf_with_oda(dwg_file, oda_exe_path, out_folder=None, dxf_version="2013"):
    dwg_file = Path(dwg_file)
    oda_exe_path = Path(oda_exe_path)

    if out_folder is None:
        out_folder = dwg_file.parent / "converted_dxf"
    out_folder = Path(out_folder)
    out_folder.mkdir(parents=True, exist_ok=True)

    in_tmp = Path(tempfile.mkdtemp(prefix="oda_in_"))
    out_tmp = Path(tempfile.mkdtemp(prefix="oda_out_"))

    try:
        shutil.copy2(str(dwg_file), in_tmp / dwg_file.name)

        run_oda_converter(
            oda_path=str(oda_exe_path),
            input_folder=str(in_tmp),
            output_folder=str(out_tmp),
            convert_to="DXF",
            version=dxf_version,
            recursive=False,
            audit=True
        )

        # encontrar DXF
        stem = dwg_file.stem
        out_file = next(out_tmp.glob(f"{stem}*.dxf"), None)
        if out_file is None:
            out_file = next(out_tmp.glob("*.dxf"), None)
        if out_file is None:
            raise RuntimeError("ODA no generó DXF")

        destino = out_folder / out_file.name
        if destino.exists():
            destino.unlink()
        shutil.move(str(out_file), destino)

        return str(destino)

    finally:
        shutil.rmtree(in_tmp, ignore_errors=True)
        shutil.rmtree(out_tmp, ignore_errors=True)



# ============================================================================
# 2) LEER BLOQUES Y ATRIBUTOS
# ============================================================================
def leer_bloques_y_instances(dxf_path):
    doc = ezdxf.readfile(dxf_path)
    msp = doc.modelspace()

    bloques_def = {}

    # Correcto: doc.blocks es iterable
    for blk in doc.blocks:
        tags = [e.dxf.tag for e in blk if e.dxftype() == "ATTDEF"]
        if tags:
            bloques_def[blk.name] = tags

    inserts = []
    for ins in msp.query("INSERT"):
        attrs = {att.dxf.tag: att.dxf.text for att in ins.attribs}
        inserts.append({
            "block": ins.dxf.name,
            "insert_point": (ins.dxf.insert.x, ins.dxf.insert.y),
            "attribs": attrs
        })

    return bloques_def, inserts



# ============================================================================
# 3) EXPORTAR EXCEL VERTICAL
# ============================================================================
def exportar_plantilla_excel(path_out, num_planos, bloques_def, inserts_sample):
    """
    Exporta los bloques y atributos a Excel, evitando duplicados y valores None.
    """
    try:
        print("=== exportar_plantilla_excel() INICIO ===")
        filas = []

        # 1) Recorrer bloques_def
        for bloque, tags in bloques_def.items():
            for t in tags:
                if t:  # ignorar None o vacío
                    filas.append((bloque.strip(), t.strip()))

        # 2) Recorrer inserts_sample
        for ins in inserts_sample:
            bname = ins.get("block") or ins.get("name") or "SIN_NOMBRE"
            bname = str(bname).strip()

            attribs = ins.get("attribs", {})
            if not isinstance(attribs, dict):
                continue

            for tag in attribs.keys():
                if tag:
                    filas.append((bname, str(tag).strip()))

        # 3) Eliminar duplicados
        filas = sorted(list(dict.fromkeys(filas)))

        # 4) Crear DataFrame
        plano_cols = [f"PLANO_{i:03d}" for i in range(num_planos)]
        df = pd.DataFrame(filas, columns=["Bloque", "Atributo"])

        # columnas vacías por plano
        for col in plano_cols:
            df[col] = ""

        # 5) Exportar Excel
        with pd.ExcelWriter(path_out, engine="openpyxl") as w:
            df.to_excel(w, sheet_name="planos", index=False)
            pd.DataFrame([{"num_planos": num_planos}]).to_excel(w, sheet_name="config", index=False)

        print("=== exportar_plantilla_excel() OK ===")
        return path_out

    except Exception as e:
        print("\n******** ERROR EN exportar_plantilla_excel ********")
        import traceback
        traceback.print_exc()
        raise e

# =============================================================================
# GENERAR PLANOS DESDE EXCEL (Formato: Bloque | Atributo | PLANO_000...)
# =============================================================================
def generar_planos_desde_excel(
        origen_dxf_template,
        excel_path,
        salida_folder,
        oda_exe_path,
        generar_dwg=True,
        dxf_version="2013"):

    salida_folder = Path(salida_folder)
    salida_folder.mkdir(parents=True, exist_ok=True)

    # Cargar plantilla DXF
    doc_tpl = ezdxf.readfile(origen_dxf_template)
    msp_tpl = doc_tpl.modelspace()

    # -------------------------------------------------------------------------
    # LEER EXCEL FORMATO NUEVO
    # -------------------------------------------------------------------------
    df = pd.read_excel(excel_path, sheet_name="planos", engine="openpyxl")
    df.columns = [str(c).replace("\n", "").strip() for c in df.columns]

    if not {"Bloque", "Atributo"}.issubset(df.columns):
        raise ValueError("El Excel debe tener columnas 'Bloque' y 'Atributo' en las dos primeras posiciones.")

    plano_cols = [c for c in df.columns if c.upper().startswith("PLANO_")]
    if not plano_cols:
        raise ValueError("No se encontraron columnas del tipo PLANO_000, PLANO_001, etc.")

    df = df.applymap(lambda x: str(x).replace("\n", "").strip() if isinstance(x, str) else x)

    # -------------------------------------------------------------------------
    # GENERAR UN DXF POR COLUMNA DE PLANO
    # -------------------------------------------------------------------------
    dxf_generados = []

    for plano_col in plano_cols:

        plano_id = plano_col.strip()
        nombre_archivo = f"{plano_id}.dxf"

        print(f"> Generando {nombre_archivo}")

        doc = ezdxf.new("R2013")
        msp = doc.modelspace()

        # Copiar bloques
        for blk in doc_tpl.blocks:
            if blk.name not in doc.blocks:
                new_blk = doc.blocks.new(blk.name)
                for ent in blk:
                    try:
                        new_blk.add_entity(ent.copy())
                    except:
                        pass

        # Copiar entidades base
        for ent in msp_tpl:
            try:
                msp.add_entity(ent.copy())
            except:
                pass

        # Rellenar atributos por bloque
        for ent in msp.query("INSERT"):
            blk_name = ent.dxf.name
            df_blk = df[df["Bloque"] == blk_name]

            for _, row in df_blk.iterrows():
                tag = str(row["Atributo"])
                val = row.get(plano_col, "")
                if pd.isna(val):
                    val = ""
                try:
                    ent.add_attrib(tag, str(val))
                except:
                    pass

        salida_dxf = salida_folder / nombre_archivo
        doc.saveas(str(salida_dxf))
        dxf_generados.append(str(salida_dxf))

    # -------------------------------------------------------------------------
    # CONVERTIR A DWG - Pedir al usuario carpeta destino
    # -------------------------------------------------------------------------
    dwg_generados = []

    if generar_dwg:
        # Preguntar al usuario dónde guardar los DWG finales
        root = tk.Tk()
        root.withdraw()  # Oculta la ventana principal
        dwg_folder_path = filedialog.askdirectory(
            title="Seleccione carpeta para guardar los DWG finales"
        )
        root.destroy()

        if not dwg_folder_path:
            print("[DEBUG] Usuario canceló la selección de carpeta DWG")
            dwg_generados = []
        else:
            dwg_folder = Path(dwg_folder_path)
            dwg_folder.mkdir(parents=True, exist_ok=True)  # crear si no existe

            # Convertir DXF a DWG con ODA
            run_oda_converter(
                oda_path=oda_exe_path,
                input_folder=str(salida_folder),  # DXF generados
                output_folder=str(dwg_folder),    # DWG finales
                convert_to="DWG",
                version=dxf_version,
                recursive=False,
                audit=True
            )

            # Guardar DWG generados en la lista
            dwg_list = list(dwg_folder.glob("*.dwg"))
            if not dwg_list:
                print("[DEBUG] ODA no generó ningún DWG en la carpeta seleccionada")
            else:
                dwg_generados = [str(f) for f in dwg_list]
                print(f"[DEBUG] DWG generados: {[f.name for f in dwg_list]}")

    # -------------------------------------------------------------------------
    # Retornar DXF y DWG generados
    # -------------------------------------------------------------------------
    return dxf_generados, dwg_generados