# utils_dxf.py
"""
Funciones auxiliares para:
 - cargar/guardar config.json
 - ejecutar ODAFileConverter portable
 - asegurar carpetas
"""

import json
import os
import subprocess
from pathlib import Path

CONFIG_FILE = "config.json"


# =====================================================================================
# 1) CONFIGURACIÓN
# =====================================================================================

def load_config():
    """
    Lee config.json y devuelve dict con al menos {"oda_path": "..."}.
    Si no existe, devuelve configuración vacía.
    """
    if not os.path.exists(CONFIG_FILE):
        return {"oda_path": ""}
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"oda_path": ""}


def save_config(data: dict):
    """
    Guarda configuración en config.json.
    """
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4)


# =====================================================================================
# 2) UTILIDADES DE CARPETAS
# =====================================================================================

def ensure_folder(folder):
    """
    Crea carpeta si no existe.
    """
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    return folder


# =====================================================================================
# 3) EJECUCIÓN GENERAL DE ODA FILE CONVERTER
# =====================================================================================

def run_oda_converter(
        oda_path,
        input_folder,
        output_folder,
        convert_to="DXF",
        version="2013",
        recursive=False,
        audit=True
    ):
    """
    Ejecuta ODAFileConverter para convertir TODOS los archivos en input_folder
    y guardarlos en output_folder.

    - oda_path: ruta al exe portable
    - input_folder: carpeta de entrada
    - output_folder: carpeta salida
    - convert_to: "DXF" o "DWG"
    - version: "2013", "2018", etc.
    - recursive: si incluye subcarpetas
    - audit: correr audit en archivos

    Esta función es usada por multiplanos_dxf.py.
    """
    oda_path = Path(oda_path)

    if not oda_path.exists():
        raise FileNotFoundError(f"ODAFileConverter no encontrado en:\n{oda_path}")

    input_folder = Path(input_folder)
    output_folder = ensure_folder(output_folder)

    if not input_folder.exists():
        raise FileNotFoundError(f"Carpeta de entrada no existe:\n{input_folder}")

    # Convertir DXF→DWG usa ACAD2013/2018
    acad_version = "ACAD" + str(version)

    # Flags para ODA
    recursive_flag = "1" if recursive else "0"
    audit_flag = "1" if audit else "0"

    cmd = [
        str(oda_path),
        str(input_folder),
        str(output_folder),
        acad_version,
        convert_to.upper(),    # DXF o DWG
        recursive_flag,
        audit_flag
    ]

    try:
        subprocess.run(cmd, check=True)
    except subprocess.CalledProcessError as e:
        raise RuntimeError(
            f"Error ejecutando ODAFileConverter:\n\nComando:\n{cmd}\n\nDetalles:\n{e}"
        ) from e


# =====================================================================================
# 4) CONVERSORES DIRECTOS (1 archivo) — opcional
# =====================================================================================

def convert_dwg_to_dxf(oda_path, input_file, output_file, version="2013"):
    """
    Conversión DWG → DXF para un solo archivo, mantiene compatibilidad con GUI antigua.
    """
    input_file = Path(input_file)
    output_file = Path(output_file)

    # Usar run_oda_converter con carpetas temporales
    tmp_in = input_file.parent
    tmp_out = output_file.parent

    run_oda_converter(
        oda_path=oda_path,
        input_folder=tmp_in,
        output_folder=tmp_out,
        convert_to="DXF",
        version=version,
        recursive=False,
        audit=True
    )

    if not output_file.exists():
        raise RuntimeError(f"No se generó el archivo DXF:\n{output_file}")

    return str(output_file)


def convert_dxf_to_dwg(oda_path, input_file, output_file, version="2013"):
    """
    Conversión DXF → DWG para un solo archivo.
    """
    input_file = Path(input_file)
    output_file = Path(output_file)

    tmp_in = input_file.parent
    tmp_out = output_file.parent

    run_oda_converter(
        oda_path=oda_path,
        input_folder=tmp_in,
        output_folder=tmp_out,
        convert_to="DWG",
        version=version,
        recursive=False,
        audit=True
    )

    if not output_file.exists():
        raise RuntimeError(f"No se generó el archivo DWG:\n{output_file}")

    return str(output_file)
