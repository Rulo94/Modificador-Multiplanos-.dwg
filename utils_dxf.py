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
    if not os.path.exists(CONFIG_FILE):
        return {"oda_path": ""}
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"oda_path": ""}


def save_config(data: dict):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4)


# =====================================================================================
# 2) UTILIDADES DE CARPETAS
# =====================================================================================

def ensure_folder(folder):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    return folder


# =====================================================================================
# 3) EJECUCIÓN GENERAL DE ODA FILE CONVERTER
# =====================================================================================

# Mapas aceptados por TU versión de ODA
VALID_ODA_VERSIONS = {
    "2013": "ACAD2013",
    "ACAD2013": "ACAD2013",

    "2018": "ACAD2018",
    "ACAD2018": "ACAD2018",

    "2010": "ACAD2010",
    "ACAD2010": "ACAD2010",

    "2007": "ACAD2007",
    "ACAD2007": "ACAD2007",

    "2004": "ACAD2004",
    "ACAD2004": "ACAD2004",

    "2000": "ACAD2000",
    "ACAD2000": "ACAD2000",

    "R14": "ACAD14",
    "ACAD14": "ACAD14",

    "R13": "ACAD13",
    "ACAD13": "ACAD13",
}

def normalize_oda_version(v):
    if v is None:
        return "ACAD2013"
    key = str(v).upper().strip()
    if key in VALID_ODA_VERSIONS:
        return VALID_ODA_VERSIONS[key]
    raise ValueError(
        f"Versión inválida '{v}'. Debe ser una de: {', '.join(VALID_ODA_VERSIONS.keys())}"
    )

def run_oda_converter(
        oda_path,
        input_folder,
        output_folder,
        convert_to="DXF",
        version="2013",
        recursive=False,
        audit=True,
    ):
    """
    Ejecuta ODAFileConverter para convertir archivos entre DWG/DXF.
    Compatible con versiones reales que tu ODA acepta.
    """
    oda_path = Path(oda_path)

    if not oda_path.exists():
        raise FileNotFoundError(f"ODAFileConverter no encontrado en:\n{oda_path}")

    input_folder = Path(input_folder)
    output_folder = ensure_folder(output_folder)

    if not input_folder.exists():
        raise FileNotFoundError(f"Carpeta de entrada no existe:\n{input_folder}")

    # Normalizar versión a ACADxxxx
    acad_version = normalize_oda_version(version)

    recursive_flag = "1" if recursive else "0"
    audit_flag = "1" if audit else "0"

    cmd = [
        str(oda_path),
        str(input_folder),
        str(output_folder),
        acad_version,
        convert_to.upper(),
        recursive_flag,
        audit_flag,
    ]

    try:
        subprocess.run(cmd, check=True)
    except subprocess.CalledProcessError as e:
        raise RuntimeError(
            f"Error ejecutando ODAFileConverter:\n\nComando:\n{cmd}\n\nDetalles:\n{e}"
        )


# =====================================================================================
# 4) CONVERSORES DIRECTOS
# =====================================================================================

def convert_dxf_to_dwg(oda_path, input_file, output_file, version="2013"):
    input_file = Path(input_file)
    output_file = Path(output_file)

    run_oda_converter(
        oda_path=oda_path,
        input_folder=input_file.parent,
        output_folder=output_file.parent,
        convert_to="DWG",
        version=version,   # también usar 2013 aquí
        recursive=False,
        audit=True
    )

    if not output_file.exists():
        raise RuntimeError(f"No se generó el DWG:\n{output_file}")

    return str(output_file)
