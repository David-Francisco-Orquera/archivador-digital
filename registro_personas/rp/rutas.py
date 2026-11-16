"""Rutas portables: todo vive junto al programa (USB)."""
from __future__ import annotations

import logging
import os
import shutil
import sys
from pathlib import Path


def carpeta_base() -> Path:
    """Carpeta del .exe empaquetado, o registro_personas/ en desarrollo.
    La variable REGISTRO_PERSONAS_BASE permite usar otra (pruebas)."""
    otra = os.environ.get("REGISTRO_PERSONAS_BASE")
    if otra:
        return Path(otra)
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def recurso(nombre: str) -> Path:
    """Archivos que viajan dentro del programa (red de dígitos, lista de barrios)."""
    if getattr(sys, "frozen", False):
        base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
        for c in (base / "rp" / nombre, base / "datos_iniciales" / nombre,
                  carpeta_base() / "datos_iniciales" / nombre):
            if c.exists():
                return c
    aqui = Path(__file__).resolve().parent
    for c in (aqui / nombre, aqui.parent / "datos_iniciales" / nombre):
        if c.exists():
            return c
    return aqui / nombre


def carpeta_datos() -> Path:
    d = carpeta_base() / "datos"
    d.mkdir(parents=True, exist_ok=True)
    return d


def localizar_tesseract() -> str | None:
    """tesseract_portable junto al programa; si no, el del sistema (desarrollo)."""
    for base in (carpeta_base(), carpeta_base().parent):
        exe = base / "tesseract_portable" / "tesseract.exe"
        if exe.exists():
            os.environ["TESSDATA_PREFIX"] = str(exe.parent / "tessdata")
            return str(exe)
    return shutil.which("tesseract")


def configurar_log() -> logging.Logger:
    log = logging.getLogger("registro")
    if log.handlers:
        return log
    log.setLevel(logging.INFO)
    try:
        carpeta = carpeta_base() / "logs"
        carpeta.mkdir(parents=True, exist_ok=True)
        h = logging.FileHandler(carpeta / "registro.log", encoding="utf-8")
        h.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
        log.addHandler(h)
    except OSError:
        log.addHandler(logging.NullHandler())
    return log
