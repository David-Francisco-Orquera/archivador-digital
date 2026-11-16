"""Carpetas del programa (funciona igual desde Python o empaquetado con PyInstaller)."""
from __future__ import annotations

import logging
import os
import shutil
import sys
from pathlib import Path


def carpeta_base() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def recurso(*partes: str) -> Path:
    """Archivos que van dentro del programa (plantilla, página web)."""
    raiz = Path(getattr(sys, "_MEIPASS", carpeta_base()))
    return raiz.joinpath(*partes)


def carpeta_datos() -> Path:
    d = carpeta_base() / "datos"
    d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_salida() -> Path:
    d = carpeta_base() / "convenios_generados"
    d.mkdir(parents=True, exist_ok=True)
    return d


def localizar_tesseract() -> str | None:
    candidatos = [carpeta_base() / "tesseract_portable" / "tesseract.exe",
                  carpeta_base().parent / "tesseract_portable" / "tesseract.exe",
                  Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe"]
    for c in candidatos:
        if c.exists():
            return str(c)
    return shutil.which("tesseract")


def configurar_tesseract() -> str | None:
    ruta = localizar_tesseract()
    if ruta:
        import pytesseract
        pytesseract.pytesseract.tesseract_cmd = ruta
        tessdata = Path(ruta).parent / "tessdata"
        if tessdata.exists():
            os.environ["TESSDATA_PREFIX"] = str(tessdata)
    return ruta


def configurar_log() -> logging.Logger:
    d = carpeta_base() / "logs"
    d.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(filename=str(d / "generador.log"), level=logging.INFO, encoding="utf-8",
                        format="%(asctime)s %(levelname)s %(message)s")
    return logging.getLogger("convenios")
