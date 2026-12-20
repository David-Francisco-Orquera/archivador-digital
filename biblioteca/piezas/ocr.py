"""OCR en español con Tesseract portable, sin ventanas negras.

Origen: base_convenios/bc/lectura.py (ocr_imagen, ocr_hoja, localizar_tesseract), probado con
convenios escaneados. Tesseract va en la carpeta tesseract_portable junto al .exe
(empaquetar.copiar_tesseract lo pone; el workflow de GitHub lo instala al armar).

Uso:
    from piezas import ocr
    ocr.disponible()                       -> ruta de tesseract.exe o None
    texto = ocr.ocr_imagen(png_bytes)      # 'spa', psm 3
    texto = ocr.ocr_pagina_pdf(pdf, 0)     # pdf abierto con pymupdf
    datos = ocr.ocr_imagen_tsv(png_bytes)  # palabras con posición y confianza (para tablas)
"""
from __future__ import annotations

import logging
import os
import shutil
import sys
import tempfile
from pathlib import Path

from . import rutas
from .sin_consola import ejecutar


ULTIMO_ERROR = ""        # por qué falló la última lectura con Tesseract ("" si no falló)


def localizar_tesseract() -> str | None:
    base = rutas.carpeta_programa()
    candidatos = [base / "tesseract_portable" / "tesseract.exe",
                  base.parent / "tesseract_portable" / "tesseract.exe",
                  Path(getattr(sys, "_MEIPASS", base)) / "tesseract_portable" / "tesseract.exe",
                  Path(__file__).resolve().parents[2] / "tesseract_portable" / "tesseract.exe",   # el repo (pruebas)
                  Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe"]
    for c in candidatos:
        if c.exists():
            return str(c)
    return shutil.which("tesseract")


def disponible() -> str | None:
    return localizar_tesseract()


def _entorno(exe: str) -> dict:
    env = dict(os.environ)
    tessdata = Path(exe).parent / "tessdata"
    if tessdata.exists():
        env["TESSDATA_PREFIX"] = str(tessdata)
    return env


def configurar_pytesseract() -> str | None:
    """Para código que usa pytesseract: le dice dónde está el exe portable."""
    exe = localizar_tesseract()
    if exe:
        import pytesseract
        pytesseract.pytesseract.tesseract_cmd = exe
        os.environ.update({k: v for k, v in _entorno(exe).items() if k == "TESSDATA_PREFIX"})
    return exe


def _correr(png: bytes, salida: list[str], idioma: str, psm: int, timeout: int) -> str:
    exe = localizar_tesseract()
    if not exe:
        raise RuntimeError("No se encontró Tesseract (carpeta tesseract_portable).")
    with tempfile.TemporaryDirectory(prefix="ocr_") as tmp:
        img = Path(tmp) / "hoja.png"
        img.write_bytes(png)
        r = ejecutar([exe, str(img), "stdout", "-l", idioma, "--psm", str(psm), *salida],
                     timeout=timeout, env=_entorno(exe))
    global ULTIMO_ERROR
    if r.returncode != 0:          # sigue devolviendo "" (los programas lo esperan así), pero queda el porqué
        error = (r.stderr or b"").decode("utf-8", errors="replace").strip().splitlines()
        ULTIMO_ERROR = f"Tesseract no pudo leer la hoja ({exe}): " + (error[-1] if error else f"código {r.returncode}")
        logging.getLogger(__name__).warning(ULTIMO_ERROR)
    return r.stdout.decode("utf-8", errors="replace")


def ocr_imagen(png: bytes, psm: int = 3, idioma: str = "spa", timeout: int = 300) -> str:
    """Texto de una imagen (bytes PNG/JPG/TIFF). psm 3 = página normal, 6 = bloque, 7 = una línea."""
    return _correr(png, [], idioma, psm, timeout)


def ocr_imagen_tsv(png: bytes, psm: int = 3, idioma: str = "spa", timeout: int = 300) -> list[dict]:
    """Palabras con caja y confianza: [{'texto','x','y','ancho','alto','conf','linea','bloque'}]."""
    crudo = _correr(png, ["tsv"], idioma, psm, timeout)
    filas = []
    lineas = crudo.splitlines()
    for ln in lineas[1:]:
        c = ln.split("\t")
        if len(c) < 12 or not c[11].strip():
            continue
        filas.append({"texto": c[11], "x": int(c[6]), "y": int(c[7]), "ancho": int(c[8]), "alto": int(c[9]),
                      "conf": float(c[10]), "linea": (int(c[2]), int(c[3]), int(c[4])), "bloque": int(c[2])})
    return filas


def png_de_pagina(pdf, i: int, dpi: int = 300, gris: bool = True) -> bytes:
    """Página de un PDF (abierto con pymupdf) como PNG. Baja a 200 dpi si la hoja es enorme."""
    import pymupdf
    pag = pdf[i]
    cs = pymupdf.csGRAY if gris else pymupdf.csRGB
    pix = pag.get_pixmap(dpi=dpi, colorspace=cs)
    if pix.width > 6000 or pix.height > 6000:
        pix = pag.get_pixmap(dpi=200, colorspace=cs)
    return pix.tobytes("png")


def ocr_pagina_pdf(pdf, i: int, dpi: int = 300, psm: int = 3) -> str:
    return ocr_imagen(png_de_pagina(pdf, i, dpi), psm=psm)


def a_png(datos: bytes) -> bytes:
    """Cualquier imagen (JPG, BMP, TIFF...) a PNG en gris, para pasarla a ocr_imagen."""
    import io
    from PIL import Image
    im = Image.open(io.BytesIO(datos)).convert("L")
    b = io.BytesIO()
    im.save(b, format="PNG")
    return b.getvalue()
