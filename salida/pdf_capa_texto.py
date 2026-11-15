"""Construccion de PDFs con capa de texto invisible buscable (PyMuPDF).

La pagina visual queda como imagen (o como la pagina original copiada si ya
tenia texto digital) y encima se escribe el texto del OCR con render_mode=3
(invisible), cada palabra en la posicion y con el ancho de su caja. Ctrl+F lo
encuentra y lo resalta sobre la palabra correcta.
"""
from __future__ import annotations

import io
import os
from pathlib import Path

import numpy as np
import pymupdf as fitz
from PIL import Image


# ------------------------- Nombres de archivo -------------------------
_CARACTERES_INVAL_W = '<>:"/\\|?*'
_RESERVADOS_W = {"CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4",
                 "COM5", "COM6", "COM7", "COM8", "COM9", "LPT1", "LPT2",
                 "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"}


def _charInvalido(c: str) -> bool:
    return c in _CARACTERES_INVAL_W or ord(c) < 32 or ord(c) == 127 or not c.isprintable()


def sanearNombre(nombre: str, max_caracteres: int = 100) -> str:
    """Convierte texto en un componente de archivo valido para Windows."""
    limpio = "".join("_" if _charInvalido(c) else c for c in nombre).strip(" .")
    if not limpio:
        limpio = "sin_nombre"
    if limpio.split(".")[0].upper() in _RESERVADOS_W:
        limpio = "_" + limpio
    if len(limpio) > max_caracteres:
        limpio = limpio[:max_caracteres].rstrip(" .")
    return limpio


def nombreUnico(carpeta, base: str, extension: str = ".pdf",
                max_ruta: int = 240) -> Path:
    """Devuelve una ruta no existente, anadiendo _(2), _(3), ... si hace falta.

    Controla la longitud total de la ruta (Windows clasico: 260 caracteres)
    recortando el nombre base si la carpeta es muy profunda.
    """
    carpeta = Path(carpeta)
    disponible = max_ruta - len(str(carpeta)) - 1 - len(extension) - 6  # 6 = "_(99)"
    base = sanearNombre(base, max_caracteres=max(20, min(100, disponible)))
    candidato = carpeta / f"{base}{extension}"
    n = 2
    while candidato.exists():
        candidato = carpeta / f"{base}_({n}){extension}"
        n += 1
    return candidato


# ------------------------- Construccion del PDF -------------------------
def _insertarPalabra(pagina: "fitz.Page", texto: str,
                     caja: tuple[float, float, float, float], dpi: float) -> None:
    """Escribe una palabra invisible (render_mode=3) ocupando su caja.

    caja: (x0, y0, x1, y1) en pixeles de la imagen OCR; se pasa a puntos
    (72/dpi). El tamano de letra se ajusta para que el ANCHO del texto
    coincida con el de la caja (asi el resaltado de Ctrl+F cae en su sitio).
    La fuente base Helvetica cubre latin-1 (incluye tildes y la ñ).
    """
    escala = 72.0 / dpi
    x0, y0, x1, y1 = [v * escala for v in caja]
    texto_limpio = texto.encode("latin-1", "replace").decode("latin-1")
    if not texto_limpio.strip():
        return
    alto_pt = max(y1 - y0, 2.0)
    ancho_1pt = fitz.get_text_length(texto_limpio, fontname="helv", fontsize=1.0)
    tamano = (x1 - x0) / ancho_1pt if ancho_1pt > 0 else alto_pt
    tamano = max(2.0, min(tamano, alto_pt * 1.5, 72.0))
    base = y1 - alto_pt * 0.15  # linea base aproximada dentro de la caja
    try:
        pagina.insert_text((x0, base), texto_limpio, fontname="helv",
                           fontsize=tamano, render_mode=3)
    except Exception:
        pass  # cajas degeneradas: se omite esa palabra, no se rompe la pagina


class GeneradorPDFCapaTexto:
    """Construye un PDF nuevo: imagen visual + capa de texto invisible."""

    def __init__(self):
        self.doc = fitz.open()

    def agregarPaginaOriginal(self, doc_origen: "fitz.Document", indice: int) -> None:
        """Copia la pagina original intacta (ya tiene texto digital)."""
        self.doc.insert_pdf(doc_origen, from_page=indice, to_page=indice)

    def agregarPaginaOcr(self, imagen: np.ndarray, palabras: list[dict], dpi: int,
                         calidad_jpeg: int = 80) -> None:
        """Agrega una pagina con la imagen (gris o RGB) y la capa de texto.

        palabras: dicts {text, left, top, width, height} en pixeles de `imagen`
        (la imagen ya rotada/enderezada sobre la que se hizo el OCR).
        """
        alto_px, ancho_px = imagen.shape[:2]
        pagina = self.doc.new_page(width=ancho_px * 72.0 / dpi,
                                   height=alto_px * 72.0 / dpi)
        buffer = io.BytesIO()
        Image.fromarray(imagen).save(buffer, format="JPEG", quality=calidad_jpeg,
                                     optimize=True)
        # la imagen ocupa EXACTAMENTE la pagina (en puntos, no en pixeles)
        pagina.insert_image(pagina.rect, stream=buffer.getvalue())
        for w in palabras:
            caja = (w["left"], w["top"], w["left"] + w["width"], w["top"] + w["height"])
            _insertarPalabra(pagina, str(w["text"]), caja, dpi)

    def guardar(self, ruta_salida) -> None:
        os.makedirs(os.path.dirname(str(ruta_salida)) or ".", exist_ok=True)
        self.doc.save(str(ruta_salida), garbage=4, deflate=True)

    def cerrar(self) -> None:
        if self.doc is not None:
            self.doc.close()
            self.doc = None
