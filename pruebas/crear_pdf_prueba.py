"""Genera un PDF de prueba para la Fase 1.

Simula un escaneo: no incluye texto digital (capa OCR), solo una imagen.
Contenido: un "oficio" ficticio en español. Permitir regenerarlo con:
    python pruebas/crear_pdf_prueba.py
"""
from __future__ import annotations

from pathlib import Path

import fitz
from PIL import Image, ImageDraw, ImageFont

CARPETA_DATOS = Path(__file__).resolve().parent.parent / "datos_prueba"

LINEAS = [
    ("OFICIO NRO 001-2020-EJEMPLO", 44),
    ("Quito, 2 de octubre de 2020", 30),
    ("", 30),
    ("PARA: Jefe de Departamento", 28),
    ("DE: Coordinador General", 28),
    ("ASUNTO: Prueba de OCR de la Fase 1", 28),
    ("", 28),
    ("Por medio de la presente, remito el informe", 28),
    ("de seguimiento numerado 45/2020 para su", 28),
    ("revision y archivamiento correspondiente.", 28),
]

def fuenteCarpeta(tamano: int):
    """Font sans-serif del sistema (Sin usar internet)."""
    for nombre in ("arialbd.ttf", "arial.ttf", "calibri.ttf"):
        ruta = Path("C:/Windows/Fonts") / nombre
        if ruta.exists():
            return ImageFont.truetype(str(ruta), tamano)
    return ImageFont.load_default()

def crear_pagina(alto: int = 2200, ancho: int = 1700) -> Image.Image:
    imagen = Image.new("RGB", (ancho, alto), color="white")
    dibujar = ImageDraw.Draw(imagen)
    y = 180
    for texto, tamano in LINEAS:
        dibujar.text((140, y), texto, fill="black", font=fuenteCarpeta(tamano))
        y += tamano + 40
    return imagen


def crear_pdf(ruta: Path) -> Path:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    imagen = crear_pagina()
    buffer = __import__("io").BytesIO()
    imagen.save(buffer, format="JPEG", quality=90)
    doc = fitz.open()
    pagina = doc.new_page(width=610, height=790)  # puntos (A4-b), similar a un A4
    pagina.insert_image(fitz.Rect(0, 0, 610, 790), stream=buffer.getvalue())
    doc.save(str(ruta))
    doc.close()
    return ruta


def main() -> int:
    ruta = crear_pdf(CARPETA_DATOS / "oficio_ejemplo_escaneado.pdf")
    print("PDF de prueba generado en:", ruta)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
