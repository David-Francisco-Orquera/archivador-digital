"""Genera un formulario "Registro de asistencia" de prueba (sin datos reales).

Dibuja la misma estructura de la hoja real (encabezado, 4 columnas anchas,
12 casillas y firma), escribe datos con una letra "a mano" sencilla y lo guarda
como PDF escaneado y girado 90°, igual que llegan las hojas.
"""
from __future__ import annotations

from pathlib import Path

import fitz
import numpy as np
from PIL import Image, ImageDraw, ImageFont


def _fuente(t):
    return ImageFont.load_default(size=t)


def dibujar(personas: list[dict], parroquia="GUAYAQUIL DE ALPACHACA", fecha="03 - 04 - 2025",
            tema="SOCIALIZACIÓN PROYECTO EN EL BARRIO MIRAVALLE", lugar="CASA BARRIAL DE MIRAVALLE",
            filas=10) -> Image.Image:
    W, H = 2340, 1650
    im = Image.new("L", (W, H), 255)
    d = ImageDraw.Draw(im)
    x0, x1 = 30, 2300
    d.text((600, 120), "GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL SAN MIGUEL DE IBARRA", font=_fuente(34), fill=0)
    d.text((900, 270), "REGISTRO DE ASISTENCIA", font=_fuente(34), fill=0)
    ys = [255, 320, 400, 490, 610]
    for y in ys:
        d.line([(x0, y), (x1, y)], fill=0, width=3)
    d.line([(x0, 255), (x0, 1450)], fill=0, width=3)
    d.line([(x1, 255), (x1, 1450)], fill=0, width=3)
    d.text((40, 335), f"TEMA: {tema}", font=_fuente(26), fill=0)
    d.line([(1050, 320), (1050, 400)], fill=0, width=3)
    d.line([(1450, 320), (1450, 400)], fill=0, width=3)
    d.line([(1700, 320), (1700, 400)], fill=0, width=3)
    d.text((1060, 345), f"FECHA: {fecha}", font=_fuente(28), fill=0)
    d.text((1460, 345), "HORA: 18h:00", font=_fuente(28), fill=0)
    d.text((1710, 345), f"PARROQUIA: {parroquia}", font=_fuente(26), fill=0)
    d.text((40, 430), f"LUGAR: {lugar}", font=_fuente(28), fill=0)
    d.text((1710, 430), "CONV. N°:", font=_fuente(28), fill=0)
    xs = [x0, 310, 755, 1050, 1320]
    xs += [1320 + 45 * i for i in range(1, 13)]
    xs += [x1]
    for x in xs:
        d.line([(x, 490), (x, 1450)], fill=0, width=3)
    for t, x in zip(["CÉDULA", "NOMBRES Y APELLIDOS", "BARRIO Y DIRECCIÓN", "CELULAR"], xs):
        d.text((x + 20, 540), t, font=_fuente(24), fill=0)
    alto = (1450 - 610) / filas
    for i in range(filas + 1):
        y = int(610 + i * alto)
        d.line([(x0, y), (x1, y)], fill=0, width=3)
    mano = _fuente(40)
    for i, p in enumerate(personas[:filas]):
        y = int(610 + i * alto + alto * 0.2)
        d.text((xs[0] + 12, y), p.get("cedula", ""), font=mano, fill=40)
        d.text((xs[1] + 12, y), p.get("nombres", ""), font=_fuente(32), fill=40)
        d.text((xs[2] + 12, y), p.get("barrio", ""), font=_fuente(32), fill=40)
        d.text((xs[3] + 12, y), p.get("celular", ""), font=_fuente(34), fill=40)
        for j in p.get("marcas", []):
            cx = xs[4 + j] + 22
            d.line([(cx - 12, y + 5), (cx + 12, y + 40)], fill=0, width=5)
            d.line([(cx + 12, y + 5), (cx - 12, y + 40)], fill=0, width=5)
    return im


def guardar_pdf(paginas: list[Image.Image], ruta: Path, girar=(90, -90)) -> Path:
    doc = fitz.open()
    for i, im in enumerate(paginas):
        g = im.rotate(girar[i % len(girar)], expand=True)
        arr = np.array(g)
        pix = fitz.Pixmap(fitz.csGRAY, g.width, g.height, arr.tobytes(), False)
        pagina = doc.new_page(width=g.width * 72 / 200, height=g.height * 72 / 200)
        pagina.insert_image(pagina.rect, pixmap=pix)
    doc.save(str(ruta))
    doc.close()
    return Path(ruta)


PERSONAS = [
    {"cedula": "1001532355", "nombres": "Cecilia Moreta", "barrio": "Miravalle", "celular": "0991234567", "marcas": [10]},
    {"cedula": "1000637023", "nombres": "Segundo Narvaez", "barrio": "Miravalle", "celular": "0997171833", "marcas": [2, 9]},
    {"cedula": "", "nombres": "Rosa Bolanos", "barrio": "Miravalle la troncal", "celular": ""},
]
