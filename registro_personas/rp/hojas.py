"""Lectura de las hojas "Registro de asistencia" escaneadas.

Por cada página: la endereza, encuentra la tabla, recorta cada fila, lee el
encabezado impreso con Tesseract (parroquia, fecha, tema, lugar), detecta las
casillas marcadas (sexo, grupo étnico, grupo prioritario) y sugiere cédula y
celular con el lector de dígitos. La letra a mano la confirma una persona.
"""
from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field
from pathlib import Path

import cv2
import fitz
import numpy as np

from . import digitos
from .textos import clave, parroquia_de_texto

DPI = 200
# columnas angostas del formulario, de izquierda a derecha
CASILLAS = ["AFR", "IND", "MES", "OTR_E", "NyA", "JOV", "MEB", "PcD", "AM", "HOM", "MUJ", "OTR_S"]
ETNIA = {"AFR": "Afroecuatoriano", "IND": "Indígena", "MES": "Mestizo", "OTR_E": "Otro"}
PRIORITARIO = {"NyA": "Niñez y adolescencia", "JOV": "Jóvenes", "MEB": "Mujer embarazada",
               "PcD": "Persona con discapacidad", "AM": "Adulto mayor"}
SEXO = {"HOM": "Hombre", "MUJ": "Mujer", "OTR_S": "Otro"}


@dataclass
class Fila:
    numero: int
    recorte: np.ndarray
    vacia: bool
    cedula_sugerida: str = ""
    cedula_confianza: float = 0.0
    celular_sugerido: str = ""
    sexo: str = ""
    etnia: str = ""
    prioritario: str = ""


@dataclass
class Hoja:
    pagina: int
    reconocida: bool
    encabezado_img: np.ndarray | None = None
    encabezado_texto: str = ""
    parroquia: str = ""
    fecha: str = ""
    tema: str = ""
    lugar: str = ""
    filas: list[Fila] = field(default_factory=list)
    imagen_pagina: np.ndarray | None = None  # solo si no se reconoció la tabla


def hash_archivo(ruta: Path) -> str:
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()


def render(pagina: fitz.Page, dpi: int = DPI) -> np.ndarray:
    pix = pagina.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
    return np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width).copy()


def _lineas(g: np.ndarray):
    b = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 25, 15)
    h, w = b.shape
    hor = cv2.morphologyEx(b, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(10, w // 6), 1)))
    ver = cv2.morphologyEx(b, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(10, h // 25))))
    return b, hor, ver


def _picos(perfil: np.ndarray, umbral: float, dist: int = 8) -> list[int]:
    grupos: list[list[int]] = []
    for x in np.where(perfil > umbral)[0]:
        if grupos and x - grupos[-1][-1] <= dist:
            grupos[-1].append(int(x))
        else:
            grupos.append([int(x)])
    return [int(np.mean(g)) for g in grupos]


def _columnas(xs: list[int], w: int) -> dict | None:
    """Identifica las 4 columnas anchas (cédula, nombres, barrio, celular), las 12 casillas y la firma."""
    if len(xs) < 8:
        return None
    gaps = np.diff(xs)
    angosta = w * 0.03
    # bloque más largo de columnas angostas seguidas
    mejor, ini, n = (0, 0), 0, 0
    for i, gp in enumerate(gaps):
        if gp < angosta:
            if n == 0:
                ini = i
            n += 1
            if n > mejor[1]:
                mejor = (ini, n)
        else:
            n = 0
    ini, n = mejor
    if n < 8 or ini < 4:
        return None
    anchas = xs[ini - 4: ini + 1]  # 5 líneas -> 4 columnas
    casillas = xs[ini: ini + n + 1]
    fin_firma = xs[ini + n + 1] if ini + n + 1 < len(xs) else w - 1
    return {"anchas": anchas, "casillas": casillas, "firma": (casillas[-1], fin_firma)}


def _puntaje_orientacion(g: np.ndarray) -> float:
    _, _, ver = _lineas(g)
    h, w = g.shape
    xs = _picos(ver.sum(0) / 255, h * 0.15)
    der = sum(1 for x in xs if x > w * 0.5)
    return der - (len(xs) - der) + (5 if _columnas(xs, w) else 0)


def enderezar(g: np.ndarray) -> np.ndarray:
    """El formulario es horizontal: prueba los dos giros posibles y elige el que deja
    las casillas angostas a la derecha (así queda el encabezado arriba)."""
    h, w = g.shape
    if h > w:
        candidatos = [cv2.rotate(g, cv2.ROTATE_90_CLOCKWISE), cv2.rotate(g, cv2.ROTATE_90_COUNTERCLOCKWISE)]
    else:
        candidatos = [g, cv2.rotate(g, cv2.ROTATE_180)]
    return max(candidatos, key=_puntaje_orientacion)


def _filas_de_datos(ys: list[int]) -> tuple[int, list[tuple[int, int]]]:
    """Devuelve (borde superior de la fila de títulos, [filas de datos]).
    Las filas de datos son las del final que tienen casi la misma altura."""
    alturas = np.diff(ys)
    if len(alturas) < 3:
        return -1, []
    ref = float(np.median(alturas[-5:]))
    k = len(alturas)
    while k > 0 and abs(alturas[k - 1] - ref) <= ref * 0.3:
        k -= 1
    datos = [(ys[i], ys[i + 1]) for i in range(k, len(alturas))]
    titulos = ys[k - 1] if k >= 1 else ys[0]
    return titulos, datos


def _tinta(b: np.ndarray) -> float:
    if b.size == 0:
        return 0.0
    h, w = b.shape
    m = max(2, int(min(h, w) * 0.12))
    interior = b[m:h - m, m:w - m]
    return float(interior.mean() / 255) if interior.size else 0.0


def _sin_lineas(b: np.ndarray, hor: np.ndarray, ver: np.ndarray) -> np.ndarray:
    sin = cv2.subtract(b, cv2.dilate(hor | ver, np.ones((7, 7), np.uint8)))
    return cv2.morphologyEx(sin, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))


def leer_encabezado(img: np.ndarray, tesseract: str | None) -> str:
    """OCR de una franja del encabezado, celda por celda (Tesseract lee mejor así)."""
    if not tesseract or img is None or img.size == 0:
        return ""
    try:
        import pytesseract
        from PIL import Image
        pytesseract.pytesseract.tesseract_cmd = tesseract
        _, _, ver = _lineas(img)
        h, w = img.shape
        xs = [0] + [x for x in _picos(ver.sum(0) / 255, h * 0.5) if 20 < x < w - 20] + [w]
        textos = []
        for a, z in zip(xs, xs[1:]):
            if z - a < 60:
                continue
            celda = cv2.resize(img[3:h - 3, a + 3:z - 3], None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
            celda = cv2.threshold(celda, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]
            textos.append(pytesseract.image_to_string(Image.fromarray(celda), lang="spa", config="--psm 6").strip())
        completo = pytesseract.image_to_string(
            Image.fromarray(cv2.resize(img, None, fx=1.5, fy=1.5, interpolation=cv2.INTER_CUBIC)),
            lang="spa", config="--psm 6").strip()
        return " | ".join(t for t in textos if t) + "\n" + completo
    except Exception:  # noqa: BLE001 - sin OCR se llena a mano
        return ""


def interpretar_encabezado(texto: str) -> dict:
    t = texto or ""
    sal = {"parroquia": "", "fecha": "", "tema": "", "lugar": ""}
    m = re.search(r"PARROQ\w*\s*[:.;]?\s*([^\n|]+)", t, re.I)
    sal["parroquia"] = parroquia_de_texto(m.group(1)) if m else ""
    if not sal["parroquia"]:
        sal["parroquia"] = parroquia_de_texto(t)
    m = re.search(r"(\d{1,2})\D{1,4}?(\d{1,2})\D{1,4}?(20\d\d)", t)
    if m:
        d, mes, a = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= d <= 31 and 1 <= mes <= 12 and 2000 <= a <= 2100:
            sal["fecha"] = f"{a:04d}-{mes:02d}-{d:02d}"
    m = re.search(r"TEMA\s*[:.;]?\s*(.+)", t, re.I)
    if m:
        tema = re.split(r"FECHA|HORA|PARROQ", m.group(1), flags=re.I)[0]
        sal["tema"] = re.sub(r"[|\[\]]", " ", tema).strip(" .:-")
        sal["tema"] = re.sub(r"\s+", " ", sal["tema"])
    m = re.search(r"LUGAR\s*[:.;]?\s*(.+)", t, re.I)
    if m:
        lugar = re.split(r"CONV", m.group(1), flags=re.I)[0]
        sal["lugar"] = re.sub(r"\s+", " ", re.sub(r"[|\[\]]", " ", lugar)).strip(" .:-")
    for k in ("tema", "lugar"):  # basura corta que deja el OCR al final ("o Na")
        palabras = sal[k].split()
        while palabras and len(palabras[-1]) <= 2 and not palabras[-1].isdigit():
            palabras.pop()
        sal[k] = " ".join(palabras)
    return sal


def barrio_en_texto(texto: str, barrios: list[str]) -> str:
    """El barrio más largo de la lista que aparece en el texto (tema o lugar del encabezado)."""
    k = f" {clave(texto)} "
    mejor = ""
    for b in barrios:
        kb = clave(b)
        if kb and f" {kb} " in k and len(kb) > len(clave(mejor)):
            mejor = b
    return mejor


def analizar_pagina(g: np.ndarray, numero: int, red: digitos.Red | None, tesseract: str | None) -> Hoja:
    g = enderezar(g)
    b, hor, ver = _lineas(g)
    h, w = g.shape
    ys = _picos(hor.sum(1) / 255, w * 0.4)
    xs = _picos(ver.sum(0) / 255, h * 0.15)
    cols = _columnas(xs, w)
    titulos, datos = _filas_de_datos(ys)
    if not cols or len(datos) < 2 or titulos <= 0:
        return Hoja(pagina=numero, reconocida=False, imagen_pagina=g)
    hoja = Hoja(pagina=numero, reconocida=True)
    # el recorte llega hasta el celular: así la letra se ve más grande (las casillas se leen solas)
    x0, x_fin = cols["anchas"][0], cols["anchas"][4]
    hoja.encabezado_img = g[0:titulos, :].copy()
    # el encabezado se lee por franjas (TEMA/FECHA/PARROQUIA y LUGAR): de una sola vez Tesseract se salta renglones
    franjas = [(a, z) for a, z in zip(ys, ys[1:]) if z <= titulos and z - a > 30]
    hoja.encabezado_texto = "\n".join(leer_encabezado(g[a:z, :], tesseract) for a, z in franjas[-3:])
    hoja.__dict__.update(interpretar_encabezado(hoja.encabezado_texto))
    limpio = _sin_lineas(b, hor, ver)
    a_ = cols["anchas"]
    for i, (y0, y1) in enumerate(datos, start=1):
        m = int((y1 - y0) * 0.3)  # la letra a mano suele salirse del renglón
        recorte = g[max(0, y0 - m):min(h, y1 + m), max(0, x0 - 4):min(w, x_fin + 4)].copy()
        tinta_datos = max(_tinta(limpio[y0:y1, a_[0]:a_[1]]), _tinta(limpio[y0:y1, a_[1]:a_[2]]),
                          _tinta(limpio[y0:y1, a_[3]:a_[4]]))
        fila = Fila(numero=i, recorte=recorte, vacia=tinta_datos < 0.035)
        if not fila.vacia:
            marcadas = []
            cs = cols["casillas"]
            for j, nombre in enumerate(CASILLAS):
                if j + 1 < len(cs) and _tinta(limpio[y0:y1, cs[j]:cs[j + 1]]) > 0.06:
                    marcadas.append(nombre)
            fila.etnia = ", ".join(ETNIA[c] for c in marcadas if c in ETNIA)
            fila.prioritario = ", ".join(PRIORITARIO[c] for c in marcadas if c in PRIORITARIO)
            sexos = [SEXO[c] for c in marcadas if c in SEXO]
            fila.sexo = sexos[0] if len(sexos) == 1 else ""
            if red is not None:
                ced, conf = digitos.leer_cedula(red, g[y0:y1, a_[0]:a_[1]])
                fila.cedula_sugerida, fila.cedula_confianza = ced, conf
                fila.celular_sugerido = digitos.leer_celular(red, g[y0:y1, a_[3]:a_[4]])
        hoja.filas.append(fila)
    return hoja


def paginas_pdf(ruta: Path):
    doc = fitz.open(str(ruta))
    try:
        for i, p in enumerate(doc, start=1):
            yield i, render(p), len(doc)
    finally:
        doc.close()


def jpg(img: np.ndarray, ancho_max: int = 1500, calidad: int = 70) -> bytes:
    h, w = img.shape[:2]
    if w > ancho_max:
        img = cv2.resize(img, (ancho_max, int(h * ancho_max / w)), interpolation=cv2.INTER_AREA)
    ok, buf = cv2.imencode(".jpg", img, [cv2.IMWRITE_JPEG_QUALITY, calidad])
    return buf.tobytes() if ok else b""
