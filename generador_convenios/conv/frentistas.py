"""Tabla de frentistas del DTC: desde tabla de Word, imagen EMF (texto exacto) o imagen PNG/JPG (OCR).

Resultado común:
    {"origen": "tabla"|"emf"|"ocr", "titulo": [...], "n_frentistas": "19", "encabezados": [...],
     "filas": [{"tipo": "predio"|"seccion", "celdas": [...], "recorte": png_bytes|None, "dudosas": [col,...]}],
     "totales_imagen": {"bordillos": "258,00", "adoquines": "21870,0"}, "avisos": [...]}
"""
from __future__ import annotations

import io
import re
import struct

from .texto import clave, espacios

COLUMNAS = {  # nombre normalizado -> nombre estándar
    "CLAVE CATASTRAL": "CLAVE CATASTRAL", "CEDULA": "CEDULA", "CEDULA RUC": "CEDULA", "APELLIDOS": "APELLIDOS",
    "NOMBRES": "NOMBRES", "CALLE PRINCIPAL": "CALLE PRINCIPAL", "PLACA DOM": "PLACA DOM.",
    "PLACA DOMICILIARIA": "PLACA DOM.", "FRENTE": "FRENTE", "AREA": "AREA", "BORDILLO": "BORDILLOS",
    "BORDILLOS": "BORDILLOS", "ADOQUINES": "ADOQUINES", "ADOQUIN": "ADOQUINES",
}
CLAVE_RE = re.compile(r"^\d{15,25}$")


def nombre_columna(texto: str) -> str | None:
    c = clave(texto)
    if c in COLUMNAS:
        return COLUMNAS[c]
    for k, v in COLUMNAS.items():
        if c.startswith(k):
            return v
    if len(c) >= 4:  # lecturas de OCR con una letra mal ("CATASIRAL", "NOMIBRES")
        from difflib import SequenceMatcher
        mejor = max(COLUMNAS, key=lambda k: SequenceMatcher(None, c, k).ratio())
        if SequenceMatcher(None, c, mejor).ratio() >= 0.8:
            return COLUMNAS[mejor]
    return None


# ---------------------------------------------------------------- tabla de Word
def desde_tabla(filas: list[list[str]]) -> dict:
    r = {"origen": "tabla", "titulo": [], "n_frentistas": "", "encabezados": [], "filas": [], "avisos": [],
         "totales_imagen": {}}
    cab = None
    for i, f in enumerate(filas):
        if any(nombre_columna(x) == "CLAVE CATASTRAL" for x in f):
            cab = i
            break
    if cab is None:
        r["avisos"].append("La tabla de frentistas no tiene la fila de títulos (CLAVE CATASTRAL…).")
        return r
    r["encabezados"] = [x for x in filas[cab]]
    for f in filas[:cab]:
        t = " ".join(x for x in f if x)
        m = re.search(r"FRENTISTAS\s*=\s*(\d+)", t, re.I)
        if m:
            r["n_frentistas"] = m.group(1)
        elif t:
            r["titulo"].append(t)
    for f in filas[cab + 1:]:
        if not any(f):
            continue
        if CLAVE_RE.match(f[0].replace(" ", "")):
            r["filas"].append({"tipo": "predio", "celdas": list(f), "dudosas": []})
        else:
            texto = espacios(" ".join(x for x in f if x and not re.fullmatch(r"[\d,.]+", x)))
            if texto:
                r["filas"].append({"tipo": "seccion", "celdas": [texto] + [""] * (len(f) - 1), "dudosas": []})
    return r


# ---------------------------------------------------------------- EMF (Excel pegado como imagen)
def textos_emf(datos: bytes) -> list[tuple[int, int, str]]:
    """(y, x, texto) de cada registro EMR_EXTTEXTOUTW / EMR_EXTTEXTOUTA."""
    salida, i = [], 0
    while i + 8 <= len(datos):
        tipo, tam = struct.unpack_from("<II", datos, i)
        if tam < 8:
            break
        if tipo in (83, 84):  # A, W
            x, y = struct.unpack_from("<ii", datos, i + 36)
            n, off = struct.unpack_from("<II", datos, i + 44)
            crudo = datos[i + off:i + off + (2 * n if tipo == 84 else n)]
            texto = crudo.decode("utf-16le" if tipo == 84 else "cp1252", "replace")
            if texto.strip():
                salida.append((y, x, texto))
        i += tam
    return salida


def desde_emf(datos: bytes) -> dict:
    r = {"origen": "emf", "titulo": [], "n_frentistas": "", "encabezados": [], "filas": [], "avisos": [],
         "totales_imagen": {}}
    textos = textos_emf(datos)
    if not textos:
        r["avisos"].append("La imagen EMF no trae texto: se debe leer con OCR.")
        return r
    lineas: dict[int, list] = {}
    for y, x, t in textos:  # agrupar por renglón (tolerancia de 4 unidades)
        k = next((k for k in lineas if abs(k - y) <= 4), y)
        lineas.setdefault(k, []).append((x, t))
    ordenadas = [sorted(v) for _, v in sorted(lineas.items())]
    cab_i, columnas = None, []
    for i, lin in enumerate(ordenadas):
        if any(nombre_columna(t) == "CLAVE CATASTRAL" for _, t in lin):
            cab_i, columnas = i, [(x, espacios(t)) for x, t in lin]
            break
    if cab_i is None:
        r["avisos"].append("No encontré los títulos de columna en la imagen de frentistas.")
        return r
    r["encabezados"] = [t for _, t in columnas]
    for lin in ordenadas[:cab_i]:
        t = espacios(" ".join(t for _, t in lin))
        m = re.search(r"FRENTISTAS\s*=\s*(\d+)?", t, re.I)
        if m:
            r["n_frentistas"] = m.group(1) or ""
            resto = t[m.end():].strip()
            if not r["n_frentistas"] and re.fullmatch(r"\d+", resto):
                r["n_frentistas"] = resto
        elif t:
            r["titulo"].append(t)
    xs = [x for x, _ in columnas]
    for lin in ordenadas[cab_i + 1:]:
        celdas = [""] * len(columnas)
        for x, t in lin:
            # columna = la última cuyo inicio queda a la izquierda (números alineados a la derecha incluidos)
            j = max((k for k, cx in enumerate(xs) if cx <= x + 6), default=0)
            celdas[j] = espacios((celdas[j] + " " + t))
        if CLAVE_RE.match(celdas[0].replace(" ", "")):
            r["filas"].append({"tipo": "predio", "celdas": celdas, "dudosas": []})
        elif not celdas[0] and any(celdas):
            nums = [c for c in celdas if re.fullmatch(r"[\d.,]+", c)]
            if len(nums) >= 2:
                r["totales_imagen"] = {"bordillos": nums[-2], "adoquines": nums[-1]}
        elif celdas[0]:
            r["filas"].append({"tipo": "seccion", "celdas": [espacios(" ".join(celdas))] + [""] * (len(celdas) - 1),
                               "dudosas": []})
    return r


# ---------------------------------------------------------------- imagen PNG/JPG (OCR)
TIPOS_COL = {"CLAVE CATASTRAL": "digitos", "CEDULA": "cedula", "FRENTE": "numero", "AREA": "numero",
             "BORDILLOS": "numero", "ADOQUINES": "numero", "PLACA DOM.": "placa"}


def _gris(datos: bytes):
    import cv2
    import numpy as np
    from PIL import Image
    img = Image.open(io.BytesIO(datos))
    if img.mode in ("RGBA", "LA", "P"):
        fondo = Image.new("RGB", img.size, "white")
        img = img.convert("RGBA")
        fondo.paste(img, mask=img.split()[-1])
        img = fondo
    g = np.array(img.convert("L"))
    escala = max(1.0, 2600 / g.shape[1])  # se agranda para que Tesseract lea mejor las letras chicas
    if escala > 1.05:
        g = cv2.resize(g, None, fx=escala, fy=escala, interpolation=cv2.INTER_CUBIC)
    return g, escala


def _lineas(binaria, vertical: bool, minimo: float):
    import cv2
    import numpy as np
    h, w = binaria.shape
    if vertical:
        k = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(10, int(h * minimo))))
    else:
        k = cv2.getStructuringElement(cv2.MORPH_RECT, (max(10, int(w * minimo)), 1))
    m = cv2.morphologyEx(binaria, cv2.MORPH_OPEN, k)
    perfil = m.sum(axis=0 if vertical else 1) / 255
    pos = np.where(perfil > 0)[0]
    grupos = []
    for p in pos:
        if grupos and p - grupos[-1][-1] <= 3:
            grupos[-1].append(p)
        else:
            grupos.append([p])
    return [(g[0], g[-1]) for g in grupos], m


def _ocr(recorte, tipo: str) -> str:
    import pytesseract
    cfg = "--psm 7 --oem 1"
    if tipo in ("digitos", "cedula"):
        cfg += " -c tessedit_char_whitelist=0123456789"
    elif tipo == "numero":
        cfg += " -c tessedit_char_whitelist=0123456789.,"
    try:
        t = pytesseract.image_to_string(recorte, lang="spa", config=cfg)
    except Exception:  # noqa: BLE001
        return ""
    return espacios(t.replace("\n", " ").replace("|", " "))


def _bandas(perfil, umbral: float, minimo: int):
    bandas, ini = [], None
    for i, v in enumerate(perfil):
        if v > umbral and ini is None:
            ini = i
        elif v <= umbral and ini is not None:
            if i - ini >= minimo:
                bandas.append((ini, i))
            ini = None
    if ini is not None and len(perfil) - ini >= minimo:
        bandas.append((ini, len(perfil)))
    return bandas


def _columnas_por_titulos(texto, g):
    """Busca el renglón de títulos (CLAVE CATASTRAL, CEDULA, …) con Tesseract y arma las columnas
    desde donde empieza cada título."""
    import pytesseract
    from PIL import Image
    try:
        d = pytesseract.image_to_data(Image.fromarray(255 - texto), lang="spa", config="--psm 6",
                                      output_type=pytesseract.Output.DICT)
    except Exception:  # noqa: BLE001
        return None
    lineas: dict = {}
    for i, t in enumerate(d["text"]):
        if t.strip():
            k = (d["block_num"][i], d["par_num"][i], d["line_num"][i])
            lineas.setdefault(k, []).append((d["left"][i], d["width"][i], t))
    for palabras in lineas.values():
        palabras.sort()
        unido = clave(" ".join(t for _, _, t in palabras))
        if "CLAVE" not in unido or "CEDULA" not in unido:
            continue
        inicios, actual, fin_ant = [], None, None
        for x, ancho, t in palabras:  # títulos de varias palabras: se unen si están cerca
            if actual is not None and x - fin_ant < 25 and nombre_columna(actual[1]) is None:
                actual = (actual[0], actual[1] + " " + t)
            else:
                if actual:
                    inicios.append(actual)
                actual = (x, t)
            fin_ant = x + ancho
        if actual:
            inicios.append(actual)
        inicios = [(x, t) for x, t in inicios if nombre_columna(t)]
        if len(inicios) < 5:
            return None
        w = g.shape[1]
        bordes = [max(0, x - 12) for x, _ in inicios] + [w]
        return [(a, b) for a, b in zip(bordes, bordes[1:])]
    return None


def desde_imagen(datos: bytes, previo: dict | None = None) -> dict:
    """Lee con OCR una tabla de frentistas que vino como imagen. Cada celda dudosa queda marcada."""
    import cv2
    import numpy as np
    r = {"origen": "ocr", "titulo": [], "n_frentistas": "", "encabezados": [], "filas": [], "avisos": [],
         "totales_imagen": {}}
    g, escala = _gris(datos)
    binaria = cv2.threshold(g, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)[1]
    verticales, mv = _lineas(binaria, True, 0.25)
    horizontales, mh = _lineas(binaria, False, 0.5)
    texto = cv2.subtract(binaria, cv2.bitwise_or(mv, mh))  # solo letras, sin las rayas
    h, w = g.shape
    # columnas = espacios entre rayas verticales de al menos 2 % del ancho
    xs = [0] + [int((a + b) / 2) for a, b in verticales] + [w]
    cols = [(a, b) for a, b in zip(xs, xs[1:]) if b - a > w * 0.02]
    if len(cols) < 5 and not previo:  # imagen sin rayas verticales: columnas según la posición de los títulos
        cols = _columnas_por_titulos(texto, g) or cols
    # renglones: proyección de la tinta en la primera columna (clave catastral), que tiene texto en
    # cada renglón; las bandas demasiado altas (dos renglones pegados) se parten según el paso típico
    x0c, x1c = cols[0] if cols else (0, w)
    perfil = texto[:, x0c:x1c].sum(axis=1) / 255
    perfil_total = texto.sum(axis=1) / 255
    alto_letra = max(8, int(9 * escala))
    bandas = _bandas(perfil, 0, 3)
    bandas_tot = _bandas(perfil_total, 0, 3)
    # renglones sin texto en la primera columna (títulos, totales): se toman de la proyección total
    for a, b in bandas_tot:
        if not any(a < bb and b > aa for aa, bb in bandas):
            bandas.append((a, b))
    bandas.sort()
    unidas = []
    for a, b in bandas:  # tildes o Ñ separadas de su letra
        if unidas and a - unidas[-1][1] <= 2 and (b - unidas[-1][0]) < alto_letra * 1.6:
            unidas[-1] = (unidas[-1][0], b)
        else:
            unidas.append((a, b))
    alturas = sorted(b - a for a, b in unidas if b - a >= alto_letra * 0.8)
    paso = alturas[len(alturas) // 2] if alturas else alto_letra * 1.5
    unidas = [(a, b) for a, b in unidas if b - a >= 4]

    def partir(a, b):
        n = int(round((b - a) / paso)) if (b - a) > paso * 1.6 else 1
        n = max(1, n)
        return [(a + (b - a) * k // n, a + (b - a) * (k + 1) // n) for k in range(n)]
    import pytesseract  # noqa: F401  (falla temprano si no hay Tesseract)

    def celda(y0, y1, c, tipo):
        x0, x1 = cols[c]
        rec = g[max(0, y0 - 4):min(h, y1 + 4), x0 + 4:max(x0 + 5, x1 - 3)]
        if rec.size == 0 or (texto[y0:y1, x0 + 4:x1 - 3] > 0).sum() < 6:
            return ""
        rec = cv2.copyMakeBorder(rec, 12, 12, 12, 12, cv2.BORDER_CONSTANT, value=255)
        return _ocr(rec, tipo)

    estado = "titulo"
    tipos: list[str] = []
    if previo and previo.get("encabezados"):  # continuación de la imagen anterior (sin títulos)
        n = len(previo["encabezados"])
        if len(cols) != n:
            cols = [(int(a * w), int(b * w)) for a, b in previo["_cols_rel"]]
        r["encabezados"] = list(previo["encabezados"])
        tipos = [TIPOS_COL.get(e, "texto") for e in r["encabezados"]]
        estado = "datos"
    pendientes = list(unidas)
    while pendientes:
        y0, y1 = pendientes.pop(0)
        if estado == "datos" and (y1 - y0) > paso * 1.6:  # dos renglones pegados: se parten
            trozos = partir(y0, y1)
            y0, y1 = trozos[0]
            pendientes[0:0] = trozos[1:]
        if estado == "titulo":
            linea = espacios(" ".join(celda(y0, y1, c, "texto") for c in range(len(cols))))
            cl = clave(linea)
            if "CLAVE" in cl and ("CEDULA" in cl or "CATAST" in cl):
                encabezados = [celda(y0, y1, c, "texto") for c in range(len(cols))]
                usadas = [i for i, e in enumerate(encabezados) if e]
                cols = [cols[i] for i in usadas]
                r["encabezados"] = [nombre_columna(encabezados[i]) or encabezados[i] for i in usadas]
                tipos = [TIPOS_COL.get(e, "texto") for e in r["encabezados"]]
                estado = "datos"
                r["_cols_rel"] = [(a / w, b / w) for a, b in cols]
                continue
            m = re.search(r"FRENTISTAS\s*=?\s*(\d+)", linea, re.I)
            if m:
                r["n_frentistas"] = m.group(1)
            elif linea:
                r["titulo"].append(linea)
            continue
        primera = celda(y0, y1, 0, "texto")
        solo_digitos = re.sub(r"[^0-9]", "", primera)
        es_clave = len(solo_digitos) >= 12 and len(re.sub(r"[0-9 ]", "", primera)) <= 3
        celdas = [celda(y0, y1, 0, tipos[0]) if es_clave else primera]
        celdas += [celda(y0, y1, c, tipos[c]) for c in range(1, len(cols))]
        if not any(celdas):
            continue
        rec = g[max(0, y0 - 6):min(h, y1 + 6), :]
        ok, png = cv2.imencode(".png", rec)
        recorte = png.tobytes() if ok else None
        numeros = [c for c in celdas[-3:] if re.fullmatch(r"[\d.,]+", c or "")]
        if es_clave:
            r["filas"].append({"tipo": "predio", "celdas": celdas, "recorte": recorte, "dudosas": []})
        elif len(numeros) >= 2 and not any(celdas[1:4]) and sum(bool(c) for c in celdas[1:]) <= 3:
            r["totales_imagen"] = {"bordillos": numeros[-2], "adoquines": numeros[-1]}
            if re.search(r"[A-Za-zÁÉÍÓÚÑ]{3,}", primera):
                r["filas"].append({"tipo": "seccion", "celdas": [primera] + [""] * (len(celdas) - 1),
                                   "recorte": recorte, "dudosas": []})
        elif len(numeros) >= 2 and any(celdas[1:4]):
            r["filas"].append({"tipo": "predio", "celdas": celdas, "recorte": recorte, "dudosas": [0]})
        else:
            texto_sec = espacios(" ".join(c for c in celdas if c and not re.fullmatch(r"[\d.,]+", c)))
            if texto_sec and re.search(r"[A-Za-zÁÉÍÓÚÑ]{3,}", texto_sec):
                r["filas"].append({"tipo": "seccion", "celdas": [texto_sec] + [""] * (len(celdas) - 1),
                                   "recorte": recorte, "dudosas": []})
    if not r["encabezados"]:
        r["avisos"].append("No pude encontrar los títulos de columna en la imagen: hay que escribir la tabla a mano.")
    return r


def leer_frentistas(bloque: dict | None) -> dict:
    """Une todo: tabla de Word, EMF o una o varias imágenes seguidas."""
    vacio = {"origen": "ninguno", "titulo": [], "n_frentistas": "", "encabezados": [], "filas": [],
             "avisos": ["El DTC no trae tabla de frentistas."], "totales_imagen": {}}
    if not bloque:
        return vacio
    if bloque["origen"] == "tabla":
        return desde_tabla(bloque["filas"])
    total = None
    for img in bloque.get("imagenes", []):
        nombre = img["nombre"].lower()
        if nombre.endswith((".emf", ".wmf")):
            parte = desde_emf(img["datos"])
            if not parte["filas"]:
                continue
        else:
            parte = desde_imagen(img["datos"], previo=total)
        if total is None:
            total = parte
        else:
            total["filas"].extend(parte["filas"])
            total["avisos"].extend(parte["avisos"])
            if parte["totales_imagen"]:
                total["totales_imagen"] = parte["totales_imagen"]
    return total or vacio
