"""Memorando de entrega de expedientes (foto o PDF): leer su tabla (No. / No. CC / CALLE, agrupada por
parroquia), saber qué filas vienen resaltadas con marcador y buscar en una carpeta el DTC de cada calle.
"""
from __future__ import annotations

import itertools
import re
from pathlib import Path

from .matriz import PALABRAS_VACIAS, _peso
from .texto import clave, espacios

# Con esto empieza una fila nueva de la tabla (lo demás es la segunda línea de la fila anterior)
INICIO_FILA = re.compile(r"^(CALL?[EI]|CALLEJ[OÓ]N|PASAJE|PSJE|AVENIDA|AV\.?|CARRERA|V[IÍ]A|LAGUNA|SENDERO|ESCALINATA|"
                         r"CAMINO|PROLONGACI[OÓ]N|ENTRADA|INGRESO|PARROQUIA)\b")
IMPRESA = re.compile(r"^[A-ZÁÉÍÓÚÑÜ0-9/.,\-()°ºª\"“”]+$")  # la tabla está impresa en MAYÚSCULAS
EXT_IMAGEN = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp")


# ------------------------------------------------------------------ lectura
def _limpiar_linea(palabras: list[str]) -> str:
    """De una línea leída se queda con el texto impreso: fuera números de la izquierda, rayas de la
    tabla y lo escrito a mano (que sale con minúsculas o signos raros)."""
    buenas = []
    for w in palabras:
        w = w.strip("[]|¡!_‘’'`")
        if not buenas:
            w = w.lstrip("(\"“-.,")
        if not w:
            continue
        if not buenas:
            if len(re.sub(r"[^A-ZÁÉÍÓÚÑÜ]", "", w)) >= 3 and IMPRESA.match(w):
                buenas.append(w)
            continue
        if not IMPRESA.match(w):
            break
        buenas.append(w)
    while buenas and not re.search(r"[A-ZÁÉÍÓÚÑÜ0-9]", buenas[-1]):
        buenas.pop()
    return " ".join(buenas).strip(" ,-")


def filas_desde_lineas(lineas: list[tuple]) -> list[dict]:
    """[(texto de la línea, ¿resaltada?[, ¿fila nueva?])] -> filas {'calle', 'parroquia', 'resaltada'} desde el
    título CALLE. Si se sabe (por las rayas de la tabla) si la línea empieza fila, se usa eso."""
    filas, parroquia, en_tabla, anterior_titulo = [], "", False, False
    for texto, resaltada, *resto in lineas:
        nueva = resto[0] if resto else None
        t = espacios(texto)
        if not t:
            continue
        if not en_tabla:
            if re.search(r"\bCALLE\b", t) and (re.search(r"\bN[O0o]\b|\bCC\b|N[º°o]\.", t) or len(t) < 25):
                en_tabla = True
            continue
        if re.match(r"(?i)^direcci[oó]n:|^documento firmado|firmado electr", t):
            break
        if t.startswith("PARROQUI"):
            t = "PARROQUIA " + re.sub(r"^PARROQUI\w*\s*", "", t)
            palabras = re.sub(r"^PARROQUIA\s+", "", t).split()
            parroquia = " ".join(itertools.takewhile(lambda w: re.fullmatch(r"[A-ZÁÉÍÓÚÑÜ]+", w), palabras))
            anterior_titulo = True
            continue
        empieza = bool(INICIO_FILA.match(t)) if nueva is None else nueva
        if empieza or anterior_titulo or not filas:
            filas.append({"calle": t, "parroquia": parroquia, "resaltada": bool(resaltada)})
        else:
            filas[-1]["calle"] += " " + t
            filas[-1]["resaltada"] = filas[-1]["resaltada"] or bool(resaltada)
        anterior_titulo = False
    for f in filas:
        f["calle"] = espacios(f["calle"])
    return filas


def _numero_memorando(texto: str) -> str:
    m = re.search(r"Memorando\s+Nro\.?\s*([A-Z]{2,5}-[A-Z]{1,6}-\d{4}-\d{3,6}-[A-Z])", texto, flags=re.I)
    return m.group(1).upper() if m else ""


def _recta(puntos: list[tuple[int, int]], ancho: int):
    """x de la columna CALLE según la altura y (mínimos cuadrados, sin los puntos que se alejan)."""
    if len(puntos) < 2:
        x = puntos[0][1] if puntos else int(ancho * 0.33)
        return lambda y: x
    import numpy as np
    ys, xs = np.array([p[0] for p in puntos], float), np.array([p[1] for p in puntos], float)
    xs_med = np.median(xs)
    ok = np.abs(xs - xs_med) < ancho * 0.12
    ys, xs = ys[ok], xs[ok]
    if len(ys) < 2 or np.ptp(ys) < 1:
        x = float(np.median(xs)) if len(xs) else xs_med
        return lambda y: x
    b, a = np.polyfit(ys, xs, 1)
    return lambda y: a + b * y


def leer_imagen(datos: bytes) -> dict:
    """Foto o escaneo del memorando. El marcador (amarillo, naranja, rosado) se detecta por color."""
    import cv2
    import numpy as np
    import pytesseract
    from PIL import Image

    im = cv2.imdecode(np.frombuffer(datos, np.uint8), cv2.IMREAD_COLOR)
    if im is None:
        raise ValueError("No se pudo abrir la imagen.")
    alto, ancho = im.shape[:2]
    if max(alto, ancho) > 4200:  # fotos muy grandes: más lento y no lee mejor
        f = 4200 / max(alto, ancho)
        im = cv2.resize(im, (int(ancho * f), int(alto * f)), interpolation=cv2.INTER_AREA)
        alto, ancho = im.shape[:2]
    g = im.max(axis=2)  # con el canal más claro, el resaltado queda blanco y el texto negro
    b = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 41, 25)
    inv = 255 - b
    rayas_h = None
    for k in ((max(40, ancho // 40), 1), (1, max(40, alto // 50))):  # fuera las rayas de la tabla
        lin = cv2.morphologyEx(inv, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, k))
        inv = cv2.subtract(inv, cv2.dilate(lin, np.ones((3, 3), np.uint8)))
        rayas_h = lin if rayas_h is None else rayas_h
    limpia = 255 - inv
    hsv = cv2.cvtColor(im, cv2.COLOR_BGR2HSV)
    h, s, v = hsv[..., 0], hsv[..., 1], hsv[..., 2]
    marcador = ((s > 70) & (v > 150) & ((h < 40) | (h > 140))).astype(np.float32)  # no el azul del esfero

    # 1ª lectura (hoja entera): número del memorando y dónde está la columna CALLE. La foto puede estar
    # torcida, así que se ajusta una recta x = a + b*y con el inicio de las filas (CALLE, PASAJE...).
    lineas = _lineas_ocr(pytesseract, Image.fromarray(limpia))
    todo = [" ".join(w[4] for w in sorted(ws)) for ws in sorted(lineas, key=lambda ws: min(w[1] for w in ws))]
    puntos = []
    for ws in lineas:
        for w in sorted(ws):
            t = w[4].strip("[]|(\"“")
            if INICIO_FILA.match(t) and len(t) >= 4:
                puntos.append((w[1], w[0]))
                break
    x_de = _recta(puntos, ancho)

    # 2ª lectura solo de la columna CALLE (se borra lo de la izquierda: números y anotaciones),
    # para que las líneas no se mezclen con las de otras filas
    solo = limpia.copy()
    for y in range(alto):
        solo[y, :max(0, int(x_de(y) - ancho * 0.025))] = 255
    lineas = _lineas_ocr(pytesseract, Image.fromarray(solo))

    salida, y_ant = [], None
    for ws in sorted(lineas, key=lambda ws: min(w[1] for w in ws)):
        ws.sort()
        x_calle = int(x_de(min(w[1] for w in ws)))
        derecha = [w for w in ws if w[0] + w[2] > x_calle - ancho * 0.03]
        if not derecha:
            continue
        y0 = min(w[1] for w in derecha)
        y1 = max(w[1] + w[3] for w in derecha)
        x1 = max(w[0] + w[2] for w in derecha)
        en_calle = marcador[y0:y1, max(0, x_calle - 15):x1]
        en_numero = marcador[y0:y1, max(0, x_calle - int(ancho * 0.2)):max(1, x_calle - 20)]
        resaltada = max(en_calle.mean() if en_calle.size else 0, en_numero.mean() if en_numero.size else 0) > 0.08
        # ¿hay una raya de la tabla entre esta línea y la anterior? -> empieza una fila nueva
        nueva = None
        medio = (y0 + y1) // 2
        if y_ant is not None:
            banda = rayas_h[min(y_ant, medio):medio, x_calle:min(ancho, x_calle + int(ancho * 0.3))]
            nueva = bool(banda.size) and bool((banda > 0).any(axis=0).mean() > 0.5)
        y_ant = medio
        salida.append((_limpiar_linea([w[4] for w in derecha]), resaltada, nueva))
    salida = _completar_inicios(salida)
    return {"numero": _numero_memorando("\n".join(todo)), "filas": filas_desde_lineas(salida)}


VOCABULARIO = {"CALLE", "PASAJE", "AVENIDA", "CALLEJON", "LAGUNA", "SENDERO", "PARROQUIA", "HASTA", "DESDE",
               "ENTRE", "SIN", "NOMBRE", "TRAMO", "GUAYAQUIL", "PRINCESA", "TOPE", "LADO", "ESTE", "OESTE"}


def _completar_inicios(lineas: list[tuple]) -> list[tuple]:
    """La raya de la tabla a veces se come la primera letra ('ASAJE', 'UZMAN'): se completa con una palabra
    que sí se leyó entera (en otra parte del memorando o de las de siempre) y termina igual."""
    vocab = set(VOCABULARIO)
    for t, *_ in lineas:
        vocab.update(w.strip(",.") for w in t.split()[1:] if len(w.strip(",.")) >= 4)
    salida = []
    for t, *resto in lineas:
        ps = t.split()
        if ps:
            w = ps[0].rstrip(",.")
            if w == "CALI":
                ps[0] = "CALLE"
            elif w not in vocab and len(w) >= 3:
                cand = {v for v in vocab if v.endswith(w) and 1 <= len(v) - len(w) <= 2}
                if len(cand) == 1:
                    ps[0] = ps[0].replace(w, cand.pop(), 1)
        salida.append((" ".join(ps), *resto))
    return salida


def _lineas_ocr(pytesseract, imagen, psm="6") -> list[list[tuple]]:
    d = pytesseract.image_to_data(imagen, lang="spa", config=f"--psm {psm}", output_type=pytesseract.Output.DICT)
    lineas: dict = {}
    for i, t in enumerate(d["text"]):
        if t.strip():
            k = (d["block_num"][i], d["par_num"][i], d["line_num"][i])
            lineas.setdefault(k, []).append((d["left"][i], d["top"][i], d["width"][i], d["height"][i], t))
    return list(lineas.values())


def leer_pdf(datos: bytes) -> dict:
    """Memorando en PDF (Quipux): se lee el texto; si una hoja es escaneada, se lee como foto."""
    try:
        import pymupdf as fitz
    except ImportError:  # versiones viejas
        import fitz

    doc = fitz.open(stream=datos, filetype="pdf")
    lineas, numero, filas = [], "", []
    for pagina in doc:
        texto = pagina.get_text("text")
        if len(texto.strip()) < 40:
            r = leer_imagen(pagina.get_pixmap(dpi=250).tobytes("png"))
            numero = numero or r["numero"]
            filas += r["filas"]
            continue
        numero = numero or _numero_memorando(texto)
        resaltados = []
        for a in pagina.annots() or []:
            if a.type[0] == 8:  # resaltado puesto en el PDF
                resaltados.append(a.rect)
        for bloque in pagina.get_text("dict")["blocks"]:
            for ln in bloque.get("lines", []):
                t = espacios(" ".join(sp["text"] for sp in ln["spans"]))
                rect = fitz.Rect(ln["bbox"])
                lineas.append((t, any(rect.intersects(r) for r in resaltados)))
    if lineas:
        filas = filas_desde_lineas(_juntar_celdas(lineas)) + filas
    return {"numero": numero, "filas": filas}


def _juntar_celdas(lineas: list[tuple[str, bool]]) -> list[tuple[str, bool]]:
    """En el PDF cada celda sale como línea aparte: los números sueltos (No., No. CC) no son calle."""
    return [(t, r) for t, r in lineas if not re.fullmatch(r"\d{1,4}", t.strip())]


def leer_memorando(nombre: str, datos: bytes) -> dict:
    n = nombre.lower()
    if n.endswith(".pdf"):
        return leer_pdf(datos)
    if n.endswith(EXT_IMAGEN):
        return leer_imagen(datos)
    raise ValueError("El memorando tiene que ser una foto (.jpg, .png) o un PDF.")


# ------------------------------------------------------------------ búsqueda en la carpeta
def _es_informe(nombre: str) -> bool:
    c = clave(nombre)
    return "INFORME" in c or "VIABILIDAD" in c


def archivos_de(carpeta: Path) -> tuple[list[Path], list[Path]]:
    """DTC e informes de viabilidad (.docx) que hay en la carpeta y sus subcarpetas."""
    dtcs, informes = [], []
    for f in carpeta.rglob("*.docx"):
        if f.name.startswith("~$"):
            continue
        (informes if _es_informe(f.name) else dtcs).append(f)
    con_dtc = [f for f in dtcs if "DTC" in clave(f.name)]
    return (con_dtc or dtcs), informes


def _texto_nombre(f: Path, carpeta: Path) -> str:
    """Nombre del archivo y de sus carpetas (dentro de la elegida): ahí suele estar la calle."""
    try:
        partes = f.relative_to(carpeta).parts
    except ValueError:
        partes = (f.name,)
    t = " ".join(Path(p).stem for p in partes)
    t = re.sub(r"[_\-]+", " ", t)
    # lo que tienen todos los archivos no sirve para distinguir (y los números de orden confunden)
    return re.sub(r"(?i)\b(DTC|DOCUMENTO|T[EÉ]CNICO|CONTRACTUAL|ADOQUINADO|INFORME|FINAL|CORREGIDO|"
                  r"COPIA|NUEVO|BLOQUE \d+|N[Oº°]\.?\s*\d+)\b", " ", t)


def _cubre(origen: list[str], destino: set[str], primero: bool = False) -> float:
    """Qué parte de las palabras de origen está en destino. Las de relleno (CALLE, ENTRE…) valen poco;
    con primero=True el primer nombre propio (el de la calle misma) vale doble."""
    from difflib import SequenceMatcher
    total = hallado = 0.0
    doble = primero
    for w in origen:
        peso = _peso(w)
        if doble and peso == 1.0:
            peso, doble = 2.0, False
        total += peso
        if w in destino:
            hallado += peso
        elif not w.isdigit() and len(w) > 3 and any(SequenceMatcher(None, w, x).ratio() >= 0.8 for x in destino):
            hallado += 0.8 * peso  # CORDOVA / CORDOBA, letras mal leídas
    return hallado / total if total else 0.0


def _lista(texto: str) -> list[str]:
    vistas, r = set(), []
    for w in clave(texto).split():
        if w not in PALABRAS_VACIAS and (len(w) > 1 or w.isdigit()) and w not in vistas:
            vistas.add(w)
            r.append(w)
    return r


def _parecido(calle: str, texto: str, archivo: str = "") -> float:
    """Cuánto se parece la calle del memorando al texto (carpetas + nombre del archivo, o vía del DTC).
    Manda que la calle esté en el texto; que el nombre del archivo no tenga otras cosas suma un poco."""
    from difflib import SequenceMatcher
    c, t = _lista(calle), _lista(texto)
    if not c or not t:
        return 0.0
    propio = (_lista(archivo) if archivo else []) or t  # "DTC.docx": la calle está en la carpeta
    p = 0.7 * _cubre(c, set(t), primero=True) + 0.25 * _cubre(propio, set(c))
    p += 0.05 * SequenceMatcher(None, "".join(c), "".join(propio)).ratio()  # GUAYAS YELORO ~ GUAYAS Y EL ORO
    nc, nt = {w for w in c if w.isdigit()}, {w for w in t if w.isdigit()}
    if nc and nt and not (nc & nt):  # PASAJE SIN NOMBRE 4 no es el 5
        p *= 0.6
    elif nc and not nt:
        p *= 0.85
    return round(min(p, 1.0), 3)


_VIAS: dict = {}  # (ruta, fecha) -> vía escrita en el DTC (leerla toma un momento)


def buscar(carpeta: str | Path, filas: list[dict], via_de=None) -> list[dict]:
    """Para cada fila (calle, parroquia) el DTC que mejor coincide. via_de(ruta) -> vía escrita en el DTC:
    confirma entre los más parecidos por nombre y, si ningún nombre se parece, se lee en todos."""
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        raise ValueError(f"No encuentro la carpeta {carpeta}.")
    dtcs, informes = archivos_de(carpeta)
    nombres = {f: _texto_nombre(f, carpeta) for f in dtcs}
    por_carpeta: dict = {}
    for f in dtcs:
        por_carpeta.setdefault(f.parent, []).append(f)

    def via(f: Path) -> str:
        try:
            k = (str(f), f.stat().st_mtime)
        except OSError:
            return ""
        if k not in _VIAS:
            try:
                _VIAS[k] = via_de(f) or ""
            except Exception:  # noqa: BLE001
                _VIAS[k] = ""
        return _VIAS[k]

    r = []
    for fila in filas:
        calle = fila.get("calle", "")
        puntos = {f: _parecido(calle, nombres[f], _texto_nombre(f, f.parent)) for f in dtcs}
        if via_de is not None:
            for f in sorted(dtcs, key=lambda f: -puntos[f])[:4]:
                if puntos[f] > 0.2 and via(f):
                    puntos[f] = max(puntos[f], _parecido(calle, via(f)))
            if not dtcs or max(puntos.values()) < 0.5:  # nombres que no dicen la calle ("DTC 1.docx")
                for f in dtcs:
                    if via(f):
                        puntos[f] = max(puntos[f], _parecido(calle, via(f)))
        candidatos = sorted(((p, f) for f, p in puntos.items()), key=lambda x: -x[0])[:4]
        mejor = candidatos[0] if candidatos and candidatos[0][0] >= 0.5 else None
        dudosa = bool(mejor) and len(candidatos) > 1 and candidatos[1][0] >= mejor[0] - 0.05
        informe = ""
        if mejor:
            mismos = [i for i in informes if i.parent == mejor[1].parent]
            if not (len(mismos) == 1 and len(por_carpeta[mejor[1].parent]) == 1):
                cand = sorted(((_parecido(calle, _texto_nombre(i, carpeta), _texto_nombre(i, i.parent)), i) for i in informes),
                              key=lambda x: -x[0])
                mismos = [cand[0][1]] if cand and cand[0][0] >= 0.6 else []
            informe = str(mismos[0]) if mismos else ""
        r.append({"calle": calle, "parroquia": fila.get("parroquia", ""),
                  "dtc": str(mejor[1]) if mejor else "", "puntos": round(mejor[0], 2) if mejor else 0,
                  "dudosa": dudosa, "informe": informe,
                  "otros": [str(f) for p, f in candidatos[1:3] if p >= 0.3]})
    return r
