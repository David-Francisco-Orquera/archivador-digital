"""Revisar un escaneado contra la carpeta de entrega (pantalla "7. Revisar escaneado").

David imprime y escanea, en un solo PDF (solo imagen), los documentos de una carpeta
de entrega. Este modulo hace el OCR de ese escaneado y dice que documentos de la
carpeta ya estan, cuales estan incompletos y cuales faltan todavia.

Como compara (anti-confusion):
  - Carpeta de entrega: cada pagina de cada documento de la carpeta se compara con
    cada pagina del escaneado por lo que DICE (palabras, numeros y montos; las
    palabras del membrete que salen en todas las paginas casi no cuentan). Cada pagina
    del escaneado se asigna a UNA sola pagina esperada (la mas parecida), asi dos
    copias del mismo documento piden dos copias en el escaneado.
  - Una pagina vecina de otra ya encontrada se acepta con menos parecido (las paginas
    de firmas o anexos tienen poco texto).
  - Documentos FISICOS o no encontrados del informe de la entrega (o todo el indice, si
    se elige el indice): no hay archivo con que comparar, se buscan su numero, fecha y
    monto en las paginas del escaneado que no son de otro documento.
  - El OCR de cada pagina del escaneado se guarda en datos\\cache_ocr_escaneado.json:
    al volver a revisar el mismo escaneado con paginas nuevas solo se leen las nuevas.
Nada se modifica: el escaneado y la carpeta quedan intactos.
"""
from __future__ import annotations

import hashlib
import json
import math
import os
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

import pymupdf as fitz

from salida.entrega import FISICO, SUFIJO_INFORME, leerIndice

SUFIJO_REVISION = "_REVISION.xlsx"
SUFIJO_FALTANTES = "_FALTANTES.pdf"
EXT_COMPARABLES = {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".docx"}
EXT_IMAGEN = {".png", ".jpg", ".jpeg", ".tif", ".tiff"}

MIN_PALABRAS = 8          # una pagina con menos palabras utiles no se puede comparar
PARECIDO_SEGURO = 0.30    # parecido (0-1) para dar una pagina por encontrada
PARECIDO_VECINA = 0.15    # basta esto si la pagina anterior o siguiente ya se encontro
PARECIDO_DUDOSO = 0.20    # entre esto y el seguro: pagina dudosa (para revisar)
PESO_NUMERO = 2.5         # numeros (oficio, montos, cedulas) distinguen oficios de la misma plantilla
BONO_VECINA = 0.15        # si la pagina siguiente/anterior tambien coincide, se suma esto x su parecido
OCR_EXPECTED_PAGINAS = 3  # paginas sin texto de un documento esperado: se leen las 3 primeras
MAX_CACHE = 30000

ESTA, INCOMPLETO, REVISAR, FALTA, NO_COMPARABLE = (
    "Está", "Incompleto", "Revisar", "Falta", "Revisar a mano")
ORDEN_ESTADO = {FALTA: 0, INCOMPLETO: 1, REVISAR: 2, NO_COMPARABLE: 3, ESTA: 4}

_VACIAS = set("""
DEL LAS LOS CON POR PARA SIN SOBRE QUE SUS UNA UNOS UNAS ESTE ESTA ESTOS ESTAS ESE ESA
COMO MAS PERO SER HAN HAS HAY FUE SON QUIEN CUAL DONDE CUANDO TODO TODOS TAMBIEN
""".split())
_RE_PREFIJO = re.compile(r"^(\d{1,3}(?:-\d{1,2})?)\s*[-_ ]\s*")


# ====================================================================== texto
def norm(texto: str) -> str:
    t = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in t if not unicodedata.combining(c)).upper()


def palabras(texto: str) -> list[str]:
    """Palabras utiles: letras de 3+ (sin vacias) y numeros de 3+ cifras sin ceros a la izquierda."""
    salida = []
    for p in re.findall(r"[A-Z0-9]+", norm(texto)):
        if p.isdigit():
            p = p.lstrip("0")
            if len(p) >= 3:
                salida.append(p)
        elif len(p) >= 3 and p not in _VACIAS:
            salida.append(p)
    return salida


def primeraLinea(texto: str, largo: int = 90) -> str:
    for linea in (texto or "").splitlines():
        linea = " ".join(linea.split())
        if len(re.findall(r"[A-Za-zÁÉÍÓÚáéíóúñÑ]", linea)) >= 6:
            return linea[:largo]
    return ""


# ====================================================================== datos
@dataclass
class Esperado:
    """Un documento que deberia estar en el escaneado."""
    numero: str                 # "01", "08-2" (prefijo de la carpeta) o N.º del indice
    nombre: str                 # nombre del archivo o descripcion del indice
    ruta: Path | None = None
    descripcion: str = ""
    fecha_texto: str = ""
    paginas: list[str] = field(default_factory=list)   # texto de cada pagina
    por_datos: bool = False     # se busca por numero/fecha/monto (no hay archivo)
    nota_origen: str = ""       # "Físico", "No encontrado en la entrega"...
    # resultado
    estado: str = ""
    encontradas: dict[int, tuple[int, float]] = field(default_factory=dict)  # pag -> (pag_escaneo, parecido)
    dudosas: dict[int, tuple[int, float]] = field(default_factory=dict)
    comparables: list[int] = field(default_factory=list)
    detalle: str = ""

    @property
    def total_paginas(self) -> int:
        return len(self.paginas)

    def paginasEscaneo(self) -> list[int]:
        return sorted({s for s, _ in self.encontradas.values()})


@dataclass
class PaginaEscaneo:
    numero: int        # 1-based
    texto: str
    confianza: float = 0.0
    documento: str = ""   # numero del esperado al que se asigno
    nota: str = ""


def rangos(numeros: list[int]) -> str:
    """[1,2,3,7,9,10] -> '1-3, 7, 9-10'"""
    if not numeros:
        return ""
    numeros = sorted(set(numeros))
    partes, ini, ant = [], numeros[0], numeros[0]
    for n in numeros[1:] + [None]:
        if n is not None and n == ant + 1:
            ant = n
            continue
        partes.append(str(ini) if ini == ant else f"{ini}-{ant}")
        if n is not None:
            ini = ant = n
    return ", ".join(partes)


# ====================================================================== OCR del escaneado
def _configRapida(config: dict) -> dict:
    """Para comparar no hace falta el OCR perfecto: solo se reintenta si la pagina sale muy mal."""
    c = dict(config or {})
    c["confianza_umbral_reintento"] = min(float(c.get("confianza_umbral_reintento", 80)), 60.0)
    return c


def _ocrImagen(gris, config: dict, motor) -> tuple[str, float]:
    """Mismo preprocesado que ocr/procesador.py (giro, enderezado, limpieza) sobre una
    imagen ya renderizada; se puede llamar desde varios hilos a la vez."""
    from ocr import preprocesado as pp
    pre = config.get("preprocesado", {})
    if pre.get("rotacion_osd", True):
        rot = pp.detectarRotacionOSD(gris)
        if rot and pre.get("verificar_rotacion", True):
            sin_girar = motor.ocrPagina(gris).confianza_media
            girada = motor.ocrPagina(pp.aplicarRotacion(gris, rot)).confianza_media
            if girada < sin_girar + 5:
                rot = 0
        if rot:
            gris = pp.aplicarRotacion(gris, rot)
    if pre.get("deskew", True):
        ang = pp.medirInclinacion(gris, limite=float(pre.get("limite_inclinacion_grados", 10)))
        if ang:
            gris = pp.corregirDeskew(gris, ang)
    principal = gris
    if pre.get("eliminar_ruido", True):
        principal = pp.eliminarRuido(principal)
    if pre.get("binarizacion_adaptativa", True):
        principal = pp.binarizacionAdaptativa(principal)
    variantes = {"gris": gris} if principal is not gris else {}
    r = motor.ocrMejorConfirmado(principal, psm_inicial=int(config.get("psm_inicial", 3)),
                                 variantes=variantes)
    return r.texto, round(r.confianza_media, 1)


def _hilos() -> int:
    return max(1, min(4, (os.cpu_count() or 2) - 1))


def huellaPagina(doc: "fitz.Document", i: int) -> str:
    """Huella de la pagina para el cache: bytes de sus imagenes (rapido), o la imagen
    a baja resolucion si no tiene imagenes."""
    pag = doc[i]
    h = hashlib.sha1()
    try:
        imgs = pag.get_images(full=True)
        for img in imgs:
            h.update(doc.xref_stream_raw(img[0]) or b"")
        h.update(pag.read_contents() or b"")
        if not imgs:
            raise ValueError
    except Exception:
        h = hashlib.sha1(pag.get_pixmap(dpi=40, colorspace=fitz.csGRAY).samples)
    h.update(str(pag.rotation).encode())
    return h.hexdigest()


_CANDADO_CACHE = __import__("threading").Lock()


class CacheOcr:
    def __init__(self, ruta: Path | None):
        self.ruta = ruta
        self.datos: dict = {}
        if ruta and ruta.exists():
            # dañada: se aparta (no se pisa) y se vuelve a leer lo necesario (utilidades/json_seguro)
            from utilidades.json_seguro import leer
            self.datos = leer(ruta)

    def get(self, clave):
        return self.datos.get(clave)

    def put(self, clave, valor):
        self.datos.pop(clave, None)
        self.datos[clave] = valor
        while len(self.datos) > MAX_CACHE:
            self.datos.pop(next(iter(self.datos)))

    def guardar(self):
        """Guarda lo leído SIN pisar lo que otra ventana del Archivador (o la lectura de fondo) guardó
        mientras tanto: se junta con lo que ya está en el disco (revisión 2026-12-22, error 10)."""
        if not self.ruta:
            return
        with _CANDADO_CACHE, _CandadoArchivo(self.ruta.with_suffix(".lock")):
            try:
                self.ruta.parent.mkdir(parents=True, exist_ok=True)
                en_disco = {}
                if self.ruta.exists():
                    try:
                        en_disco = json.loads(self.ruta.read_text(encoding="utf-8"))
                        if not isinstance(en_disco, dict):
                            en_disco = {}
                    except (OSError, ValueError):
                        en_disco = {}   # dañado: lo aparta json_seguro al abrir; aquí no se pierde lo nuevo
                juntos = {k: v for k, v in en_disco.items() if k not in self.datos}
                juntos.update(self.datos)            # lo de esta ventana va al final (lo más reciente)
                while len(juntos) > MAX_CACHE:
                    juntos.pop(next(iter(juntos)))
                tmp = self.ruta.with_name(f"{self.ruta.stem}.{os.getpid()}.tmp")
                tmp.write_text(json.dumps(juntos, ensure_ascii=False), encoding="utf-8")
                for intento in range(5):        # en Windows falla si otro lo está reemplazando justo ahora
                    try:
                        tmp.replace(self.ruta)
                        break
                    except PermissionError:
                        if intento == 4:
                            raise
                        import time
                        time.sleep(0.2)
                self.datos = juntos
            except OSError:
                pass


class _CandadoArchivo:
    """Candado simple entre ventanas del Archivador: un archivo .lock que se crea y se borra. Si
    quedó de una ventana que se cerró de golpe (más de 30 s), se ignora. Nunca bloquea más de 5 s."""

    def __init__(self, ruta: Path):
        self.ruta, self.mio = ruta, False

    def __enter__(self):
        import time
        fin = time.monotonic() + 5
        while True:
            try:
                self.ruta.parent.mkdir(parents=True, exist_ok=True)
                os.close(os.open(str(self.ruta), os.O_CREAT | os.O_EXCL | os.O_WRONLY))
                self.mio = True
                return self
            except FileExistsError:
                try:
                    if time.time() - self.ruta.stat().st_mtime > 30:
                        self.ruta.unlink()
                        continue
                except OSError:
                    pass
            except OSError:
                return self                     # carpeta sin permiso: se guarda igual, sin candado
            if time.monotonic() > fin:
                return self
            time.sleep(0.05)

    def __exit__(self, *_):
        if self.mio:
            try:
                self.ruta.unlink()
            except OSError:
                pass


def textoPaginas(ruta: Path, config: dict, cache: CacheOcr, avance=None, cancelado=None,
                 solo: list[int] | None = None, etiqueta: str = "",
                 progreso=None, escribir_original: bool = True, sin_ocr: bool = False,
                 faltan: list | None = None) -> list[tuple[str, float]]:
    """Texto de cada pagina de un PDF: el texto digital si lo tiene, si no OCR (con cache).
    `sin_ocr`: no se pasa OCR ahora; las hojas que lo necesitan quedan vacías y sus índices se
    anotan en `faltan` (para leerlas después, de fondo).
    El OCR corre en varios hilos a la vez (Tesseract es un programa aparte).
    `solo`: indices de pagina a leer con OCR si no tienen texto (las demas quedan vacias).
    `progreso(hechas, total)`: paginas del archivo ya listas (para la barra de cada archivo)."""
    from concurrent.futures import ThreadPoolExecutor

    from ocr import preprocesado as pp
    from ocr.motor_ocr import MotorOCR
    from ocr.procesador import CanceladoPorUsuario

    avance = avance or (lambda t: None)
    config = _configRapida(config)
    dpi = max(int(config.get("dpi_minimo", 300)),
              min(int(config.get("dpi_renderizado", 300)), int(config.get("dpi_maximo", 400))))
    with fitz.open(str(ruta)) as doc:
        if doc.needs_pass:
            raise ValueError(f"El PDF {ruta.name} está protegido con contraseña")
        total = doc.page_count
        progreso = progreso or (lambda h, t: None)
        progreso(0, total)
        salida: list[tuple[str, float] | None] = [None] * total
        pendientes: list[tuple[int, str]] = []
        nuevas: dict[int, tuple[str, float]] = {}   # OCR hecho ahora o traído de la memoria
        for i in range(total):
            pag = doc[i]
            texto_dig = pag.get_text("text") or ""
            # el texto (aunque sea una capa OCR invisible, como en los PDF del Archivador) sirve
            if len(texto_dig.strip()) >= 30:
                salida[i] = (texto_dig, 100.0)
            elif solo is not None and i not in solo:
                salida[i] = ("", 0.0)
            else:
                clave = huellaPagina(doc, i)
                guardado = cache.get(clave)
                if guardado is not None:
                    salida[i] = (guardado.get("t", ""), guardado.get("c", 0.0))
                    nuevas[i] = salida[i]
                else:
                    pendientes.append((i, clave))
        if sin_ocr and pendientes:
            for i, _ in pendientes:
                salida[i] = ("", 0.0)
            if faltan is not None:
                faltan.extend(i for i, _ in pendientes)
            pendientes = []
        listas = total - len(pendientes)
        progreso(listas, total)
        if pendientes:
            n_hilos = _hilos()
            if n_hilos > 1:
                os.environ["OMP_THREAD_LIMIT"] = "1"   # cada Tesseract con un solo nucleo
            motor = MotorOCR(config)

            def ocr(img):
                # hoja en blanco (p. ej. el reverso al escanear por los dos lados): sin OCR
                if (img < 128).mean() < 0.002:
                    return "", 0.0
                try:
                    return _ocrImagen(img, config, motor)
                except Exception:
                    return "", 0.0

            hechas = 0
            with ThreadPoolExecutor(n_hilos) as pool:
                for k in range(0, len(pendientes), n_hilos):
                    if cancelado and cancelado():
                        cache.guardar()
                        raise CanceladoPorUsuario()
                    lote = pendientes[k:k + n_hilos]
                    avance(f"{etiqueta}leyendo (OCR) páginas nuevas: {hechas + 1}-"
                           f"{hechas + len(lote)} de {len(pendientes)}…")
                    imagenes = []
                    for i, _ in lote:
                        try:
                            imagenes.append(pp.rasterizarPagina(doc[i], dpi, color=False))
                        except Exception:
                            imagenes.append(None)
                    resultados = list(pool.map(lambda im: ocr(im) if im is not None else ("", 0.0),
                                               imagenes))
                    for (i, clave), (texto, conf) in zip(lote, resultados):
                        salida[i] = (texto, conf)
                        cache.put(clave, {"t": texto, "c": conf})
                        nuevas[i] = (texto, conf)
                    hechas += len(lote)
                    progreso(listas + hechas, total)
                    if hechas % (n_hilos * 3) < n_hilos:
                        cache.guardar()
            cache.guardar()
    if nuevas and escribir_original:
        # OCR una sola vez: el texto queda dentro del propio PDF (con el archivo ya cerrado)
        from ocr.memoria_ocr import guardarEnOriginal
        if guardarEnOriginal(ruta, nuevas, cache, config):
            avance(f"{etiqueta}texto guardado dentro del PDF (ya no necesita OCR)")
    return salida


def _textoImagen(ruta: Path, config: dict, cache: CacheOcr) -> str:
    """OCR de una imagen suelta (png/jpg) de la carpeta."""
    try:
        with fitz.open(str(ruta)) as img:
            pdf = fitz.open("pdf", img.convert_to_pdf())
        tmp = Path(str(ruta) + ".tmp_revision.pdf")
        try:
            pdf.save(str(tmp))
            pdf.close()
            return textoPaginas(tmp, config, cache)[0][0]
        finally:
            tmp.unlink(missing_ok=True)
    except Exception:
        return ""


def _textoDocx(ruta: Path) -> list[str]:
    """Texto de un Word partido en trozos del tamano de una pagina (~350 palabras)."""
    import zipfile
    from xml.etree import ElementTree as ET
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    try:
        with zipfile.ZipFile(ruta) as z:
            raiz = ET.fromstring(z.read("word/document.xml"))
    except Exception:
        return []
    texto = "\n".join("".join(t.text or "" for t in p.iter(w + "t")) for p in raiz.iter(w + "p"))
    ps = texto.split()
    return [" ".join(ps[i:i + 350]) for i in range(0, len(ps), 350)] or [""]


# ====================================================================== lo esperado
def _esSalidaPropia(p: Path) -> bool:
    n = p.name
    return n.endswith(SUFIJO_REVISION) or n.endswith(SUFIJO_FALTANTES) or n.endswith(SUFIJO_INFORME)


def leerCarpeta(carpeta: Path, config: dict, cache: CacheOcr, excluir: list[Path] = (),
                avance=None, cancelado=None) -> list[Esperado]:
    """Cada archivo de la carpeta de entrega (con subcarpetas) es un documento esperado."""
    avance = avance or (lambda t: None)
    excl = {str(Path(e).resolve()).lower() for e in excluir}
    archivos = sorted((p for p in carpeta.rglob("*") if p.is_file()
                       and not p.name.startswith(("~$", "."))
                       and p.name.lower() not in ("thumbs.db", "desktop.ini")
                       and str(p.resolve()).lower() not in excl and not _esSalidaPropia(p)),
                      key=lambda p: str(p.relative_to(carpeta)).lower())
    esperados = []
    for k, p in enumerate(archivos, start=1):
        m = _RE_PREFIJO.match(p.stem)
        e = Esperado(numero=m.group(1) if m else str(k), nombre=p.name, ruta=p)
        ext = p.suffix.lower()
        avance(f"Leyendo la carpeta: {k} de {len(archivos)} ({p.name[:50]})")
        if ext == ".pdf":
            try:
                e.paginas = [t for t, _ in textoPaginas(
                    p, config, cache, avance=avance, cancelado=cancelado,
                    solo=list(range(OCR_EXPECTED_PAGINAS)), etiqueta=f"{p.name[:40]}: ")]
            except Exception as ex:
                if type(ex).__name__ == "CanceladoPorUsuario":
                    raise
                e.detalle = f"No se pudo abrir el PDF: {ex}"
        elif ext in EXT_IMAGEN:
            e.paginas = [_textoImagen(p, config, cache)]
        elif ext == ".docx":
            e.paginas = _textoDocx(p)
        if not e.paginas:
            e.paginas = [""]
        esperados.append(e)
    return esperados


def leerPendientesInforme(informe: Path) -> list[Esperado]:
    """Documentos del informe de la entrega que NO tienen archivo en la carpeta:
    los FISICOS (falta escanearlos) y los no encontrados. Se buscan por sus datos."""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(informe, read_only=True, data_only=True)
        ws = wb["Entrega"] if "Entrega" in wb.sheetnames else wb.worksheets[0]
        filas = list(ws.iter_rows(values_only=True))
        wb.close()
    except Exception:
        return []
    if not filas:
        return []
    cab = [norm(c or "") for c in filas[0]]

    def col(*claves):
        for i, c in enumerate(cab):
            if any(c.startswith(k) for k in claves):
                return i
        return None

    i_n, i_doc, i_f, i_arch, i_est = (col("N"), col("DOCUMENTO"), col("FECHA"),
                                      col("ARCHIVO DEL"), col("ESTADO"))
    if i_doc is None or i_est is None:
        return []
    grupos: dict[str, Esperado] = {}
    copiados = set()
    for f in filas[1:]:
        def v(i):
            return "" if i is None or i >= len(f) or f[i] is None else str(f[i]).strip()
        num, est = v(i_n), v(i_est)
        if est.startswith(("Copiado", "Extraído")):
            copiados.add(num)
            continue
        if est not in (FISICO, "No encontrado", "No hallado dentro del PDF", "No es el documento"):
            continue
        e = grupos.get(num)
        if e is None:
            e = grupos[num] = Esperado(
                numero=f"Índ. {num}", nombre=v(i_doc), descripcion=v(i_doc), fecha_texto=v(i_f),
                por_datos=True,
                nota_origen="Físico según el índice" if est == FISICO else "No estaba en las carpetas")
        e.descripcion += " " + v(i_arch)
    # si una parte del mismo renglon del indice si se copio, el documento ya esta en la carpeta
    return [e for n, e in grupos.items() if n not in copiados]


def leerIndiceEsperados(indice: Path) -> list[Esperado]:
    entradas, _ = leerIndice(indice)
    salida = []
    for ent in entradas:
        nombres = " ".join(p.nombre for p in ent.pedidos)
        salida.append(Esperado(numero=f"Índ. {ent.numero}", nombre=ent.documento or nombres,
                               descripcion=f"{ent.documento} {nombres}", fecha_texto=ent.fecha_texto,
                               por_datos=True,
                               nota_origen="Físico según el índice" if ent.soporte == "fisico" else ""))
    return salida


# ====================================================================== comparacion por texto
class _Vectores:
    """TF-IDF: las palabras que salen en muchas paginas (membrete, pie) casi no cuentan."""

    def __init__(self, listas: list[list[str]]):
        df = Counter()
        for ps in listas:
            df.update(set(ps))
        n = max(len(listas), 1)
        self.idf = {w: math.log((n + 1) / (c + 1)) + 1.0 for w, c in df.items()}

    def vector(self, ps: list[str]) -> dict[str, float]:
        tf = Counter(ps)
        v = {w: (1 + math.log(c)) * self.idf.get(w, 1.0) * (PESO_NUMERO if w.isdigit() else 1.0)
             for w, c in tf.items()}
        norma = math.sqrt(sum(x * x for x in v.values())) or 1.0
        return {w: x / norma for w, x in v.items()}


def _similitudes(esp_vec: list[tuple[int, int, dict]], esc_vec: list[dict], minimo: float):
    """[(parecido, i_esperado, pag_esperada, i_escaneo)] con parecido >= minimo."""
    inv: dict[str, list[tuple[int, float]]] = {}
    for j, v in enumerate(esc_vec):
        for w, x in v.items():
            inv.setdefault(w, []).append((j, x))
    pares = []
    for ie, pe, v in esp_vec:
        acum: dict[int, float] = {}
        for w, x in v.items():
            for j, y in inv.get(w, ()):
                acum[j] = acum.get(j, 0.0) + x * y
        for j, s in acum.items():
            if s >= minimo:
                pares.append((s, ie, pe, j))
    pares.sort(key=lambda t: -t[0])
    return pares


def compararPorTexto(esperados: list[Esperado], escaneo: list[PaginaEscaneo]) -> None:
    pal_esp = {(ie, pe): palabras(t) for ie, e in enumerate(esperados) if not e.por_datos
               for pe, t in enumerate(e.paginas)}
    pal_esc = [palabras(p.texto) for p in escaneo]
    vec = _Vectores(list(pal_esp.values()) + pal_esc)
    esp_vec = []
    for (ie, pe), ps in pal_esp.items():
        if len(ps) >= MIN_PALABRAS:
            esperados[ie].comparables.append(pe)
            esp_vec.append((ie, pe, vec.vector(ps)))
    esc_vec = [vec.vector(ps) if len(ps) >= MIN_PALABRAS else {} for ps in pal_esc]
    crudos = _similitudes(esp_vec, esc_vec, min(PARECIDO_VECINA, 0.10))
    por_par = {(ie, pe, j): x for x, ie, pe, j in crudos}
    # las paginas seguidas de un mismo documento se apoyan: suma un poco si la vecina coincide
    pares = []
    for x, ie, pe, j in crudos:
        bono = max(por_par.get((ie, pe - 1, j - 1), 0.0), por_par.get((ie, pe + 1, j + 1), 0.0))
        pares.append((x + BONO_VECINA * bono, ie, pe, j))
    pares.sort(key=lambda t: -t[0])
    por_par = {(ie, pe, j): x for x, ie, pe, j in pares}
    mejor_esc: dict[int, float] = {}
    for x, _, _, j in pares:
        mejor_esc[j] = max(mejor_esc.get(j, 0.0), x)

    def sirveVecina(ie, k, jj):
        """Una vecina se acepta con poco parecido, pero no si esa hoja del escaneado se
        parece mucho mas a otro documento."""
        x = por_par.get((ie, k, jj), 0.0)
        return x >= PARECIDO_VECINA and x >= 0.6 * mejor_esc.get(jj, 0.0)

    usada_esc: dict[int, tuple[int, int]] = {}

    def asignar(s, ie, pe, j):
        esperados[ie].encontradas[pe] = (j, s)
        usada_esc[j] = (ie, pe)

    def extender(ie, pe, j):
        """Sigue con las paginas vecinas del MISMO documento en el escaneado (en los dos
        sentidos), asi dos copias casi iguales no se mezclan entre si."""
        e = esperados[ie]
        for paso_e in (1, -1):
            for paso_s in (1, -1):
                k, jj = pe + paso_e, j + paso_s
                while (k in e.comparables and k not in e.encontradas and jj not in usada_esc
                       and sirveVecina(ie, k, jj)):
                    asignar(por_par[(ie, k, jj)], ie, k, jj)
                    k, jj = k + paso_e, jj + paso_s

    # 1) paginas seguras, de la mas parecida a la menos, y enseguida sus vecinas
    for s, ie, pe, j in pares:
        if s < PARECIDO_SEGURO:
            break
        if j not in usada_esc and pe not in esperados[ie].encontradas:
            asignar(s, ie, pe, j)
            extender(ie, pe, j)
    # 2b) paginas en medio: si las paginas 1 y 5 del archivo estan seguidas en el escaneado
    #     (con 3 hojas libres entre ellas), esas hojas son las paginas 2-4 (fotos, tablas
    #     que el OCR lee mal)
    entre: set[tuple[int, int]] = set()
    for ie, e in enumerate(esperados):
        orden = sorted(e.encontradas.items())
        for (pa, (ja, _)), (pb, (jb, _)) in zip(orden, orden[1:]):
            if pb - pa > 1 and jb - ja == pb - pa and all(
                    ja + d not in usada_esc for d in range(1, pb - pa)):
                for d in range(1, pb - pa):
                    if pa + d in e.comparables:
                        asignar(por_par.get((ie, pa + d, ja + d), 0.0), ie, pa + d, ja + d)
                        entre.add((ie, pa + d))
    # 3) dudosas: la mejor pagina libre del escaneo, para avisar
    for s, ie, pe, j in pares:
        if s < PARECIDO_DUDOSO:
            break
        e = esperados[ie]
        if pe not in e.encontradas and pe not in e.dudosas and j not in usada_esc:
            e.dudosas[pe] = (j, s)
    # 4) paginas del escaneo repetidas (igual a una pagina ya encontrada)
    for s, ie, pe, j in pares:
        if s < PARECIDO_SEGURO:
            break
        if j not in usada_esc and not escaneo[j].nota:
            k = esperados[ie].encontradas.get(pe)
            if k:
                escaneo[j].nota = (f"Repetida: igual a la pág. {k[0] + 1} del escaneado "
                                   f"(documento {esperados[ie].numero})")
    for j, (ie, pe) in usada_esc.items():
        escaneo[j].documento = esperados[ie].numero
        escaneo[j].nota = f"Pág. {pe + 1} de {esperados[ie].nombre}" + (
            " (por su lugar entre las demás páginas; el texto no se pudo comparar bien)"
            if (ie, pe) in entre else "")
    # documentos casi iguales (la misma hoja guardada dos veces): para avisar si falta uno
    primera = {ie: v for ie, pe, v in esp_vec if pe == min(esperados[ie].comparables)}

    def casiIgual(ie):
        a = primera.get(ie)
        if not a:
            return None
        for ib, b in primera.items():
            if ib != ie and esperados[ib].estado in (ESTA, INCOMPLETO) and \
                    sum(x * b.get(w, 0.0) for w, x in a.items()) >= 0.70:
                return esperados[ib]
        return None

    for e in esperados:
        if e.por_datos:
            continue
        comp = e.comparables
        enc = [p for p in comp if p in e.encontradas]
        sin_texto = e.total_paginas - len(comp)
        extra = (f" {sin_texto} página(s) sin texto (fotos, planos) no se pudieron comparar."
                 if sin_texto and comp else "")
        if not comp:
            e.estado = NO_COMPARABLE
            e.detalle = (e.detalle or "El archivo no tiene texto que se pueda comparar "
                         "(foto, plano, Excel...): revise a mano si está en el escaneado.")
            continue
        donde = f"Págs. del escaneado: {rangos([j + 1 for j in e.paginasEscaneo()])}."
        if len(enc) == len(comp):
            e.estado = ESTA
            e.detalle = donde + extra
        elif enc:
            faltan = [p + 1 for p in comp if p not in e.encontradas]
            e.estado = INCOMPLETO
            e.detalle = (f"Faltan {len(faltan)} de {len(comp)} páginas (las págs. {rangos(faltan)} "
                         f"del archivo). {donde}{extra}")
        elif e.dudosas:
            j, s = max(e.dudosas.values(), key=lambda t: t[1])
            e.estado = REVISAR
            e.detalle = (f"Parecido a la pág. {j + 1} del escaneado ({s:.0%}), pero no lo "
                         f"suficiente: revise si es este documento.")
        else:
            e.estado = FALTA
            e.detalle = "No aparece en el escaneado."
        if entre and any(k[0] == esperados.index(e) for k in entre):
            e.detalle += " Algunas páginas se dieron por encontradas por su lugar en el escaneado."
    for ie, e in enumerate(esperados):
        if e.estado in (FALTA, REVISAR) and not e.por_datos:
            otro = casiIgual(ie)
            if otro:
                e.detalle += (f" Ojo: es casi igual al N.º {otro.numero}, que sí está; puede ser "
                              "otra copia del mismo documento (si solo hace falta una, ya está).")


# ====================================================================== comparacion por datos
def _partesCodigo(ps: list[str]) -> list[str]:
    # el OCR confunde la O final de Quipux con 0
    return ["O" if p == "0" else p for p in ps]


def compararPorDatos(esperados: list[Esperado], escaneo: list[PaginaEscaneo]) -> None:
    from herramientas import buscador_motor as bm
    partes_pag = [_partesCodigo(bm.partes(p.texto)) for p in escaneo]
    fechas_pag = [bm.fechas(p.texto) for p in escaneo]
    montos_pag = [bm.montos(p.texto) for p in escaneo]
    tipo_pag = [bm.tipo_doc(p.texto[:300]) for p in escaneo]
    n = max(len(escaneo), 1)
    for e in esperados:
        if not e.por_datos:
            continue
        codigos = [(_partesCodigo(ps), fuerte) for ps, fuerte in bm.extraer_codigos(e.descripcion)
                   if fuerte or len(ps[0]) >= 4]
        fechas = bm.fechas(e.fecha_texto) | bm.fechas(e.descripcion)
        montos = bm.montos(e.descripcion)
        tipo = bm.tipo_doc(e.descripcion)
        # un codigo que sale en muchas paginas (p. ej. el del convenio) casi no cuenta
        frec = {tuple(c): sum(bm.contiene_seguido(pp, c) for pp in partes_pag) for c, _ in codigos}
        mejor, mejor_j, motivos_mejor = 0.0, None, []
        for j, pag in enumerate(escaneo):
            puntos, motivos = 0.0, []
            for c, fuerte in codigos:
                if bm.contiene_seguido(partes_pag[j], c):
                    comun = frec[tuple(c)] > max(3, 0.25 * n)
                    puntos += 0.5 if comun else (3.0 if fuerte else 1.5)
                    motivos.append(f"N.º {'-'.join(c)}")
            if fechas & fechas_pag[j]:
                puntos += 1.0
                motivos.append("fecha")
            if montos & montos_pag[j]:
                puntos += 2.0
                motivos.append("monto")
            if tipo and tipo == tipo_pag[j]:
                puntos += 0.5
            if pag.documento:      # es pagina de otro documento: puede ser solo una cita
                puntos *= 0.4
            if puntos > mejor:
                mejor, mejor_j, motivos_mejor = puntos, j, motivos
        e.comparables = [0]
        origen = f" ({e.nota_origen})" if e.nota_origen else ""
        if not codigos and not fechas and not montos:
            e.estado = NO_COMPARABLE
            e.detalle = "El índice no da número, fecha ni monto para buscarlo: revise a mano." + origen
        elif mejor >= 3.0:
            e.estado = ESTA
            e.encontradas[0] = (mejor_j, mejor)
            e.detalle = (f"Pág. {mejor_j + 1} del escaneado (coincide: {', '.join(motivos_mejor)}). "
                         f"Sin archivo para comparar: confirme a la vista.{origen}")
            if not escaneo[mejor_j].documento:
                escaneo[mejor_j].documento = e.numero
                escaneo[mejor_j].nota = f"Parece ser: {e.nombre[:80]}"
        elif mejor >= 1.5:
            e.estado = REVISAR
            e.dudosas[0] = (mejor_j, mejor)
            e.detalle = (f"Quizás la pág. {mejor_j + 1} del escaneado (coincide: "
                         f"{', '.join(motivos_mejor)}).{origen}")
        else:
            e.estado = FALTA
            e.detalle = "No se encontró su número, fecha ni monto en el escaneado." + origen


# ====================================================================== principal
def _carpetaSalida(escaneado: Path, carpeta: Path | None) -> Path:
    """El informe va al lado del escaneado; si el escaneado esta DENTRO de la carpeta de
    entrega, va al lado de la carpeta (para no grabarlo en el CD)."""
    if carpeta:
        try:
            escaneado.resolve().relative_to(carpeta.resolve())
            return carpeta.parent
        except ValueError:
            pass
    return escaneado.parent


def revisarEscaneado(escaneado: str | Path, carpeta: str | Path | None = None,
                     indice: str | Path | None = None, config: dict | None = None,
                     incluir_pendientes: bool = True, cache_ruta: str | Path | None = None,
                     avance: Callable[[str], None] | None = None,
                     cancelado: Callable[[], bool] | None = None,
                     escribir: bool = True) -> dict:
    """Compara el escaneado con la carpeta de entrega (o con el indice) y escribe el informe
    <escaneado>_REVISION.xlsx. Devuelve {esperados, paginas, resumen, informe}."""
    if config is None:
        from config.cargador import cargarConfig
        config = cargarConfig()
    avance = avance or (lambda t: None)
    escaneado = Path(escaneado)
    carpeta = Path(carpeta) if carpeta else None
    indice = Path(indice) if indice else None
    if not escaneado.is_file():
        raise ValueError("No se encontró el escaneado.")
    if not carpeta and not indice:
        raise ValueError("Elija la carpeta de entrega o el índice.")
    cache = CacheOcr(Path(cache_ruta) if cache_ruta else None)

    avance("Leyendo el escaneado…")
    textos = textoPaginas(escaneado, config, cache, avance=avance, cancelado=cancelado,
                          etiqueta="Escaneado: ")
    escaneo = [PaginaEscaneo(numero=i + 1, texto=t, confianza=c) for i, (t, c) in enumerate(textos)]

    esperados: list[Esperado] = []
    informe_entrega = None
    if carpeta:
        if not carpeta.is_dir():
            raise ValueError("No se encontró la carpeta de entrega.")
        esperados = leerCarpeta(carpeta, config, cache, excluir=[escaneado], avance=avance,
                                cancelado=cancelado)
        informe_entrega = Path(str(carpeta) + SUFIJO_INFORME)
        if incluir_pendientes and informe_entrega.is_file():
            esperados += leerPendientesInforme(informe_entrega)
        else:
            informe_entrega = None
    if indice:
        esperados += leerIndiceEsperados(indice)
    if not esperados:
        raise ValueError("La carpeta de entrega está vacía (o el índice no tiene documentos).")

    avance("Comparando el escaneado con los documentos…")
    compararPorTexto(esperados, escaneo)
    compararPorDatos(esperados, escaneo)
    for p in escaneo:
        if not p.documento and not p.nota:
            p.nota = ("Página en blanco o sin texto legible" if len(palabras(p.texto)) < MIN_PALABRAS
                      else "No coincide con ningún documento esperado")

    cuenta = Counter(e.estado for e in esperados)
    resumen = {
        "Escaneado": str(escaneado),
        "Comparado con": "; ".join(str(x) for x in (carpeta, informe_entrega, indice) if x),
        "Páginas del escaneado": len(escaneo),
        "Documentos esperados": len(esperados),
        "Están": cuenta[ESTA], "Incompletos": cuenta[INCOMPLETO],
        "Para revisar": cuenta[REVISAR] + cuenta[NO_COMPARABLE], "Faltan": cuenta[FALTA],
        "Páginas sin identificar": sum(not p.documento and not p.nota.startswith(("Repetida", "Página en"))
                                       for p in escaneo),
        "Fecha": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    salida = {"esperados": esperados, "paginas": escaneo, "resumen": resumen, "informe": None,
              "carpeta_salida": _carpetaSalida(escaneado, carpeta), "escaneado": escaneado}
    if escribir:
        informe = salida["carpeta_salida"] / (escaneado.stem + SUFIJO_REVISION)
        try:
            escribirInforme(informe, esperados, escaneo, resumen)
        except PermissionError:
            informe = informe.with_name(f"{escaneado.stem}_{datetime.now():%H%M%S}{SUFIJO_REVISION}")
            escribirInforme(informe, esperados, escaneo, resumen)
        salida["informe"] = informe
    return salida


def ordenarEsperados(esperados: list[Esperado]) -> list[Esperado]:
    return sorted(esperados, key=lambda e: (ORDEN_ESTADO.get(e.estado, 9), e.por_datos, _clave(e.numero)))


def _clave(numero: str):
    return [int(x) if x.isdigit() else x for x in re.findall(r"\d+|\D+", numero)]


def juntarFaltantes(resultado: dict, incluir_incompletos: bool = True) -> tuple[Path | None, list[str]]:
    """Un PDF con los documentos que faltan (para imprimirlos de una vez).
    De los incompletos solo se ponen las paginas que faltan. Devuelve (ruta, no_incluidos)."""
    salida = fitz.open()
    no_incluidos = []
    for e in sorted(resultado["esperados"], key=lambda e: _clave(e.numero)):
        if e.estado not in (FALTA,) + ((INCOMPLETO,) if incluir_incompletos else ()):
            continue
        if not e.ruta:
            no_incluidos.append(f"{e.numero} {e.nombre} (no hay archivo)")
            continue
        ext = e.ruta.suffix.lower()
        try:
            if ext == ".pdf":
                with fitz.open(str(e.ruta)) as d:
                    if e.estado == FALTA:
                        salida.insert_pdf(d)
                    else:
                        for p in range(d.page_count):
                            if p in e.comparables and p not in e.encontradas:
                                salida.insert_pdf(d, from_page=p, to_page=p)
            elif ext in EXT_IMAGEN:
                with fitz.open(str(e.ruta)) as img:
                    with fitz.open("pdf", img.convert_to_pdf()) as d:
                        salida.insert_pdf(d)
            else:
                no_incluidos.append(f"{e.numero} {e.nombre} (no es PDF: imprímalo aparte)")
        except Exception:
            no_incluidos.append(f"{e.numero} {e.nombre} (no se pudo abrir)")
    if salida.page_count == 0:
        salida.close()
        return None, no_incluidos
    ruta = resultado["carpeta_salida"] / (resultado["escaneado"].stem + SUFIJO_FALTANTES)
    try:
        salida.save(str(ruta), garbage=3, deflate=True)
    except Exception:
        ruta = ruta.with_name(f"{resultado['escaneado'].stem}_{datetime.now():%H%M%S}{SUFIJO_FALTANTES}")
        salida.save(str(ruta), garbage=3, deflate=True)
    salida.close()
    return ruta, no_incluidos


def escribirInforme(ruta: Path, esperados: list[Esperado], escaneo: list[PaginaEscaneo],
                    resumen: dict) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    colores = {ESTA: "E2EFDA", INCOMPLETO: "FFF2CC", REVISAR: "FCE4D6", NO_COMPARABLE: "DDEBF7",
               FALTA: "F8CBAD"}
    wb = Workbook()
    ws = wb.active
    ws.title = "Documentos"
    cols = [("N.º", 9), ("Documento", 60), ("Estado", 16), ("Págs. del archivo", 10),
            ("Págs. del escaneado", 18), ("Detalle", 90)]

    def cabecera(hoja, columnas):
        hoja.append([c for c, _ in columnas])
        for i, (_, ancho) in enumerate(columnas, start=1):
            hoja.column_dimensions[hoja.cell(1, i).column_letter].width = ancho
            hoja.cell(1, i).font = Font(bold=True, color="FFFFFF")
            hoja.cell(1, i).fill = PatternFill("solid", fgColor="305496")
        hoja.freeze_panes = "A2"

    cabecera(ws, cols)
    for e in ordenarEsperados(esperados):
        ws.append([e.numero, e.nombre, e.estado, "" if e.por_datos else e.total_paginas,
                   rangos([j + 1 for j in e.paginasEscaneo()]), e.detalle])
        f = ws.max_row
        ws.cell(f, 3).fill = PatternFill("solid", fgColor=colores.get(e.estado, "FFFFFF"))
        for c in range(1, len(cols) + 1):
            ws.cell(f, c).alignment = Alignment(wrap_text=True, vertical="top")
    ws.auto_filter.ref = ws.dimensions

    wp = wb.create_sheet("Páginas del escaneado")
    cabecera(wp, [("Pág.", 7), ("Documento", 10), ("Qué es", 70), ("Primera línea (OCR)", 70),
                  ("Confianza OCR", 12)])
    for p in escaneo:
        wp.append([p.numero, p.documento, p.nota, primeraLinea(p.texto), round(p.confianza)])
        if not p.documento:
            wp.cell(wp.max_row, 3).fill = PatternFill("solid", fgColor="FFF2CC")

    wr = wb.create_sheet("Resumen")
    for k, v in resumen.items():
        wr.append([k, v])
        wr.cell(wr.max_row, 1).font = Font(bold=True)
    wr.column_dimensions["A"].width = 26
    wr.column_dimensions["B"].width = 100
    wb.save(ruta)
