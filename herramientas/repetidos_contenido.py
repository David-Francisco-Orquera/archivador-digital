# -*- coding: utf-8 -*-
"""Compara lo que DICEN los PDF y Word para hallar el mismo documento guardado
dos veces de forma distinta (otro tamano, re-guardado, exportado de nuevo).

Reglas para decir que son el mismo documento:
  - el texto se parece mucho (por defecto 80% o mas de frases de 3 palabras iguales);
  - tienen la misma cantidad de paginas (se permite 1 de diferencia) y largo parecido,
    asi un informe que CITA o copia un documento no se confunde con el documento;
  - no tienen distinto numero en el encabezado, distinta fecha ni distintos montos
    (asi dos oficios hechos con la misma plantilla no se confunden).
Los PDF escaneados sin texto no se pueden leer: solo se comparan si son identicos.
"""
import json
import logging
import os
import re
import sys
import unicodedata
import warnings
import zipfile
import xml.etree.ElementTree as ET

_LIB = os.path.join(os.path.dirname(os.path.abspath(__file__)), "lib")
if _LIB not in sys.path:
    sys.path.insert(0, _LIB)
logging.getLogger("pypdf").addHandler(logging.NullHandler())
logging.getLogger("pypdf").setLevel(logging.CRITICAL)
logging.getLogger("pypdf").propagate = False
warnings.filterwarnings("ignore")

EXT_LEIBLES = {".pdf", ".docx"}
PAGINAS_INICIO = 8          # se leen las primeras 8 paginas + la ultima
MIN_PALABRAS = 25           # menos que esto = no hay texto suficiente para comparar
UMBRAL = 0.80

# ---------------------------------------------------------------- texto

def norm(texto):
    texto = unicodedata.normalize("NFKD", str(texto or ""))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return texto.upper()


MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6,
         "JULIO": 7, "AGOSTO": 8, "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10,
         "NOVIEMBRE": 11, "DICIEMBRE": 12}
_MES_RE = "|".join(sorted(MESES, key=len, reverse=True))
RE_F_DMY = re.compile(r"(?<!\d)(\d{1,2})\s?[-/.]\s?(\d{1,2})\s?[-/.]\s?((?:19|20)\d{2})(?!\d)")
RE_F_YMD = re.compile(r"(?<!\d)((?:19|20)\d{2})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)")
RE_F_TXT = re.compile(r"(?<!\d)(\d{1,2})\s*(?:DE\s+)?(" + _MES_RE + r")\.?\s*(?:DE(?:L)?\s+)?((?:19|20)\d{2})(?!\d)")
RE_MONTO = re.compile(r"(?<![\d.,])(\d{1,3}(?:[.,\s]\d{3})+[.,]\d{2}|\d{2,7}[.,]\d{2})(?![\d])")
RE_CODIGO = re.compile(r"[A-Z0-9]+(?:[-_/.][A-Z0-9]+)+")
RE_NUMERO = re.compile(r"\b(?:N[O0]?\.?|NRO\.?|NUM\.?|NUMERO|N°|Nº)\s*[:.]?\s*([A-Z0-9][A-Z0-9-]*\d[A-Z0-9-]*)")


def fechas(texto):
    t = norm(texto)
    salida = set()

    def poner(a, m, d):
        a, m, d = int(a), int(m), int(d)
        if 1 <= m <= 12 and 1 <= d <= 31:
            salida.add((a, m, d))

    for d, m, a in RE_F_DMY.findall(t):
        poner(a, m, d)
    for a, m, d in RE_F_YMD.findall(t):
        poner(a, m, d)
    for d, mes, a in RE_F_TXT.findall(t):
        poner(a, MESES[mes], d)
    return salida


def montos(texto):
    salida = set()
    for m in RE_MONTO.findall(norm(texto)):
        cifras = re.sub(r"\D", "", m).lstrip("0")
        if len(cifras) >= 4:
            salida.add(cifras)
    return salida


def codigo_encabezado(texto):
    """Numero del documento en el encabezado (primeros 600 caracteres de la 1a pagina)."""
    t = norm(texto.split("\f")[0][:600])
    for m in RE_CODIGO.finditer(t):
        bruto = m.group(0)
        if RE_F_DMY.fullmatch(bruto) or RE_F_YMD.fullmatch(bruto):
            continue
        partes = re.findall(r"[A-Z]+|\d+", bruto)
        if any(p.isdigit() for p in partes) and (any(p.isalpha() for p in partes)
                                                 or sum(p.isdigit() for p in partes) >= 2):
            return "-".join(p.lstrip("0") or "0" if p.isdigit() else p for p in partes), bruto
    m = RE_NUMERO.search(t)
    if m:
        return m.group(1).lstrip("0"), m.group(1)
    return "", ""


def fmt_fecha(f):
    return "%02d/%02d/%d" % (f[2], f[1], f[0])


# ---------------------------------------------------------------- lectura

def extraer_pdf(ruta):
    from pypdf import PdfReader
    lector = PdfReader(ruta, strict=False)
    if lector.is_encrypted:
        try:
            lector.decrypt("")
        except Exception:
            return {"t": "", "p": 0}
    n = len(lector.pages)
    indices = list(range(min(PAGINAS_INICIO, n)))
    if n and n - 1 not in indices:
        indices.append(n - 1)
    trozos = []
    for i in indices:
        try:
            trozos.append(lector.pages[i].extract_text() or "")
        except Exception:
            trozos.append("")
    texto = re.sub(r"[ \t]+", " ", "\f".join(trozos))
    return {"t": texto[:60000], "p": n}


def extraer_docx(ruta):
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(ruta) as z:
        raiz = ET.fromstring(z.read("word/document.xml"))
    parrafos = []
    saltos = 0
    for p in raiz.iter(w + "p"):
        parrafos.append("".join(t.text or "" for t in p.iter(w + "t")))
        saltos += sum(1 for b in p.iter(w + "br") if b.get(w + "type") == "page")
    return {"t": "\n".join(parrafos)[:60000], "p": saltos + 1}


def extraer(ruta):
    ext = os.path.splitext(ruta)[1].lower()
    try:
        if ext == ".pdf":
            return extraer_pdf(ruta)
        if ext == ".docx":
            return extraer_docx(ruta)
    except Exception:
        pass
    return {"t": "", "p": 0}


class Cache:
    """Guarda el texto ya leido para que la proxima busqueda sea rapida."""

    def __init__(self, ruta):
        self.ruta = ruta
        self.cambios = 0
        try:
            with open(ruta, encoding="utf-8") as f:
                self.datos = json.load(f)
        except Exception:
            self.datos = {}

    @staticmethod
    def clave(a):
        return "%s|%d|%d" % (os.path.normcase(a.ruta), a.tam, int(a.mtime))

    def leer(self, a):
        k = self.clave(a)
        d = self.datos.get(k)
        if not isinstance(d, dict):
            d = extraer(a.ruta)
            self.datos[k] = d
            self.cambios += 1
        return d

    def guardar(self):
        if not self.cambios:
            return
        try:
            tmp = self.ruta + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.datos, f, ensure_ascii=False)
            os.replace(tmp, self.ruta)
            self.cambios = 0
        except OSError:
            pass


class Ficha:
    """Lo que dice un archivo, listo para comparar."""

    def __init__(self, archivo, dato):
        self.a = archivo
        self.texto = dato.get("t", "")
        self.paginas = dato.get("p", 0)
        palabras = re.findall(r"[A-Z0-9]+", norm(self.texto))
        self.n_palabras = len(palabras)
        self.tejas = set(hash(" ".join(palabras[i:i + 3])) for i in range(max(len(palabras) - 2, 0)))
        primera = self.texto.split("\f")[0]
        self.codigo, self.codigo_ver = codigo_encabezado(self.texto)
        self.fechas = fechas(primera[:1500])
        self.montos = montos(self.texto)

    @property
    def sirve(self):
        return self.n_palabras >= MIN_PALABRAS


def parecido(x, y):
    if not x.tejas or not y.tejas:
        return 0.0
    return len(x.tejas & y.tejas) / float(len(x.tejas | y.tejas))


def comparar(x, y, umbral=UMBRAL):
    """Devuelve (son_el_mismo, porque)."""
    if abs(x.paginas - y.paginas) > 1:
        return False, "distinta cantidad de paginas"
    if min(x.n_palabras, y.n_palabras) < 0.8 * max(x.n_palabras, y.n_palabras):
        return False, "uno es mas largo (quizas lo cita o lo incluye)"
    p = parecido(x, y)
    if p < umbral:
        return False, "texto %d%% igual" % (p * 100)
    if x.codigo and y.codigo and x.codigo != y.codigo:
        return False, "distinto numero (%s / %s)" % (x.codigo_ver, y.codigo_ver)
    if x.fechas and y.fechas and not (x.fechas & y.fechas):
        return False, "distinta fecha"
    if x.montos and y.montos and not (x.montos & y.montos):
        return False, "distintos montos"
    motivo = ["Mismo texto (%d%% igual)" % round(p * 100)]
    if x.codigo and x.codigo == y.codigo:
        motivo.append("mismo No. %s" % x.codigo_ver)
    comunes = sorted(x.fechas & y.fechas)
    if comunes:
        motivo.append("misma fecha %s" % fmt_fecha(comunes[0]))
    if x.paginas:
        motivo.append("%d pag." % x.paginas if x.paginas == y.paginas else "%d/%d pag." % (x.paginas, y.paginas))
    return True, ", ".join(motivo)


def agrupar(fichas, no_son=(), umbral=UMBRAL, cancelar=None):
    """Grupos de fichas que son el mismo documento. no_son: pares de claves a no juntar.
    Devuelve lista de (lista_de_fichas, porque)."""
    import random
    fichas = [f for f in fichas if f.sirve]
    # candidatos rapidos con MinHash (bandas): solo se comparan los que comparten una banda
    rnd = random.Random(7)
    sem = [rnd.getrandbits(61) for _ in range(40)]
    cubetas = {}
    for k, f in enumerate(fichas):
        lista = list(f.tejas)
        firma = [min((h ^ s) & 0x1FFFFFFFFFFFFFFF for h in lista) for s in sem]
        for b in range(0, 40, 2):
            cubetas.setdefault((b, firma[b], firma[b + 1]), []).append(k)
    pares = set()
    for ks in cubetas.values():
        if 1 < len(ks) < 400:
            for i in range(len(ks)):
                for j in range(i + 1, len(ks)):
                    pares.add((ks[i], ks[j]))
    padre = list(range(len(fichas)))

    def raiz(i):
        while padre[i] != i:
            padre[i] = padre[padre[i]]
            i = padre[i]
        return i

    motivos = {}
    no_son = set(no_son)
    for i, j in pares:
        if cancelar and cancelar():
            break
        x, y = fichas[i], fichas[j]
        if frozenset((x.a.clave_no_son, y.a.clave_no_son)) in no_son:
            continue
        ok, porque = comparar(x, y, umbral)
        if ok:
            ri, rj = raiz(i), raiz(j)
            if ri != rj:
                padre[rj] = ri
            motivos.setdefault(raiz(i), porque)
    grupos = {}
    for k in range(len(fichas)):
        grupos.setdefault(raiz(k), []).append(fichas[k])
    salida = []
    for r, fs in grupos.items():
        if len(fs) > 1:
            # el motivo con el primer par del grupo
            ok, porque = comparar(fs[0], fs[1], 0) if len(fs) > 1 else (True, "")
            salida.append((fs, porque if ok else motivos.get(r, "texto igual")))
    return salida
