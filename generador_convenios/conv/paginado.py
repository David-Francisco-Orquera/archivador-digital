"""Cálculo de las páginas del convenio SIN Word: se arma cada renglón con las medidas reales de las
letras (Times New Roman, Calibri… de la computadora) y se reparte en hojas con las mismas reglas que
usa Word (renglones viudos y huérfanos, mantener con el siguiente, filas de tabla que no se parten,
filas de título que se repiten).

No es Word: puede errar en uno o dos renglones. Por eso el ajuste deja un margen de seguridad y,
cuando Word está, Word tiene la última palabra (ver word.py).
"""
from __future__ import annotations

import os
import re
import struct
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from docx.oxml.ns import qn

FINAL = "Para constancia y conformidad"
AUTO_ESPACIO = 14.0  # "Automático" en espaciado anterior/posterior (estilo HTML)
KERN = os.environ.get("PG_KERN", "0") == "1"  # LibreOffice junta pares de letras; Word no (solo para pruebas)
CONTEXTUAL_AUTO = os.environ.get("PG_CTXAUTO", "1") == "1"
MARCA = os.environ.get("PG_MARCA", "1") == "1"  # el fin de párrafo cuenta en el alto del último renglón (Word)


# ------------------------------------------------------------------ fuentes
ARCHIVOS_WINDOWS = {  # normal, negrita, cursiva, negrita cursiva
    "times new roman": ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
    "calibri": ("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
    "calibri light": ("calibril.ttf", "calibrib.ttf", "calibrili.ttf", "calibriz.ttf"),
    "arial": ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
    "cambria": ("cambria.ttc", "cambriab.ttf", "cambriai.ttf", "cambriaz.ttf"),
    "segoe ui": ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"),
    "tahoma": ("tahoma.ttf", "tahomabd.ttf", "tahoma.ttf", "tahomabd.ttf"),
    "verdana": ("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"),
}
# las de igual medida que hay en Linux (para las pruebas)
ARCHIVOS_LIBRES = {
    "times new roman": ("LiberationSerif-Regular.ttf", "LiberationSerif-Bold.ttf", "LiberationSerif-Italic.ttf",
                        "LiberationSerif-BoldItalic.ttf"),
    "arial": ("LiberationSans-Regular.ttf", "LiberationSans-Bold.ttf", "LiberationSans-Italic.ttf",
              "LiberationSans-BoldItalic.ttf"),
    "calibri": ("Carlito-Regular.ttf", "Carlito-Bold.ttf", "Carlito-Italic.ttf", "Carlito-BoldItalic.ttf"),
    "cambria": ("Caladea-Regular.ttf", "Caladea-Bold.ttf", "Caladea-Italic.ttf", "Caladea-BoldItalic.ttf"),
}
SINONIMOS = {"arial mt": "arial", "times": "times new roman", "calibri light": "calibri light",
             "segoe ui semibold": "segoe ui", "tablanormal": "calibri"}


def _carpetas_fuentes() -> list[Path]:
    r = []
    if os.name == "nt":
        r.append(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts")
        if os.environ.get("LOCALAPPDATA"):
            r.append(Path(os.environ["LOCALAPPDATA"]) / "Microsoft" / "Windows" / "Fonts")
    else:
        r += [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts"]
    return [c for c in r if c.is_dir()]


@lru_cache(maxsize=1)
def _indice_archivos() -> dict[str, Path]:
    indice = {}
    for c in _carpetas_fuentes():
        try:
            for f in (c.rglob("*") if os.name != "nt" else c.iterdir()):
                if f.suffix.lower() in (".ttf", ".ttc", ".otf"):
                    indice.setdefault(f.name.lower(), f)
        except OSError:
            continue
    return indice


@lru_cache(maxsize=64)
def archivo_fuente(familia: str, negrita: bool, cursiva: bool) -> Path | None:
    familia = SINONIMOS.get(familia.lower().strip(), familia.lower().strip())
    k = (1 if negrita else 0) + (2 if cursiva else 0)
    indice = _indice_archivos()
    for tabla in (ARCHIVOS_WINDOWS, ARCHIVOS_LIBRES):
        nombres = tabla.get(familia)
        if nombres:
            for n in (nombres[k], nombres[0]):
                if n.lower() in indice:
                    return indice[n.lower()]
    if familia != "times new roman":
        return archivo_fuente("times new roman", negrita, cursiva)
    return None


def _metricas_ttf(ruta: Path) -> float:
    """Alto de renglón sencillo / tamaño (ascendente + descendente + interlineado de la fuente)."""
    datos = ruta.read_bytes()
    base = 0
    if datos[:4] == b"ttcf":
        base = struct.unpack(">I", datos[12:16])[0]
    n = struct.unpack(">H", datos[base + 4:base + 6])[0]
    tablas = {}
    for i in range(n):
        e = base + 12 + 16 * i
        tablas[datos[e:e + 4]] = struct.unpack(">I", datos[e + 8:e + 12])[0]
    upm = struct.unpack(">H", datos[tablas[b"head"] + 18:tablas[b"head"] + 20])[0]
    h = tablas[b"hhea"]
    asc, desc, gap = struct.unpack(">hhh", datos[h + 4:h + 10])
    alto = asc - desc + max(gap, 0)
    if b"OS/2" in tablas:
        o = tablas[b"OS/2"]
        win_a, win_d = struct.unpack(">HH", datos[o + 74:o + 78])
        alto = max(alto, win_a + win_d)
    return alto / upm


class Fuente:
    def __init__(self, ruta: Path | None):
        self.ruta = ruta
        self.anchos: dict[str, float] = {}
        self.pil = None
        self.alto = 1.15
        if ruta is not None:
            try:
                from PIL import ImageFont
                motor = ImageFont.Layout.RAQM if KERN else ImageFont.Layout.BASIC
                self.pil = ImageFont.truetype(str(ruta), 1000, layout_engine=motor)
                self.alto = _metricas_ttf(ruta)
            except Exception:  # noqa: BLE001
                self.pil = None

    def ancho(self, texto: str, tam: float) -> float:
        """Ancho en puntos."""
        w = self.anchos.get(texto)
        if w is None:
            if self.pil is not None:
                w = self.pil.getlength(texto) / 1000.0
            else:
                w = 0.5 * len(texto)
            self.anchos[texto] = w
        return w * tam


_FUENTES: dict = {}


def fuente(familia: str, negrita: bool, cursiva: bool) -> Fuente:
    k = (familia.lower(), negrita, cursiva)
    if k not in _FUENTES:
        _FUENTES[k] = Fuente(archivo_fuente(familia, negrita, cursiva))
    return _FUENTES[k]


# ------------------------------------------------------------------ estilos
def _si(el, etq) -> bool | None:
    """Propiedad de sí/no (w:b, w:keepNext…): None si no está."""
    e = el.find(qn(etq)) if el is not None else None
    if e is None:
        return None
    return e.get(qn("w:val"), "true") not in ("0", "false", "off", "none")


def _num(e, attr, defecto=None):
    if e is None:
        return defecto
    v = e.get(qn(attr))
    if v is None:
        return defecto
    try:
        return float(v)
    except ValueError:
        return defecto


def props_parrafo(ppr) -> dict:
    r: dict = {}
    if ppr is None:
        return r
    sp = ppr.find(qn("w:spacing"))
    if sp is not None:
        for a, k in (("w:before", "antes"), ("w:after", "despues"), ("w:line", "linea")):
            v = _num(sp, a)
            if v is not None:
                r[k] = v
        if sp.get(qn("w:lineRule")):
            r["regla"] = sp.get(qn("w:lineRule"))
        for a, k in (("w:beforeAutospacing", "antes_auto"), ("w:afterAutospacing", "despues_auto")):
            if sp.get(qn(a)) is not None:
                r[k] = sp.get(qn(a)) in ("1", "true", "on")
    ind = ppr.find(qn("w:ind"))
    if ind is not None:
        for a, k in (("w:left", "izq"), ("w:start", "izq"), ("w:right", "der"), ("w:end", "der"),
                     ("w:firstLine", "primera"), ("w:hanging", "colgante")):
            v = _num(ind, a)
            if v is not None:
                r[k] = v
        if ind.get(qn("w:hanging")) is not None:
            r["primera"] = 0.0
        elif ind.get(qn("w:firstLine")) is not None:
            r["colgante"] = 0.0
    for etq, k in (("w:keepNext", "con_siguiente"), ("w:keepLines", "juntas"), ("w:widowControl", "viudas"),
                   ("w:pageBreakBefore", "salto"), ("w:contextualSpacing", "contextual")):
        v = _si(ppr, etq)
        if v is not None:
            r[k] = v
    tabs = ppr.find(qn("w:tabs"))
    if tabs is not None:
        r["tabs"] = [(t.get(qn("w:val")), _num(t, "w:pos", 0)) for t in tabs.findall(qn("w:tab"))]
    num = ppr.find(qn("w:numPr"))
    if num is not None:
        ilvl, nid = num.find(qn("w:ilvl")), num.find(qn("w:numId"))
        r["num"] = (nid.get(qn("w:val")) if nid is not None else None, int(_num(ilvl, "w:val", 0)))
    return r


def props_letra(rpr, tema: dict) -> dict:
    r: dict = {}
    if rpr is None:
        return r
    f = rpr.find(qn("w:rFonts"))
    if f is not None:
        nombre = f.get(qn("w:ascii")) or f.get(qn("w:hAnsi"))
        if not nombre:
            t = f.get(qn("w:asciiTheme")) or f.get(qn("w:hAnsiTheme"))
            if t:
                nombre = tema.get("mayor" if t.startswith("major") else "menor")
        if nombre:
            r["fuente"] = nombre
    sz = rpr.find(qn("w:sz"))
    if sz is not None and _num(sz, "w:val"):
        r["tam"] = _num(sz, "w:val") / 2
    for etq, k in (("w:b", "negrita"), ("w:i", "cursiva"), ("w:caps", "mayus"), ("w:vanish", "oculto"),
                   ("w:smallCaps", "versalitas")):
        v = _si(rpr, etq)
        if v is not None:
            r[k] = v
    return r


class Estilos:
    def __init__(self, doc):
        self.tema = {"menor": "Calibri", "mayor": "Calibri Light"}
        try:
            for rel in doc.part.rels.values():
                if rel.reltype.endswith("/theme"):
                    xml = rel.target_part.blob.decode("utf-8", "ignore")
                    m = re.search(r'<a:minorFont>\s*<a:latin typeface="([^"]+)"', xml)
                    M = re.search(r'<a:majorFont>\s*<a:latin typeface="([^"]+)"', xml)
                    if m:
                        self.tema["menor"] = m.group(1)
                    if M:
                        self.tema["mayor"] = M.group(1)
        except Exception:  # noqa: BLE001
            pass
        st = doc.styles.element
        dd = st.find(qn("w:docDefaults"))
        self.p_def = props_parrafo(dd.find(qn("w:pPrDefault") + "/" + qn("w:pPr")) if dd is not None else None)
        self.r_def = {"fuente": "Times New Roman", "tam": 10.0}
        self.r_def.update(props_letra(dd.find(qn("w:rPrDefault") + "/" + qn("w:rPr")) if dd is not None else None,
                                      self.tema))
        self.estilos: dict = {}
        self.defecto = {"paragraph": None, "table": None, "character": None}
        for s in st.findall(qn("w:style")):
            sid = s.get(qn("w:styleId"))
            tipo = s.get(qn("w:type"))
            base = s.find(qn("w:basedOn"))
            self.estilos[sid] = {"tipo": tipo, "base": base.get(qn("w:val")) if base is not None else None,
                                 "p": props_parrafo(s.find(qn("w:pPr"))),
                                 "r": props_letra(s.find(qn("w:rPr")), self.tema),
                                 "tbl": s.find(qn("w:tblPr"))}
            if s.get(qn("w:default")) in ("1", "true"):
                self.defecto[tipo] = sid
        self.numeracion = {}
        try:
            nu = doc.part.numbering_part.element
            abstractos = {a.get(qn("w:abstractNumId")): a for a in nu.findall(qn("w:abstractNum"))}
            for n in nu.findall(qn("w:num")):
                a = n.find(qn("w:abstractNumId"))
                abst = abstractos.get(a.get(qn("w:val"))) if a is not None else None
                if abst is None:
                    continue
                niveles = {}
                for lvl in abst.findall(qn("w:lvl")):
                    txt = lvl.find(qn("w:lvlText"))
                    fmt = lvl.find(qn("w:numFmt"))
                    suf = lvl.find(qn("w:suff"))
                    niveles[int(lvl.get(qn("w:ilvl"), "0"))] = {
                        "p": props_parrafo(lvl.find(qn("w:pPr"))),
                        "r": props_letra(lvl.find(qn("w:rPr")), self.tema),
                        "texto": txt.get(qn("w:val"), "") if txt is not None else "",
                        "formato": fmt.get(qn("w:val"), "decimal") if fmt is not None else "decimal",
                        "sufijo": suf.get(qn("w:val"), "tab") if suf is not None else "tab"}
                self.numeracion[n.get(qn("w:numId"))] = niveles
        except Exception:  # noqa: BLE001
            pass
        self._cache: dict = {}

    def cadena(self, sid: str | None, tipo: str) -> list[dict]:
        r, vistos = [], set()
        sid = sid or self.defecto.get(tipo)
        while sid and sid in self.estilos and sid not in vistos:
            vistos.add(sid)
            r.append(self.estilos[sid])
            sid = self.estilos[sid]["base"]
        return list(reversed(r))

    def parrafo(self, sid: str | None, estilo_tabla: str | None) -> tuple[dict, dict]:
        k = (sid, estilo_tabla)
        if k not in self._cache:
            p, r = dict(self.p_def), dict(self.r_def)
            if estilo_tabla:
                for e in self.cadena(estilo_tabla, "table"):
                    p.update(e["p"])
                    r.update(e["r"])
            for e in self.cadena(sid, "paragraph"):
                p.update(e["p"])
                r.update(e["r"])
            self._cache[k] = (p, r)
        p, r = self._cache[k]
        return dict(p), dict(r)

    def letra_estilo(self, sid: str | None) -> dict:
        r = {}
        if sid:
            for e in self.cadena(sid, "character"):
                r.update(e["r"])
        return r


# ------------------------------------------------------------------ renglones
def _alto_letra(r: dict) -> float:
    f = fuente(r.get("fuente", "Times New Roman"), bool(r.get("negrita")), bool(r.get("cursiva")))
    return f.alto * float(r.get("tam", 10.0))


def _alto_renglon(natural: float, p: dict) -> float:
    regla = p.get("regla", "auto")
    linea = p.get("linea", 240.0)
    if regla == "exact":
        return linea / 20.0
    if regla == "atLeast":
        return max(natural, linea / 20.0)
    return natural * linea / 240.0


def _espacio(p: dict, cual: str) -> float:
    if p.get(cual + "_auto"):
        return AUTO_ESPACIO
    return p.get(cual, 0.0) / 20.0


def _etiqueta_numero(niv: dict, ilvl: int) -> str:
    t = niv.get("texto", "")
    t = re.sub(r"%\d", "1" if niv.get("formato") in ("decimal", "decimalZero") else "a", t)
    if niv.get("formato") == "bullet":
        t = "•"
    return t


@dataclass
class Parrafo:
    renglones: list[float]
    antes: float
    despues: float
    con_siguiente: bool = False
    juntas: bool = False
    viudas: bool = False
    salto: bool = False
    final: bool = False
    estilo: str | None = None
    contextual: bool = False
    vacio: bool = False
    el: object = None
    regla: str = "auto"
    linea: float = 240.0
    natural: list = field(default_factory=list)
    fin_seccion: bool = False
    auto_antes: bool = False
    auto_despues: bool = False
    antes0: float = 0.0     # espaciado escrito (antes de quitar el contextual)
    despues0: float = 0.0


@dataclass
class Fila:
    alto: float
    titulo: bool = False
    con_siguiente: bool = False
    tabla: int = 0


@dataclass
class Medida:
    paginas: int = 0                 # páginas hasta el final del documento
    pagina_final: int = 0            # hoja donde termina "Para constancia y conformidad…"
    llenado_final: float = 0.0       # qué parte de esa hoja queda ocupada (0 a 1)
    llenado: list = field(default_factory=list)


class Paginador:
    def __init__(self, doc):
        self.doc = doc
        self.estilos = Estilos(doc)
        sect = doc.element.body.find(qn("w:sectPr"))
        pg = sect.find(qn("w:pgSz")) if sect is not None else None
        mg = sect.find(qn("w:pgMar")) if sect is not None else None
        ancho, alto = _num(pg, "w:w", 11906), _num(pg, "w:h", 16838)
        self.margen_izq = _num(mg, "w:left", 1701) / 20
        self.ancho = (ancho - _num(mg, "w:left", 1701) - _num(mg, "w:right", 1701)) / 20
        arriba, abajo = _num(mg, "w:top", 1417), _num(mg, "w:bottom", 1417)
        self.alto = (alto - abs(arriba) - abs(abajo)) / 20
        tipo = sect.find(qn("w:type")) if sect is not None else None
        self.tipo_seccion = tipo.get(qn("w:val"), "nextPage") if tipo is not None else "nextPage"
        self.tab_defecto = 708 / 20
        try:
            st = doc.settings.element.find(qn("w:defaultTabStop"))
            if st is not None:
                self.tab_defecto = _num(st, "w:val", 708) / 20
        except Exception:  # noqa: BLE001
            pass
        self._renglones: dict = {}

    # --- un párrafo -> renglones
    def _partes(self, p_el, r_par: dict):
        """(texto, props de letra) de cada tramo visible del párrafo, con '\t' y '\n'."""
        e = self.estilos
        dentro_campo = 0
        for r in p_el.iter(qn("w:r")):
            padre = r.getparent()
            if padre.tag in (qn("w:del"), qn("w:moveFrom")):
                continue
            rpr = r.find(qn("w:rPr"))
            props = dict(r_par)
            if rpr is not None:
                rs = rpr.find(qn("w:rStyle"))
                if rs is not None:
                    props.update(e.letra_estilo(rs.get(qn("w:val"))))
                props.update(props_letra(rpr, e.tema))
            if props.get("oculto"):
                continue
            for h in r:
                if h.tag == qn("w:fldChar"):
                    t = h.get(qn("w:fldCharType"))
                    dentro_campo += 1 if t == "begin" else (-1 if t == "end" else 0)
                elif h.tag == qn("w:t"):
                    yield (h.text or ""), props
                elif h.tag == qn("w:tab"):
                    yield "\t", props
                elif h.tag in (qn("w:br"), qn("w:cr")):
                    if h.get(qn("w:type")) == "page":
                        yield "\f", props
                    else:
                        yield "\n", props
                elif h.tag == qn("w:noBreakHyphen"):
                    yield "-", props
                elif h.tag == qn("w:drawing"):
                    ext = h.find(".//" + "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
                    inline = h.find("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline")
                    if ext is not None and inline is not None:
                        yield ("\0img", {**props, "_alto": int(ext.get("cy", "0")) / 12700,
                                         "_ancho": int(ext.get("cx", "0")) / 12700})

    def _tab(self, x: float, izq: float, tabs: list) -> float:
        for val, pos in sorted(tabs or [], key=lambda t: t[1]):
            if val != "clear" and pos / 20 > x + 0.5:
                return pos / 20
        n = int(x / self.tab_defecto) + 1
        siguiente = n * self.tab_defecto
        if izq > x + 0.5:  # la sangría colgante funciona como tabulación
            siguiente = min(siguiente, izq)
        return siguiente

    def renglones(self, p_el, p: dict, r_par: dict, ancho: float, marca: dict | None = None) -> tuple[list[float], bool]:
        """Altos de cada renglón del párrafo y si tiene texto."""
        izq, der = p.get("izq", 0) / 20, p.get("der", 0) / 20
        primera = (p.get("primera", 0) - p.get("colgante", 0)) / 20
        x0_primera, x0 = izq + primera, izq
        fin = ancho - der
        alto_marca = _alto_letra(marca or r_par)
        tramos = list(self._partes(p_el, r_par))
        num = p.get("num")
        if num and num[0] not in (None, "0"):
            niv = self.estilos.numeracion.get(num[0], {}).get(num[1])
            if niv is not None:
                rn = dict(marca or r_par)
                rn.update(niv["r"])
                etiqueta = _etiqueta_numero(niv, num[1])
                tramos.insert(0, (etiqueta, rn))
                if niv.get("sufijo", "tab") == "tab":
                    tramos.insert(1, ("\t", rn))
                elif niv.get("sufijo") == "space":
                    tramos.insert(1, (" ", rn))
        tiene_texto = any(t.strip() and t not in ("\t", "\n", "\f") for t, _ in tramos)
        # piezas: ("w", ancho, alto) palabra (lo que no se puede cortar), ("s", …) espacio, tab, br
        piezas = []
        grupo = [0.0, 0.0, False]  # ancho, alto, ¿hay algo?

        def soltar():
            if grupo[2]:
                piezas.append(("w", grupo[0], grupo[1]))
            grupo[0], grupo[1], grupo[2] = 0.0, 0.0, False

        for t, pr in tramos:
            if t == "\0img":
                grupo[0] += pr["_ancho"]
                grupo[1] = max(grupo[1], pr["_alto"])
                grupo[2] = True
                continue
            alto = _alto_letra(pr)
            if t in ("\t", "\n", "\f"):
                soltar()
                piezas.append(({"\t": "tab", "\n": "br", "\f": "br"}[t], 0.0, alto))
                continue
            if pr.get("mayus") or pr.get("versalitas"):
                t = t.upper()
            f = fuente(pr.get("fuente", "Times New Roman"), bool(pr.get("negrita")), bool(pr.get("cursiva")))
            tam = float(pr.get("tam", 10.0)) * (0.8 if pr.get("versalitas") and not pr.get("mayus") else 1.0)
            for trozo in re.findall(r" +|[^ ]+", t):
                if trozo.startswith(" "):
                    soltar()
                    piezas.append(("s", f.ancho(" ", tam) * len(trozo), alto))
                    continue
                for pa in re.findall(r"[^-]*-|[^-]+", trozo):  # se puede cortar después del guion
                    grupo[0] += f.ancho(pa, tam)
                    grupo[1] = max(grupo[1], alto)
                    grupo[2] = True
                    if pa.endswith("-"):
                        soltar()
        soltar()
        altos, x, pend, alto_r, vacio_r = [], x0_primera, 0.0, 0.0, True

        def cerrar(con_marca=False):
            nonlocal x, pend, alto_r, vacio_r
            altos.append(max(alto_r, alto_marca if ((con_marca and MARCA) or vacio_r) else 0.0) or alto_marca)
            x, pend, alto_r, vacio_r = x0, 0.0, 0.0, True

        for tipo, w, h in piezas:
            if tipo == "br":
                alto_r = max(alto_r, h)
                cerrar()
                continue
            if tipo == "tab":
                x = self._tab(x + pend, izq, p.get("tabs"))
                pend = 0.0
                alto_r = max(alto_r, h)
                vacio_r = False
                continue
            if tipo == "s":
                pend += w
                alto_r = max(alto_r, h) if not vacio_r else alto_r
                continue
            if not vacio_r and x + pend + w > fin + 0.01:
                cerrar()
            x += pend + w
            pend = 0.0
            while x > fin + 0.01 and vacio_r and w > fin - x0:  # palabra más larga que el renglón
                alto_r = max(alto_r, h)
                sobra = x - fin
                cerrar()
                x = x0 + sobra
            alto_r = max(alto_r, h)
            vacio_r = False
        cerrar(con_marca=True)
        return altos, tiene_texto

    def parrafo(self, p_el, ancho: float, estilo_tabla: str | None = None) -> Parrafo:
        ppr = p_el.find(qn("w:pPr"))
        ps = ppr.find(qn("w:pStyle")) if ppr is not None else None
        sid = ps.get(qn("w:val")) if ps is not None else None
        p, r = self.estilos.parrafo(sid, estilo_tabla)
        directo = props_parrafo(ppr)
        num = directo.get("num") or p.get("num")
        if num and num[0] not in (None, "0"):
            niv = self.estilos.numeracion.get(num[0], {}).get(num[1])
            if niv is not None:
                p.update(niv["p"])
        p.update(directo)
        marca = dict(r)
        if ppr is not None and ppr.find(qn("w:rPr")) is not None:
            marca.update(props_letra(ppr.find(qn("w:rPr")), self.estilos.tema))
        nat, tiene_texto = self.renglones(p_el, p, r, ancho, marca)
        altos = [_alto_renglon(h, p) for h in nat]
        antes, despues = _espacio(p, "antes"), _espacio(p, "despues")
        return Parrafo(renglones=altos, antes=antes, despues=despues, antes0=antes, despues0=despues,
                       con_siguiente=bool(p.get("con_siguiente")), juntas=bool(p.get("juntas")),
                       viudas=bool(p.get("viudas")), salto=bool(p.get("salto")),
                       final=texto_de(p_el).strip().startswith(FINAL), estilo=sid or self.estilos.defecto["paragraph"],
                       contextual=bool(p.get("contextual")), vacio=not tiene_texto, el=p_el,
                       regla=p.get("regla", "auto"), linea=float(p.get("linea", 240.0)),
                       natural=nat, auto_antes=bool(p.get("antes_auto")), auto_despues=bool(p.get("despues_auto")),
                       fin_seccion=ppr is not None and ppr.find(qn("w:sectPr")) is not None)

    # --- tablas
    def tabla(self, tbl, n_tabla: int) -> list[Fila]:
        tblpr = tbl.find(qn("w:tblPr"))
        ts = tblpr.find(qn("w:tblStyle")) if tblpr is not None else None
        estilo = ts.get(qn("w:val")) if ts is not None else self.estilos.defecto.get("table")
        margen = {"izq": 108 / 20, "der": 108 / 20, "arriba": 0.0, "abajo": 0.0}
        borde = 0.0
        fuentes_tblpr = [e["tbl"] for e in self.estilos.cadena(estilo, "table") if e["tbl"] is not None]
        if tblpr is not None:
            fuentes_tblpr.append(tblpr)
        for tp in fuentes_tblpr:
            cm = tp.find(qn("w:tblCellMar"))
            if cm is not None:
                for etq, k in (("w:left", "izq"), ("w:start", "izq"), ("w:right", "der"), ("w:end", "der"),
                               ("w:top", "arriba"), ("w:bottom", "abajo")):
                    e = cm.find(qn(etq))
                    if e is not None and _num(e, "w:w") is not None:
                        margen[k] = _num(e, "w:w") / 20
            bs = tp.find(qn("w:tblBorders"))
            if bs is not None:
                for e in bs:
                    if e.get(qn("w:val")) not in (None, "nil", "none"):
                        borde = max(borde, (_num(e, "w:sz", 4) or 4) / 8)
                    elif e.tag in (qn("w:insideH"), qn("w:top")):
                        pass
        grid = [(_num(g, "w:w", 0) or 0) / 20 for g in tbl.findall(qn("w:tblGrid") + "/" + qn("w:gridCol"))]
        filas = []
        for tr in tbl.findall(qn("w:tr")):
            trpr = tr.find(qn("w:trPr"))
            titulo = bool(_si(trpr, "w:tblHeader"))
            alto_min, exacto = 0.0, False
            th = trpr.find(qn("w:trHeight")) if trpr is not None else None
            if th is not None:
                alto_min = (_num(th, "w:val", 0) or 0) / 20
                exacto = th.get(qn("w:hRule")) == "exact"
            col, alto, todos_siguiente, hay = 0, 0.0, True, False
            for tc in tr.findall(qn("w:tc")):
                tcpr = tc.find(qn("w:tcPr"))
                span = int(_num(tcpr.find(qn("w:gridSpan")) if tcpr is not None else None, "w:val", 1) or 1)
                w = sum(grid[col:col + span]) if grid else self.ancho
                tcw = tcpr.find(qn("w:tcW")) if tcpr is not None else None
                if not grid and tcw is not None and tcw.get(qn("w:type")) == "dxa":
                    w = (_num(tcw, "w:w", 0) or 0) / 20
                col += span
                vm = tcpr.find(qn("w:vMerge")) if tcpr is not None else None
                if vm is not None and vm.get(qn("w:val")) in (None, "continue"):
                    continue
                m = dict(margen)
                tm = tcpr.find(qn("w:tcMar")) if tcpr is not None else None
                if tm is not None:
                    for etq, k in (("w:left", "izq"), ("w:start", "izq"), ("w:right", "der"), ("w:end", "der"),
                                   ("w:top", "arriba"), ("w:bottom", "abajo")):
                        e = tm.find(qn(etq))
                        if e is not None and _num(e, "w:w") is not None:
                            m[k] = _num(e, "w:w") / 20
                interior = max(10.0, w - m["izq"] - m["der"])
                h = m["arriba"] + m["abajo"]
                anterior = None
                for hijo in tc:
                    if hijo.tag == qn("w:p"):
                        pa = self.parrafo(hijo, interior, estilo)
                        antes = pa.antes
                        if anterior is not None and pa.contextual and anterior.estilo == pa.estilo:
                            antes = 0
                        if anterior is not None and anterior.contextual and anterior.estilo == pa.estilo:
                            h -= anterior.despues
                        h += antes + sum(pa.renglones) + pa.despues
                        todos_siguiente = todos_siguiente and pa.con_siguiente
                        hay = True
                        anterior = pa
                    elif hijo.tag == qn("w:tbl"):
                        h += sum(f.alto for f in self.tabla(hijo, n_tabla))
                alto = max(alto, h)
            alto = alto_min if exacto else max(alto + borde, alto_min)
            filas.append(Fila(alto=alto, titulo=titulo, con_siguiente=hay and todos_siguiente, tabla=n_tabla))
        return filas

    # --- documento -> piezas
    def piezas(self) -> list:
        body = self.doc.element.body
        r, n_tabla = [], 0

        def recorrer(padre):
            nonlocal n_tabla
            for el in padre:
                if el.tag == qn("w:p"):
                    r.append(self.parrafo(el, self.ancho))
                elif el.tag == qn("w:tbl"):
                    n_tabla += 1
                    r.extend(self.tabla(el, n_tabla))
                elif el.tag == qn("w:sdt"):
                    c = el.find(qn("w:sdtContent"))
                    if c is not None:
                        recorrer(c)
        recorrer(body)
        # espaciado contextual: entre párrafos del mismo estilo no se suma
        for a, b in zip(r, r[1:]):
            if isinstance(a, Parrafo) and isinstance(b, Parrafo) and a.estilo == b.estilo:
                if a.contextual and (CONTEXTUAL_AUTO or not a.auto_despues):
                    a.despues = 0.0
                if b.contextual and (CONTEXTUAL_AUTO or not b.auto_antes):
                    b.antes = 0.0
        return r

    # --- reparto en hojas
    def medir(self) -> Medida:
        piezas = self.piezas()
        H = self.alto
        med = Medida()
        pagina, y, arriba, natural = 1, 0.0, True, True
        llenado = {}
        titulos: dict[int, float] = {}
        tabla_actual = None

        def nueva(motivo_natural=True):
            nonlocal pagina, y, arriba, natural
            llenado[pagina] = max(llenado.get(pagina, 0.0), min(y, H) / H)
            pagina += 1
            y, arriba, natural = 0.0, True, motivo_natural

        def alto_cadena(i: int) -> float | None:
            """Alto de i, i+1… mientras pidan 'mantener con el siguiente', más el comienzo del siguiente."""
            total, j = 0.0, i
            while j < len(piezas):
                pz = piezas[j]
                if isinstance(pz, Parrafo):
                    if j > i and pz.salto:
                        return total
                    total += pz.antes + (sum(pz.renglones) if (pz.con_siguiente or j == i) else
                                         sum(pz.renglones[:2 if pz.viudas and len(pz.renglones) > 2 else
                                                          len(pz.renglones)]))
                    if not pz.con_siguiente:
                        return total
                    total += pz.despues
                else:
                    total += pz.alto
                    if not pz.con_siguiente:
                        return total
                j += 1
                if total > H:
                    return None
            return total

        i = 0
        anterior_siguiente = False
        self.posiciones = []
        while i < len(piezas):
            pz = piezas[i]
            if y >= H - 0.01 and not arriba:
                nueva()
            self.posiciones.append((pz, pagina, y))
            if isinstance(pz, Fila):
                if tabla_actual != pz.tabla:
                    tabla_actual = pz.tabla
                    titulos[pz.tabla] = 0.0
                if pz.titulo:
                    titulos[pz.tabla] += pz.alto
                if pz.con_siguiente and not anterior_siguiente:
                    c = alto_cadena(i)
                    if c is not None and y + c > H + 0.01 and not arriba and c <= H:
                        nueva()
                        if not pz.titulo:
                            y += titulos.get(pz.tabla, 0.0)
                if y + pz.alto > H + 0.01 and not arriba:
                    nueva()
                    if not pz.titulo:
                        y += titulos.get(pz.tabla, 0.0)
                y += pz.alto
                arriba = False
                anterior_siguiente = pz.con_siguiente
                i += 1
                continue
            tabla_actual = None
            if pz.salto and not (arriba and not natural) and not (pagina == 1 and arriba):
                nueva(False)
            if pz.con_siguiente and not anterior_siguiente:
                c = alto_cadena(i)
                antes = 0.0 if (arriba and natural) else 0.0
                if c is not None and y + c - antes > H + 0.01 and not arriba and c <= H:
                    nueva()
            antes = 0.0 if (arriba and natural and pagina > 1) else pz.antes
            renglones = list(pz.renglones)
            while True:
                libre = H - y - antes
                total = sum(renglones)
                if total <= libre + 0.01:
                    y += antes + total
                    fin_y = y
                    y += pz.despues
                    arriba = False
                    break
                n, acum = 0, 0.0
                for h in renglones:
                    if acum + h > libre + 0.01:
                        break
                    acum += h
                    n += 1
                if pz.juntas and total <= H and not arriba:
                    nueva()
                    antes = 0.0
                    continue
                if pz.viudas and len(renglones) > 1:
                    if len(renglones) - n == 1:
                        n -= 1
                    if n < 2:
                        n = 0
                if n == 0:
                    if arriba:
                        n = max(1, n)
                    else:
                        nueva()
                        antes = 0.0
                        continue
                y += antes + sum(renglones[:n])
                renglones = renglones[n:]
                nueva()
                antes = 0.0
            if pz.final:
                med.pagina_final = pagina
                med.llenado_final = min(1.0, fin_y / H)
            anterior_siguiente = pz.con_siguiente
            i += 1
            if pz.fin_seccion and i < len(piezas):  # salto de sección: la siguiente empieza en hoja nueva
                nueva(False)
                if self.tipo_seccion == "oddPage" and pagina % 2 == 0:
                    nueva(False)  # Word deja una hoja en blanco
                elif self.tipo_seccion == "evenPage" and pagina % 2 == 1:
                    nueva(False)

        llenado[pagina] = max(llenado.get(pagina, 0.0), min(y, H) / H)
        med.paginas = pagina
        med.llenado = [round(llenado.get(k, 0.0), 3) for k in range(1, pagina + 1)]
        return med


def texto_de(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def medir(doc) -> Medida:
    return Paginador(doc).medir()
