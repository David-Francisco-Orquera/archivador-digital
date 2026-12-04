"""Marcar en los PDF de la entrega lo que el INFORME FINAL toma de cada documento.

Pedido de David (2026-12-04): que quien reciba la carpeta de entrega abra un PDF y vea
de una vez qué datos de ese documento se usaron en el informe y en qué numeral.

1. Se lee el informe (.docx): cada párrafo y cada fila de tabla, con su numeral
   ("2.5.", o el último título si el párrafo no tiene número).
2. Para cada documento de la entrega se buscan los párrafos que lo citan, por su
   número (los mismos números que tiene la fila del índice).
3. De esos párrafos se sacan los datos: montos, fechas, números de documentos.
4. En la COPIA del PDF: se pintan en amarillo esos datos donde aparecen (texto del PDF,
   o OCR con la posición de cada palabra si la hoja es solo imagen) y se pone en la
   primera hoja una nota «Citado en el informe» con el texto de esos párrafos.
"""
from __future__ import annotations

import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
          "septiembre", "octubre", "noviembre", "diciembre")
_RE_NUMERAL = re.compile(r"^\s*(\d{1,2}(?:\.\d{1,3}){0,3})\.?\s*(?=\S)")
_RE_MONTO = re.compile(r"(?<![\d.,])\d{1,3}(?:\.\d{3})+,\d{2}(?![\d,])|(?<![\d.,])\d{1,3},\d{2}(?![\d,])")
_RE_FECHA_NUM = re.compile(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b")
_RE_FECHA_TXT = re.compile(r"\b(\d{1,2})\s+de\s+(" + "|".join(_MESES) + r")\s+(?:de|del)\s+(\d{4})\b",
                           re.IGNORECASE)
_RE_CODIGO = re.compile(r"(?<![A-Za-z0-9])[A-Za-z0-9]+(?:-[A-Za-z0-9]+){2,}(?![A-Za-z0-9])")
_RE_NRO = re.compile(r"\b(?:nro|n[°º]|no)\.?\s*(\d{3,})\b", re.IGNORECASE)
COLOR_MARCA = (1.0, 0.92, 0.23)
MAXIMO_NOTA = 1800


def _sinTildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", t or "") if not unicodedata.combining(c))


def clave(t: str) -> str:
    """Para comparar palabras del PDF/OCR con los datos: minúsculas, sin tildes, solo letras y
    números, O = 0 (el OCR los confunde)."""
    return re.sub(r"[^a-z0-9]", "", _sinTildes(t).lower()).replace("o", "0")


# ====================================================================== informe
@dataclass
class Parrafo:
    numeral: str
    texto: str


def _texto(e) -> str:
    partes = []
    for n in e.iter():
        if n.tag == _W + "t":
            partes.append(n.text or "")
        elif n.tag in (_W + "tab", _W + "br"):
            partes.append(" ")
    return " ".join("".join(partes).split())


def _esTitulo(p, texto: str) -> bool:
    estilo = p.find(f"{_W}pPr/{_W}pStyle")
    nombre = (estilo.get(_W + "val") if estilo is not None else "") or ""
    if re.match(r"(?i)(heading|t[ií]tulo|ttulo)", nombre):
        return True
    letras = [c for c in texto if c.isalpha()]
    return 3 <= len(texto) <= 90 and letras and sum(c.isupper() for c in letras) / len(letras) > 0.8


def leerInforme(ruta: str | Path) -> list[Parrafo]:
    """Párrafos y filas de tabla del informe .docx, cada uno con su numeral o título."""
    with zipfile.ZipFile(ruta) as z:
        raiz = ET.fromstring(z.read("word/document.xml"))
    cuerpo = raiz.find(_W + "body")
    salida: list[Parrafo] = []
    titulo = ""
    for el in cuerpo:
        if el.tag == _W + "p":
            t = _texto(el)
            if not t:
                continue
            m = _RE_NUMERAL.match(t)
            if m and "." in m.group(1):
                salida.append(Parrafo(m.group(1), t))
                continue
            if _esTitulo(el, t):
                titulo = t
                continue
            salida.append(Parrafo(titulo, t))
        elif el.tag == _W + "tbl":
            for tr in el.iter(_W + "tr"):
                celdas = [_texto(tc) for tc in tr.findall(_W + "tc")]
                t = " | ".join(c for c in celdas if c)
                if t:
                    salida.append(Parrafo(f"{titulo} (tabla)" if titulo else "tabla", t))
    return salida


# ====================================================================== citas
@dataclass
class Cita:
    parrafos: list[Parrafo] = field(default_factory=list)
    datos: list[str] = field(default_factory=list)   # textos a marcar en el PDF

    @property
    def numerales(self) -> str:
        vistos = []
        for p in self.parrafos:
            if p.numeral and p.numeral not in vistos:
                vistos.append(p.numeral)
        return ", ".join(vistos)

    def resumenCorto(self, maximo: int = 70) -> str:
        """Para la etiqueta de una línea: numerales con número y cuántas secciones más."""
        todos = self.numerales.split(", ") if self.numerales else []
        con = [n for n in todos if re.fullmatch(r"\d+(?:\.\d+)*", n)]
        otros = len(todos) - len(con)
        texto = ", ".join(con)
        if len(texto) > maximo:
            texto = texto[:maximo].rsplit(",", 1)[0] + "…"
        if otros:
            texto += (" y " if texto else "") + (f"{otros} secciones" if otros > 1 else "1 sección")
        return texto


def _claves(documento: str, excluir: list[str]) -> tuple[list[str], list[str]]:
    from salida.extraer_documento import preparar
    b = preparar(documento, None, excluir=excluir)
    return b.codigos, b.numeros


def _citaEn(texto: str, codigos: list[str], numeros: list[str]) -> bool:
    from salida.extraer_documento import claveCodigo
    k = claveCodigo(texto)
    if any(c in k for c in codigos):
        return True
    return any(re.search(rf"_(?:nr0|n0|n)_*0*{n}_", k) for n in numeros)


def datosDe(texto: str, excluir: list[str] = ()) -> list[str]:
    """Montos, fechas y números de documento que trae un párrafo del informe."""
    excl = {clave(x) for x in excluir if x}
    datos: list[str] = []

    def poner(x: str):
        if x and clave(x) not in excl and x not in datos:
            datos.append(x)

    for m in _RE_MONTO.finditer(texto):
        poner(m.group(0))
    for m in _RE_FECHA_NUM.finditer(texto):
        poner(m.group(0))
    for m in _RE_FECHA_TXT.finditer(texto):
        poner(f"{int(m.group(1))} de {m.group(2).lower()} de {m.group(3)}")
    for m in _RE_CODIGO.finditer(texto):
        c = m.group(0)
        if re.search(r"\d", c) and re.search(r"[A-Za-z]", c) and len(c) >= 6:
            poner(c)
    for m in _RE_NRO.finditer(texto):
        poner(m.group(1))
    return datos


def citasDelDocumento(informe: list[Parrafo], documento: str, convenio: str = "") -> Cita:
    codigos, numeros = _claves(documento, [convenio])
    cita = Cita()
    if not (codigos or numeros):
        return cita
    for p in informe:
        if _citaEn(p.texto, codigos, numeros):
            cita.parrafos.append(p)
            for d in datosDe(p.texto, excluir=[convenio]):
                # numeros cortos ("130") solo si son el numero de ESTE documento: si no,
                # se pintarian numeros de hoja, cantidades, etc.
                if d.isdigit() and len(d.lstrip("0")) < 4 and d.lstrip("0") not in numeros:
                    continue
                if d not in cita.datos:
                    cita.datos.append(d)
    return cita


# ====================================================================== marcar el PDF
def _variantes(dato: str) -> list[str]:
    """Formas en que un dato puede estar escrito en el documento (como claves)."""
    v = {clave(dato)}
    m = _RE_FECHA_NUM.fullmatch(dato)
    if m:
        d, mes, a = int(m.group(1)), int(m.group(2)), m.group(3)
        if 1 <= mes <= 12:
            for de in ("de", "del"):
                v.add(clave(f"{d} de {_MESES[mes - 1]} {de} {a}"))
                v.add(clave(f"{d:02d} de {_MESES[mes - 1]} {de} {a}"))
            v.add(clave(f"{a}-{mes:02d}-{d:02d}"))
    m = _RE_FECHA_TXT.fullmatch(dato)
    if m:
        d, mes, a = int(m.group(1)), _MESES.index(m.group(2).lower()) + 1, m.group(3)
        v |= {clave(f"{d:02d}/{mes:02d}/{a}"), clave(f"{d}/{mes}/{a}"),
              clave(f"{d} de {m.group(2)} del {a}"), clave(f"{d:02d} de {m.group(2)} de {a}")}
    if _RE_MONTO.fullmatch(dato):
        sin = dato.replace(".", "").replace(",", ".")
        ent, dec = sin.split(".")
        v.add(clave(f"{int(ent):,}.{dec}"))     # 231,000.00
    if dato.isdigit():
        v.add(clave(dato.lstrip("0") or "0"))
    return [x for x in v if len(x) >= 3]


def _palabrasPagina(pagina, config: dict | None, motor) -> list[tuple]:
    """[(x0, y0, x1, y1, texto)] de la hoja: texto del PDF o, si no tiene, OCR."""
    palabras = [(w[0], w[1], w[2], w[3], w[4]) for w in pagina.get_text("words")]
    if len("".join(w[4] for w in palabras)) >= 30 or motor is None:
        return palabras
    from ocr import preprocesado as pp
    dpi = 200
    try:
        img = pp.rasterizarPagina(pagina, dpi, color=False)
        r = motor.ocrPagina(img, psm=3)
    except Exception:
        return palabras
    f = 72.0 / dpi
    x0, y0 = pagina.rect.x0, pagina.rect.y0
    return [(x0 + w["left"] * f, y0 + w["top"] * f, x0 + (w["left"] + w["width"]) * f,
             y0 + (w["top"] + w["height"]) * f, w["text"]) for w in r.palabras]


def _buscar(palabras: list[tuple], objetivos: set[str], maximo: int = 7) -> list:
    """Rectángulos de las palabras seguidas cuya unión es uno de los objetivos."""
    import pymupdf as fitz
    claves_ = [clave(w[4]) for w in palabras]
    rects = []
    i = 0
    while i < len(palabras):
        hecho = False
        acum = ""
        for j in range(i, min(len(palabras), i + maximo)):
            acum += claves_[j]
            if not acum:
                continue
            if acum in objetivos:
                r = fitz.Rect(palabras[i][:4])
                for k in range(i + 1, j + 1):
                    r |= fitz.Rect(palabras[k][:4])
                rects.append(r)
                i = j + 1
                hecho = True
                break
            if not any(o.startswith(acum) for o in objetivos):
                break
        if not hecho:
            i += 1
    return rects


def marcarPdf(ruta: Path, cita: Cita, config: dict | None = None, motor=None) -> int:
    """Pinta los datos citados y pone la nota en la primera hoja. Devuelve cuántas marcas.
    Trabaja sobre la COPIA de la entrega (se guarda encima)."""
    import pymupdf as fitz
    if not cita.parrafos:
        return 0
    objetivos = set()
    for d in cita.datos:
        objetivos |= set(_variantes(d))
    marcas = 0
    doc = fitz.open(str(ruta))
    try:
        for pagina in doc:
            if not objetivos:
                break
            for r in _buscar(_palabrasPagina(pagina, config, motor), objetivos):
                a = pagina.add_highlight_annot(r)
                a.set_colors(stroke=COLOR_MARCA)
                a.set_info(title="Informe de cierre", content="Dato citado en el informe")
                a.update()
                marcas += 1
        nota = "CITADO EN EL INFORME\n\n" + "\n\n".join(
            (f"{p.numeral}: " if p.numeral and not p.texto.startswith(p.numeral) else "") + p.texto
            for p in cita.parrafos)
        if len(nota) > MAXIMO_NOTA:
            nota = nota[:MAXIMO_NOTA].rsplit(" ", 1)[0] + " …"
        primera = doc[0]
        a = primera.add_text_annot(fitz.Point(primera.rect.x1 - 30, primera.rect.y0 + 12), nota,
                                   icon="Comment")
        a.set_info(title="Informe de cierre")
        a.set_colors(stroke=COLOR_MARCA)
        a.update()
        # etiqueta visible (también al imprimir) en el margen de arriba
        corto = cita.resumenCorto()
        etiqueta = (f"Citado en el informe final: {corto}  (ver nota)" if corto
                    else "Citado en el informe final (ver nota)")
        caja = fitz.Rect(primera.rect.x0 + 14, primera.rect.y0 + 4,
                         primera.rect.x1 - 44, primera.rect.y0 + 17)
        ft = primera.add_freetext_annot(caja, etiqueta, fontsize=7, text_color=(0, 0, 0),
                                        fill_color=COLOR_MARCA)
        ft.set_info(title="Informe de cierre")
        ft.update()
        tmp = ruta.with_name(ruta.stem + ".~tmp.pdf")
        doc.save(str(tmp), garbage=3, deflate=True)
    finally:
        doc.close()
    tmp.replace(ruta)
    return marcas
