"""Índice de documentos de respaldo a partir del INFORME FINAL (.docx).

Pedido de David (2026-12-04): que el Archivador, con el informe técnico económico de
liquidación y cierre ya terminado, arme el «ÍNDICE DE DOCUMENTOS DE RESPALDO» (mismo
formato que el de 33-PSM-2020) para luego procesarlo en la pantalla «Carpeta de entrega».

Pasos:
1. Se lee el informe con su numeración real de Word (títulos 1, 2, 3…, párrafos «2.5.»,
   literales «11.c», tablas bajo «7.1»…). La sección 1 se llama «Datos generales».
2. Se buscan los documentos que cita: por número (Memorando PCIS-2020-01161-M, Oficio
   Nro. 062-2021, comprobante CE-2020-1401, Contrato 001-MCO-GADAM-2021, factura
   001-002-000000008…) y por nombre (Informe de Segundo Desembolso, Formato de Inversión,
   Convenio Modificatorio 2, visitas técnicas, inspección en territorio…). Cada uno con su
   fecha, monto y los numerales del informe donde aparece.
3. (opcional) Se ubica cada documento en las carpetas del convenio: archivo y hojas
   exactas, leyendo los PDF por dentro (texto u OCR con la misma caché de la Carpeta de
   entrega). El ORIGEN sale de la carpeta donde está (Financiero, carpeta física, campo).
4. Se agrupa por etapas (A. Origen y priorización, B. Suscripción y modificatorios,
   C. Transferencias, D. Contratación y ejecución, E. Cierre) y se escribe el índice
   .docx con el encabezado del propio informe, más un Excel de revisión.

Lo que el programa no pudo confirmar va en amarillo para revisarlo a mano.
Las palabras clave están en config/reglas/indice_informe.json.
"""
from __future__ import annotations

import datetime as _dt
import json
import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
          "septiembre", "octubre", "noviembre", "diciembre")
_MES_RE = "|".join(_MESES) + "|setiembre"
DATOS_GENERALES = "Datos generales"
SUFIJO = "_INDICE_DOCUMENTOS_RESPALDO"

# --------------------------------------------------------------------------- fechas
_F_NUM = r"(\d{1,2})/(\d{1,2})/(\d{4})"
_F_TXT = r"(\d{1,2})\s+de\s+(" + _MES_RE + r")\s+(?:de|del)\s+(\d{4})"
_RE_FECHA = re.compile(rf"{_F_NUM}|{_F_TXT}", re.IGNORECASE)
# "19 y 20 de agosto de 2020", "08 y 15/10/2026"
_RE_FECHA_DOBLE = re.compile(r"(\d{1,2})\s+y\s+(?:" + _F_TXT[:-0] + r"|(\d{1,2})/(\d{1,2})/(\d{4}))",
                             re.IGNORECASE)
_RE_MONTO = re.compile(r"USD\s*(\d{1,3}(?:\.\d{3})*,\d{2})")


def _sinTildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", t or "") if not unicodedata.combining(c))


def _fechaDeMatch(m: re.Match) -> _dt.date | None:
    try:
        if m.group(1):
            return _dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        mes = m.group(5).lower().replace("setiembre", "septiembre")
        return _dt.date(int(m.group(6)), _MESES.index(mes) + 1, int(m.group(4)))
    except (ValueError, TypeError):
        return None


def fechaTexto(f: _dt.date | None) -> str:
    return f.strftime("%d/%m/%Y") if f else ""


def fechasDe(texto: str) -> list[_dt.date]:
    salida = []
    for m in _RE_FECHA.finditer(texto or ""):
        f = _fechaDeMatch(m)
        if f and f not in salida:
            salida.append(f)
    # "08 y 15/10/2026" / "19 y 20 de agosto de 2020": tambien el primer dia
    for m in re.finditer(r"\b(\d{1,2})\s+y\s+(\d{1,2})(?:/(\d{1,2})/(\d{4})|\s+de\s+(" + _MES_RE
                         + r")\s+(?:de|del)\s+(\d{4}))", texto or "", re.IGNORECASE):
        try:
            if m.group(3):
                f = _dt.date(int(m.group(4)), int(m.group(3)), int(m.group(1)))
            else:
                mes = m.group(5).lower().replace("setiembre", "septiembre")
                f = _dt.date(int(m.group(6)), _MESES.index(mes) + 1, int(m.group(1)))
        except ValueError:
            continue
        if f not in salida:
            salida.append(f)
    return salida


# ====================================================================== reglas
def cargarReglas() -> dict:
    from utilidades.comunes import resolver_ruta
    ruta = resolver_ruta("config/reglas") / "indice_informe.json"
    try:
        with open(ruta, "r", encoding="utf-8-sig") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return {}


# ====================================================================== 1. leer el informe
@dataclass
class Parrafo:
    numeral: str          # "2.5", "11.c", "Datos generales", "7.1"…
    texto: str
    seccion: int          # numero del titulo de primer nivel (0 = antes del primero)
    titulo: str           # texto del titulo de esa seccion
    es_tabla: bool = False


def _textoEl(e) -> str:
    partes = []
    for n in e.iter():
        if n.tag == _W + "t":
            partes.append(n.text or "")
        elif n.tag in (_W + "tab", _W + "br"):
            partes.append(" ")
    return " ".join("".join(partes).split())


def _numeracion(z: zipfile.ZipFile) -> tuple[dict, dict]:
    """(numId -> abstractNumId, abstractNumId -> {ilvl: numFmt}) y estilos con numPr."""
    formatos: dict[str, dict[str, str]] = {}
    num_abs: dict[str, str] = {}
    try:
        raiz = ET.fromstring(z.read("word/numbering.xml"))
    except KeyError:
        return {}, {}
    for a in raiz.findall(_W + "abstractNum"):
        niveles = {}
        for lvl in a.findall(_W + "lvl"):
            f = lvl.find(_W + "numFmt")
            niveles[lvl.get(_W + "ilvl")] = f.get(_W + "val") if f is not None else ""
        formatos[a.get(_W + "abstractNumId")] = niveles
    for n in raiz.findall(_W + "num"):
        a = n.find(_W + "abstractNumId")
        if a is not None:
            num_abs[n.get(_W + "numId")] = a.get(_W + "val")
    return num_abs, formatos


def _estilosNumerados(z: zipfile.ZipFile) -> dict[str, tuple[str, str]]:
    try:
        raiz = ET.fromstring(z.read("word/styles.xml"))
    except KeyError:
        return {}
    salida = {}
    for s in raiz.findall(_W + "style"):
        np_ = s.find(f"{_W}pPr/{_W}numPr")
        if np_ is not None:
            nid = np_.find(_W + "numId")
            il = np_.find(_W + "ilvl")
            if nid is not None:
                salida[s.get(_W + "styleId")] = (nid.get(_W + "val"), il.get(_W + "val") if il is not None else "0")
    return salida


def _esTitulo1(estilo: str, texto: str) -> bool:
    return bool(re.match(r"(?i)(heading|t[ií]tulo|ttulo)\s*[12]$", estilo or "")) or (
        bool(re.match(r"(?i)(heading|t[ií]tulo|ttulo)", estilo or "")) and texto.isupper())


_RE_NUM_TEXTO = re.compile(r"^\s*(\d{1,2}(?:\.\d{1,3}){1,3})\.?(?=\s|[A-ZÁÉÍÓÚ])")


def leerInforme(ruta: str | Path) -> tuple[list[Parrafo], dict]:
    """Párrafos y filas de tabla del informe, cada uno con su numeral real.
    Devuelve también datos sueltos: convenio, beneficiario, fechas clave, elaborado por."""
    with zipfile.ZipFile(ruta) as z:
        cuerpo = ET.fromstring(z.read("word/document.xml")).find(_W + "body")
        num_abs, formatos = _numeracion(z)
        est_num = _estilosNumerados(z)

    def numPr(p):
        np_ = p.find(f"{_W}pPr/{_W}numPr")
        estilo = p.find(f"{_W}pPr/{_W}pStyle")
        est = estilo.get(_W + "val") if estilo is not None else ""
        if np_ is not None:
            nid = np_.find(_W + "numId")
            il = np_.find(_W + "ilvl")
            if nid is not None:
                return nid.get(_W + "val"), (il.get(_W + "val") if il is not None else "0"), est
        if est in est_num:
            return (*est_num[est], est)
        return None, None, est

    def fmt(nid, il):
        return formatos.get(num_abs.get(nid or "", ""), {}).get(il or "0", "")

    # informes sin numeración automática de Word: cada título en mayúsculas (o «3. TÍTULO»)
    # después de los del encabezado cuenta como sección
    def _tituloNumerado(p) -> bool:
        nid, il, est = numPr(p)
        return bool(re.match(r"(?i)(heading|t[ií]tulo|ttulo)", est or "")) and nid not in (None, "0") \
            and fmt(nid, il) == "decimal"
    sin_numeracion = not any(_tituloNumerado(p) for p in cuerpo.iter(_W + "p"))

    salida: list[Parrafo] = []
    datos: dict = {"titulo": [], "elaborado": []}
    seccion = 0
    titulo = ""
    base = ""          # numeral vigente ("2", "4.1", "3.1"…)
    abre_lista = ""    # numeral del ultimo parrafo que termina en ":" (para literales)
    letras: dict[str, int] = {}
    firma = False
    for el in cuerpo:
        if el.tag == _W + "p":
            t = _textoEl(el)
            if not t:
                continue
            nid, il, estilo = numPr(el)
            f = fmt(nid, il) if nid and nid != "0" else ""
            es_tit = bool(re.match(r"(?i)(heading|t[ií]tulo|ttulo)", estilo or ""))
            m_sec = re.match(r"^\s*(\d{1,2})\.?\s+(?=[A-ZÁÉÍÓÚ])", t)
            nuevo = es_tit and f == "decimal" and (il or "0") == "0"
            if sin_numeracion and es_tit and not _RE_NUM_TEXTO.match(t) and t.upper() == t and (
                    m_sec or seccion or "DATOS GENERALES" in _sinTildes(t).upper()):
                nuevo = True
                if m_sec:
                    seccion = int(m_sec.group(1)) - 1
                    t = t[m_sec.end():]
            if nuevo:
                seccion += 1
                titulo = t.rstrip(": ")
                base = str(seccion)
                abre_lista, letras = "", {}
                if seccion == 1 and "DATOS GENERALES" in _sinTildes(t).upper():
                    base = DATOS_GENERALES
                continue
            if es_tit and seccion == 0:
                datos["titulo"].append(t)
                continue
            if re.match(r"(?i)particular que comunico|atentamente", t):
                firma = True
            if firma:
                if re.match(r"(?i)elaborado por", t) or datos["elaborado"]:
                    datos["elaborado"].append(t)
                continue
            m = _RE_NUM_TEXTO.match(t)
            if m:
                n = m.group(1)
                if seccion and n.split(".")[0] == str(seccion):
                    if es_tit:
                        base = n
                        abre_lista, letras = "", {}
                        continue
                    numeral = n
                else:      # "4.1." dentro de PLAZO (es la clausula, no el informe)
                    numeral = base
                abre_lista = numeral if t.rstrip().endswith(":") else abre_lista
                salida.append(Parrafo(numeral, t, seccion, titulo))
                continue
            if es_tit:     # subtitulo sin numero: sigue la seccion
                continue
            if f in ("lowerLetter", "upperLetter"):
                clave = f"{nid}|{abre_lista or base}"
                letras[clave] = letras.get(clave, 0) + 1
                letra = "abcdefghijklmnopqrstuvwxyz"[(letras[clave] - 1) % 26]
                numeral = f"{abre_lista or base}.{letra}" if base != DATOS_GENERALES else base
                salida.append(Parrafo(numeral, t, seccion, titulo))
                continue
            if t.rstrip().endswith(":") and len(t) < 160:
                abre_lista = base
            salida.append(Parrafo(base, t, seccion, titulo))
        elif el.tag == _W + "tbl":
            filas = [[_textoEl(tc) for tc in tr.findall(_W + "tc")] for tr in el.iter(_W + "tr")]
            if not filas:
                continue
            cab = filas[0]
            for i, celdas in enumerate(filas):
                if base == DATOS_GENERALES and len(celdas) >= 2:
                    datos.setdefault("generales", {})[celdas[0].rstrip(": ")] = celdas[1]
                if i == 0 and len(filas) > 1 and base != DATOS_GENERALES:
                    continue
                if len(celdas) == 2 and (base == DATOS_GENERALES or cab[0].endswith(":")):
                    t = f"{celdas[0]} {celdas[1]}".strip()
                elif len(celdas) >= 2 and len(cab) == len(celdas) and i > 0:
                    t = " | ".join(f"{c}: {v}" for c, v in zip(cab, celdas) if v and v != c)
                else:
                    t = " | ".join(c for c in celdas if c)
                if t:
                    salida.append(Parrafo(base or "tabla", t, seccion, titulo, es_tabla=True))
    gen = datos.get("generales", {})
    datos["convenio"] = _convenioDe(" ".join(datos["titulo"]) + " " + gen.get("Nro. de Convenio", ""))
    datos["beneficiario"] = re.split(r"\s*\(", _valor(gen, "beneficiario"))[0].strip()
    datos["suscripcion"] = (fechasDe(_valor(gen, "fecha de suscripci")) or [None])[0]
    fin = fechasDe(_valor(gen, "fin del plazo vigente")) or fechasDe(_valor(gen, "fin del plazo"))
    datos["fin_plazo"] = fin[0] if fin else None
    return salida, datos


def _valor(gen: dict, clave: str) -> str:
    for k, v in gen.items():
        if _sinTildes(k).lower().startswith(_sinTildes(clave).lower()):
            return v
    return ""


_RE_CONVENIO = re.compile(r"\b(\d{1,4}-[A-Z]{2,6}(?:-[A-Z]{2,6}){0,2}-\d{4})\b")


def _convenioDe(texto: str) -> str:
    m = _RE_CONVENIO.search(texto.upper())
    return m.group(1) if m else ""


# ====================================================================== 2. documentos citados
@dataclass
class Mencion:
    numeral: str
    texto: str            # parrafo completo
    inicio: int
    fin: int

    @property
    def frase(self) -> str:
        """La frase del párrafo donde está la mención."""
        if not self.texto or (self.inicio == 0 and self.fin == 0):
            return self.texto
        ini = _inicioFrase(self.texto, self.inicio)
        fin = next((f for f in _finesFrase(self.texto) if f >= self.fin), len(self.texto))
        return self.texto[ini:fin + 1].strip()


@dataclass
class DocCitado:
    tipo: str             # "Memorando", "Oficio"… (forma canonica)
    codigo: str           # como lo escribe el informe ("PCIS-2020-01161-M"); "" si no tiene
    nombre: str           # para los documentos sin numero ("Informe de Segundo Desembolso")
    clave: str
    fechas: list[_dt.date] = field(default_factory=list)
    montos: list[str] = field(default_factory=list)
    menciones: list[Mencion] = field(default_factory=list)
    origen_sugerido: str = ""   # "propio", "gad" (entregado en visita) o ""
    archivo_sugerido: str = ""  # para los propios: "Memoria fotográfica del informe (numeral 10)"
    asunto: str = ""
    seccion: str = ""
    # lo que se llena al ubicarlo
    ubicaciones: list[dict] = field(default_factory=list)  # {archivo, ruta, paginas, seguro, nota}
    otras_copias: list[dict] = field(default_factory=list)  # otras copias halladas (solo revisión)
    origen: str = ""
    revisar: list[str] = field(default_factory=list)
    fecha_del_documento: bool = False
    # cita indirecta: el informe lo conoce porque OTRO documento lo cita («citada en el informe
    # del administrador»). No hay que conseguirlo: se enlaza al que lo cita (David 2026-12-14)
    cita_en: str = ""
    fuente: "DocCitado | None" = None
    # norma que el informe invoca («al amparo de la Resolución Administrativa 274-…»): no es
    # documento del expediente, no se busca ni va en la tabla (David: «yo no soy para estar
    # buscando las leyes»). Una marca por mención: es norma solo si TODAS lo son.
    amparos: list[bool] = field(default_factory=list)
    # «no consta una tercera adenda», «…ni el acta de recepción definitiva»: lo que NO existe
    negadas: list[bool] = field(default_factory=list)
    nombre_elegido: str = ""    # el nombre con la clase que David eligió en la revisión
    # lo que usted cambió a mano en el Word del índice anterior (documento, fecha, archivo,
    # origen): se conserva al volver a crear el índice (David 2026-12-30)
    usuario: dict = field(default_factory=dict)

    @property
    def normativa(self) -> bool:
        # basta una mención que la trate como norma («con base en la Resolución 020…»), salvo
        # tipos que nunca son norma
        return (self.tipo in ("Resolución", "Resolución administrativa") and any(self.amparos)) or (
            bool(self.amparos) and all(self.amparos) and self.tipo not in _NUNCA_NORMA)

    @property
    def fecha(self) -> _dt.date | None:
        return self.fechas[0] if self.fechas else None

    @property
    def numerales(self) -> list[str]:
        vistos: list[str] = []
        for m in self.menciones:
            if m.numeral and m.numeral not in vistos:
                vistos.append(m.numeral)
        return sorted(vistos, key=_ordenNumeral)

    def descripcion(self) -> str:
        if self.nombre_elegido:
            return self.nombre_elegido
        if self.nombre:
            base = self.nombre
        elif re.fullmatch(r"[\d\s/-]+", self.codigo) or self.tipo in _CON_NRO:
            base = f"{self.tipo} Nro. {self.codigo}"
        else:
            base = f"{self.tipo} {self.codigo}"
        extra = [x for x in (self.asunto,) if x]
        if self.montos and not any("USD" in x for x in extra):
            extra.append("USD " + "; USD ".join(self.montos[:2]))
        return base + (f" ({'; '.join(extra)})" if extra else "")


_NUNCA_NORMA = {"Convenio", "Contrato", "Comprobante de egreso", "Factura", "Memorando", "Oficio",
                "Certificación presupuestaria", "Compromiso presupuestario", "Reporte SPI"}
# lo que va justo antes de una norma: «al amparo de la», «de conformidad con la», «según lo
# dispuesto en la», «en aplicación de la»…
_RE_AMPARO = re.compile(
    r"(?i)(?:al\s+amparo\s+de|de\s+conformidad\s+con|conforme\s+(?:a|con|lo\s+dispuesto\s+en)|"
    r"seg[uú]n\s+lo\s+(?:dispuesto|establecido)\s+en|en\s+aplicaci[oó]n\s+de|en\s+virtud\s+de|"
    r"con\s+base\s+en|derog[oó]|(?:establecid|dispuest|previst|amparad|regulad)[oa]s?\s+(?:en|por))"
    r"\s+(?:a\s+)?(?:la|el|los|las|lo)?\s*$")
# lo que va justo después: «…PCI-P-045-2024 del 14/08/2024, normativa interna del GPI», «…, en su
# artículo 11», «…, en su disposición general segunda»
_RE_NORMA_DESPUES = re.compile(r"(?i)^[^.;|]{0,40}?\bnormativa\b|^\W*(?:del?\s+[\d/]+\W*)?en\s+su\s+"
                               r"(?:art[ií]culo|disposici[oó]n|numeral|literal)")
_RE_NORMA = re.compile(r"(?i)^\s*(?:resoluci[oó]n\s+administrativa|ley|reglamento|c[oó]digo|ordenanza)\b")


_RE_NEGADO_ANTES = re.compile(
    r"(?i)(?:\bno\s+consta(?:n)?|\bno\s+existe(?:n)?|\bno\s+se\s+(?:ha|han)\s+(?:presentado|suscrito|"
    r"firmado|entregado)|\bfalta(?:n)?|\bsin|\bni)\s+(?:\w+\s+){0,2}?(?:el|la|los|las|un|una|ning[uú]n|ninguna)?\s*$")
_RE_NEGADO_DESPUES = re.compile(r"(?i)^[^.;|]{0,25}?\bno\s+(?:consta|existe|se\s+(?:ha|han)\s+(?:presentado|suscrito))")


def esNegado(texto: str, ini: int, fin: int) -> bool:
    """¿El informe dice que ese documento NO existe o falta («no consta una tercera adenda»,
    «la recepción definitiva no consta», «…ni el acta de recepción definitiva»)?"""
    return bool(_RE_NEGADO_ANTES.search(texto[max(0, ini - 50):ini])
                or _RE_NEGADO_DESPUES.match(texto[fin:fin + 60]))


def esAmparo(texto: str, ini: int, fin: int | None = None) -> bool:
    """¿La mención que empieza en `ini` es una norma invocada y no un documento del trámite?"""
    return bool(_RE_AMPARO.search(texto[max(0, ini - 70):ini]) or _RE_NORMA.match(texto[ini:ini + 40])
                or (fin is not None and _RE_NORMA_DESPUES.match(texto[fin:fin + 80])))


_CON_NRO = {"Oficio", "Acta", "Certificación presupuestaria", "Comprobante de retención",
            "Resolución", "Convocatoria", "Acta de reunión", "Informe"}


def _ordenNumeral(n: str):
    if n == DATOS_GENERALES:
        return (0,)
    partes = []
    for p in n.split("."):
        partes.append(int(p) if p.isdigit() else 100 + ord(p[0]) if p else 0)
    return (1, *partes)


# tipos: (forma canonica, expresion). El orden importa: lo mas largo primero.
_TIPOS = [
    ("Comprobante de retención", r"comprobantes?\s+de\s+retenci[oó]n"),
    ("Comprobante de egreso", r"comprobantes?\s+de\s+egreso|comprobantes?(?=\s+CE)"),
    ("Certificación presupuestaria", r"certificaci[oó]n(?:es)?\s+presupuestari[ao]s?(?:\s+del\s+GPI)?"),
    ("Certificación presupuestaria", r"certificaci[oó]n(?:es)?"),
    ("Acta de reunión", r"actas?\s+de\s+reuni[oó]n"),
    # «Acta de Entrega Recepción Definitiva», «acta entrega-recepción provisional» (revisión 2026-12-22)
    ("Acta de recepción provisional",
     r"actas?\s+(?:de\s+)?(?:entrega[\s-]*)?recepci[oó]n\s+provisional|actas?\s+provisional"),
    ("Acta de recepción definitiva",
     r"actas?\s+(?:de\s+)?(?:entrega[\s-]*)?recepci[oó]n\s+definitiva|actas?\s+definitiva"),
    ("Acta de entrega recepción", r"actas?\s+de\s+entrega\s+recepci[oó]n"),
    ("Acta de inicio", r"actas?\s+de\s+inicio(?:\s+de\s+obra)?"),
    ("Informe de fiscalización", r"informes?\s+de\s+fiscalizaci[oó]n"),
    ("Pedido de pago", r"pedidos?\s+de\s+pago"),
    ("Comprobante de pago", r"comprobantes?\s+de\s+pago"),
    ("Carta", r"\bcartas?\b"),
    ("Resolución de adjudicación", r"resoluci[oó]n(?:es)?\s+de\s+adjudicaci[oó]n"),
    ("Resolución de inicio", r"resoluci[oó]n(?:es)?\s+de\s+inicio"),
    ("Resolución", r"resoluci[oó]n(?:es)?(?:\s+administrativa)?"),
    ("Convocatoria", r"convocatorias?"),
    ("Acta", r"actas?"),
    ("Memorando", r"memorandos?|memor[aá]ndum"),
    ("Oficio", r"oficios?"),
    ("Informe", r"informes?"),
    ("Contrato", r"contratos?"),
    ("Convenio", r"convenios?"),
    ("Factura", r"facturas?"),
    ("Planilla", r"planillas?"),
    ("Proceso", r"procesos?(?:\s+de\s+(?:obra|contrataci[oó]n))?"),
    ("Consultoría", r"consultor[ií]a"),
    ("Compromiso presupuestario", r"compromisos?(?:\s+presupuestari[oa]s?)?"),
    ("Reporte SPI", r"\bSPI\b"),
    ("Notificación", r"notificaci[oó]n(?:es)?"),
    ("Documento técnico", r"documento\s+t[eé]cnico(?:\s+DTC)?|\bDTC\b"),
    ("Póliza", r"p[oó]lizas?"),
    ("Garantía", r"garant[ií]as?"),
    ("Orden de pago", r"[oó]rden(?:es)?\s+de\s+pago"),
]
_RE_TIPO = re.compile("|".join(f"(?P<t{i}>{e})" for i, (_, e) in enumerate(_TIPOS)), re.IGNORECASE)
# clases que se pueden elegir a mano en la revisión (David 2026-12-28): los tipos de arriba y los
# documentos sin número que ya se reconocen por su nombre (_NOMBRADOS). Un proceso no es un documento.
CLASES_DOCUMENTO = sorted({n for n, _ in _TIPOS if n != "Proceso"} | {
    "Acta de Fiel Cumplimiento", "Acta de asamblea parroquial", "Adenda", "Certificación",
    "Convenio Modificatorio", "Estudios definitivos", "Formato de Inversión",
    "Impresión del portal SERCOP", "Kardex de Cuentas por Cobrar", "Reporte BCE"}, key=lambda x: _sinTildes(x).lower())


def tipoAlInicio(documento: str) -> int:
    """Hasta dónde llega el tipo con que empieza el nombre de una fila («Acta de recepción
    definitiva Nro. 3» -> «Acta de recepción definitiva»); 0 si no empieza con un tipo conocido."""
    largos = [m.end() for _, e in _TIPOS for m in [re.match(e, documento or "", re.IGNORECASE)] if m]
    return max(largos, default=0)


# codigo: grupos de letras/numeros unidos por guiones o '/', con al menos un numero
_COD = r"(?:CE\s\d{4}/\d{1,6}|[A-Z0-9]{1,12}(?:[-/][A-Z0-9]{1,12}){1,6})"
_RE_CODIGO = re.compile(rf"(?<![\w.-])(?:{_COD})(?![\w-])")
# "Nro. 000531", "N.º 0002-2021", "No. 130 GAD AMBUQUÍ 2023"
_RE_NRO = re.compile(r"(?:\bNro\.?|\bN\.?\s?[º°]\.?|\bNo\.|\bNúm\.?)\s*(\d{1,12}(?:\s+[A-ZÁÉÍÓÚÑ]{2,}){1,3}\s+\d{4}|"
                     + _COD + r"|\d{1,12})", re.IGNORECASE)
_RE_SPI = re.compile(r"\bSPI\s+(\d{5,})")
_RE_TIPO_COMPROMISO = re.compile(r"\bcompromiso\s+(\d{4,})", re.IGNORECASE)
_RE_TIPO_NUMERO = re.compile(r"\b(?:certificaci[oó]n(?:\s+presupuestaria)?|compromiso|acta|oficio|"
                             r"resoluci[oó]n|contrato|planilla)\s+(\d{3,})\b(?![-/])", re.IGNORECASE)
_RE_FACTURA_SUELTA = re.compile(r"\bfacturas?\s+(\d{3}-\d{3}-\d{1,9})", re.IGNORECASE)

# documentos sin numero, por nombre: (expresion, nombre canonico o funcion)
_NOMBRADOS = [
    (r"informes?\s+de(?:l)?\s+(primer|segundo|tercer|cuarto|quinto)\s+desembolso",
     lambda m: f"Informe de {m.group(1).capitalize()} Desembolso"),
    (r"formato\s+de\s+inversi[oó]n", lambda m: "Formato de Inversión del Presupuesto Participativo"),
    (r"informe\s+t[eé]cnico\s+(?:respecto\s+)?del\s+presupuesto\s+participativo",
     lambda m: "Informe Técnico del Presupuesto Participativo Municipal"),
    # «Convenio Modificatorio 1», «Modificatorio N.º 2», «Convenio Modificatorio Nro. 1»
    (r"(?:convenio\s+)?modificatorio\s+(?:n\.?\s?(?:ro|o|º|°)?\.?\s*)?(\d+)",
     lambda m: f"Convenio Modificatorio {m.group(1)}"),
    (r"informe\s+n[º°o.]*\s*(\d+)\s+de\s+avance\s+de\s+obras?(?:\s+y\s+econ[oó]mico)?",
     lambda m: f"Informe Nº {m.group(1)} de Avance de Obras y Económico"),
    (r"acta\s+de\s+cierre\s+y\s+(?:de\s+)?fiel\s+cumplimiento|acta\s+de\s+fiel\s+cumplimiento|"
     r"\bacta\s+de\s+cierre\b(?!\s+y)", lambda m: "Acta de Fiel Cumplimiento"),
    # documentos clave sin número (caso 029-GPI-PS-2023, 2026-12-17)
    (r"\b(primera|segunda|tercera|cuarta|quinta)\s+adenda", lambda m: f"{m.group(1).capitalize()} adenda"),
    (r"informe\s+t[eé]cnico\s+motivado", lambda m: "Informe Técnico Motivado"),
    (r"\bacta\s+(?:de\s+)?(?:entrega[\s-]*)?recepci[oó]n\s+(provisional|definitiva)"
     r"(?!\s+(?:N[º°o.r]*\.?\s*)?\d)",
     lambda m: f"Acta de recepción {m.group(1).lower()}"),
    (r"informe\s+(?:final\s+)?del\s+administrador\s+del\s+contrato",
     lambda m: "Informe del administrador del contrato"),
    (r"\boficio\s+del\s+(Prefecto|GPI|GAD\s+Parroquial|Alcalde)\s+del\s+(\d{1,2}/\d{1,2}/\d{4})",
     lambda m: f"Oficio del {m.group(1)} del {m.group(2)}"),
    (r"\boficio\s+del\s+(\d{1,2}/\d{1,2}/\d{4})", lambda m: f"Oficio sin número del {m.group(1)}"),
    # «oficio s/n del 5 de mayo de 2023», «Oficio sin número de fecha 05/05/2023»
    (r"\boficio\s+(?:s/n|sin\s+n[uú]mero)\s*,?\s*(?:de\s+fecha\s+|del?\s+)"
     r"(\d{1,2}/\d{1,2}/\d{4}|\d{1,2}\s+de\s+(?:" + _MES_RE + r")\s+(?:de|del)\s+\d{4})",
     lambda m: "Oficio sin número del " + (fechaTexto(fechasDe(m.group(1))[0])
                                           if fechasDe(m.group(1)) else m.group(1))),
    (r"acta\s+de\s+definici[oó]n\s+de\s+proyectos?", lambda m: "Acta de definición de proyectos"),
    (r"actas?\s+(?:de\s+(?:la\s+)?)?asamblea\s+parroquial|acta\s+del\s+GAD\s+Parroquial\s+del|"
     r"(?<=en\s)la\s+asamblea\s+parroquial|con\s+la\s+asamblea\s+parroquial",
     lambda m: "Acta de asamblea parroquial"),
    (r"estudios\s+definitivos|(?:el|los)\s+estudios?\s+del\s+GPI", lambda m: "Estudios definitivos"),
    (r"resoluci[oó]n\s+de\s+inicio(?=\s+del\s+\d)", lambda m: "Resolución de inicio del proceso"),
    (r"acta\s+de\s+inicio(?:\s+de\s+(?:la\s+)?obra)?(?=\s+se\s+suscribi[oó]\s+el|\s+del?\s+\d)",
     lambda m: "Acta de inicio de obra"),
    (r"publicad[oa]\s+en\s+(?:el\s+)?(?:portal\s+(?:del?\s+)?)?SERCOP", lambda m: "Impresión del portal SERCOP"),
    (r"planillas?\s+(?:\d+\s+)?de\s+liquidaci[oó]n", lambda m: "Planilla de liquidación"),
    # «Planilla Nro. 2», «planilla N.º 3» (número corto: el camino por código lo descarta)
    (r"\bplanillas?\s+(?:n\.?\s?(?:ro|o|º|°)?\.?\s*)?(\d{1,3})\b(?!\s*(?:de\s+liquidaci|%|[.,]\d|-))",
     lambda m: f"Planilla Nro. {m.group(1)}"),
    (r"reportes?\s+(?:del\s+)?(?:BCE|del\s+Banco\s+Central)", lambda m: "Reporte BCE"),
    (r"credencial\s+de\s+la\s+junta\s+provincial\s+electoral", lambda m: "Credencial de la Junta Provincial Electoral"),
    (r"notificaci[oó]n\s+de\s+anticipo", lambda m: "Notificación de anticipo"),
    # «kardex» y «cuentas por cobrar» son el mismo documento (David 2026-12-24, 013-PSM-2023)
    (r"\bkardex(?:\s+de\s+(?:las\s+)?cuentas\s+por\s+cobrar)?\b|\bcuentas\s+por\s+cobrar\b",
     lambda m: "Kardex de Cuentas por Cobrar"),
    (r"captura\s+de\s+(?:pantalla\s+del?\s+)?SERCOP|portal\s+(?:del?\s+)?SERCOP", lambda m: "Impresión del portal SERCOP"),
]
_RE_NOMBRADOS = [(re.compile(e, re.IGNORECASE), f) for e, f in _NOMBRADOS]
# lo que no es un documento de respaldo (el propio informe, lo que aun no existe)
_RE_NO_DOC = re.compile(r"(?i)informe\s+t[eé]cnico\s+econ[oó]mico\s+de\s+liquidaci|a\s+ser\s+suscrit|"
                        r"[ií]ndice\s+de\s+documentos")
# prefijos de codigo que dicen el tipo cuando el informe no lo escribe
_PREFIJOS = [(r"^CE[\s-]", "Comprobante de egreso"), (r"-M$", "Memorando"), (r"-O$", "Oficio"),
             (r"^(?:MCO|CDC|SIE|RE|COTO|LICO|MCBS|CATE|IC)-", "Proceso")]
_RE_NO_CODIGO = re.compile(r"^\d{10}001$|^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$|^P\d{2}$")


def _claveCod(t: str) -> str:
    from salida.extraer_documento import claveCodigo
    return claveCodigo(t)


def _expandir(texto: str) -> str:
    """'001, 002 y 003-GADAMB-2021' -> '001-GADAMB-2021, 002-GADAMB-2021 y 003-GADAMB-2021';
    'MCO-GADAMB-2021-002, -003 y -004' -> 'MCO-GADAMB-2021-002, MCO-GADAMB-2021-003 y …'."""
    def pre(m):
        nums = re.findall(r"\d{2,4}", m.group(1) + " " + m.group(2)) + [m.group(3)]
        suf = m.group(4)
        partes = [n + suf for n in nums]
        return ", ".join(partes[:-1]) + " y " + partes[-1]
    texto = re.sub(r"\b(\d{2,4})((?:\s*,\s*\d{2,4})*)\s+y\s+(\d{2,4})(-[A-Z][A-Z0-9-]*\d{4})\b", pre, texto)

    def suf(m):
        cuerpo = m.group(1)
        nums = [m.group(2)] + re.findall(r"-(\d{2,4})", m.group(3)) + [m.group(4)]
        partes = [cuerpo + n for n in nums]
        return ", ".join(partes[:-1]) + " y " + partes[-1]
    return re.sub(r"\b([A-Z][A-Z0-9-]*-)(\d{2,4})((?:\s*,\s*-\d{2,4})*)\s+y\s+-(\d{2,4})\b", suf, texto)


_ABREV = {"nro", "no", "n", "nº", "n.º", "ing", "abg", "arq", "mgs", "sr", "sra", "dr", "dra", "msc",
          "lcdo", "lcda", "art", "econ", "pp", "p", "ec", "tlgo", "téc", "tec", "sres", "cia", "ltda"}


def _finesFrase(texto: str) -> list[int]:
    """Posiciones donde termina una frase ('. ' que no es de 'Nro.', 'Ing.', etc.)."""
    salida = []
    for m in re.finditer(r"\.\s+", texto):
        palabra = re.search(r"([\wº.]+)$", texto[max(0, m.start() - 6):m.start()])
        w = (palabra.group(1) if palabra else "").lower().lstrip(".")
        if w in _ABREV or w.endswith("n.º") or re.fullmatch(r"\d+(?:\.\d+)*", w):
            continue
        salida.append(m.start())
    return salida


def _inicioFrase(texto: str, pos: int) -> int:
    ini = 0
    for f in _finesFrase(texto):
        if f < pos:
            ini = f + 1
    return ini


def _tipoAntes(texto: str, inicio: int) -> tuple[str, int] | None:
    """Tipo de documento escrito justo antes del codigo (misma frase, cerca)."""
    ventana_ini = max(0, inicio - 60, _inicioFrase(texto, inicio))
    previo = texto[ventana_ini:inicio]
    # no cruzar otra columna de tabla ni un punto y coma
    corte = max(previo.rfind("|"), previo.rfind(";"), previo.rfind("("))
    if corte >= 0:
        previo = previo[corte + 1:]
        ventana_ini = inicio - len(previo)
    ultimo = None
    for m in _RE_TIPO.finditer(previo):
        ultimo = m
    if not ultimo:
        return None
    entre = previo[ultimo.end():]
    # entre el tipo y el codigo solo puede haber "Nro.", otros codigos, "y", ",", ":" o pocas palabras
    resto = _RE_CODIGO.sub(" ", entre)
    resto = re.sub(r"(?i)\b(nro|n|no|n[º°]|del|de|la|el|los|las|y|e|a|obra|gad|parroquial|municipal|"
                   r"concejo|sesi[oó]n|ordinaria|extraordinaria|municipio|n\.?º)\b\.?|[,.:º°\s]", "", resto)
    if len(resto) > 12:
        return None
    for i, (nombre, _) in enumerate(_TIPOS):
        if ultimo.group(f"t{i}"):
            return nombre, ventana_ini + ultimo.start()
    return None


def _fechaJunto(texto: str, fin: int, limite: int) -> _dt.date | None:
    """Fecha escrita justo despues del documento: 'del 19 de agosto de 2020', '(31/12/2021)',
    'de fecha 20/08/2020', '(transacción 001491) del 20 de agosto de 2020'."""
    tramo = texto[fin:min(limite, fin + 90)]
    if not re.match(r"^\s*\(\s*\d", tramo):
        tramo = re.sub(r"^\s*\([^)]{0,45}\)", "", tramo)
    m = re.match(r"^\s*[,(]?\s*(?:de\s+la\s+sesi[oó]n\s+\w+\s+|del?\s+(?:la\s+|el\s+)?(?:GAD|GPI|Concejo|"
                 r"Direcci[oó]n|Secretar[ií]a)\b[^(\d.;]{0,30}?\(\s*)?"
                 r"(?:del|de\s+fecha|de|con\s+fecha|emitid[oa]\s+el|suscrit[oa]\s+el|el)?\s*"
                 r"(?:(\d{1,2})\s+y\s+)?(" + _F_NUM + "|" + _F_TXT + ")", tramo, re.IGNORECASE)
    if not m:
        m = re.match(r"^\s*(?:,\s*)?(?:(?:lleva|tiene)\s+fecha\s+(?:del?\s+)?|\(?\s*(?:firmad|suscrit|legalizad|"
                     r"emitid|fechad)[oa]s?\s+(?:electr[oó]nicamente\s+)?(?:el\s+)?|"
                     r"(?:[a-záéíóúñ]+\s+){1,5}\(\s*|y\s+\d{1,4}\s*\(\s*)"
                     r"()(" + _F_NUM + "|" + _F_TXT + ")", tramo, re.IGNORECASE)
    if not m:
        return None
    m2 = _RE_FECHA.search(m.group(2))
    return _fechaDeMatch(m2) if m2 else None


def _fechaAntes(texto: str, inicio: int) -> _dt.date | None:
    """'El 24 de agosto de 2020 se suscribió el Convenio…' (fecha al comienzo de la frase)."""
    frase_ini = _inicioFrase(texto, inicio)
    previo = texto[frase_ini:inicio]
    m = re.match(r"^\s*(?:\d+(?:\.\d+)*\.?\s*)?(?:El|En)\s+(?:la\s+)?(?:sesi[oó]n\s+\w+\s+)?(?:del\s+)?"
                 r"(" + _F_NUM + "|" + _F_TXT + ")", previo, re.IGNORECASE)
    if m and len(previo) < 140:
        m2 = _RE_FECHA.search(m.group(1))
        return _fechaDeMatch(m2) if m2 else None
    return None


def _enParentesis(texto: str, pos: int) -> bool:
    previo = texto[:pos]
    return previo.count("(") > previo.count(")")


def _fechaAntesParentesis(texto: str, inicio: int) -> _dt.date | None:
    """'en sesión extraordinaria del 24 de agosto de 2020 (Acta Nro. 22-2020)'."""
    previo = texto[max(0, inicio - 80):inicio]
    m = re.search(r"(" + _F_NUM + "|" + _F_TXT + r")\s*\(\s*(?:[A-Za-zÁÉÍÓÚáéíóú]+\s+){0,3}(?:Nro\.?|N\.?º|No\.)?\s*$",
                  previo, re.IGNORECASE)
    if not m:
        return None
    m2 = _RE_FECHA.search(m.group(1))
    return _fechaDeMatch(m2) if m2 else None


def _montoCerca(texto: str, inicio: int, fin: int, siguiente: int) -> str:
    """Monto 'USD x' de la misma frase, entre este documento y el siguiente."""
    fin_frase = next((f for f in _finesFrase(texto) if f >= fin), len(texto))
    tope = min(siguiente, fin_frase, fin + 140, len(texto))
    m = _RE_MONTO.search(texto, fin, max(fin, tope))
    return m.group(1) if m else ""


# «(Resoluciones PCI-DGVI-2025-035 y -054, citadas en el informe del administrador)»
_RE_INDIRECTA = re.compile(r"(?i)\b(?:citad|transcrit|mencionad|referid|señalad|nombrad)[oa]s?\s+"
                           r"(?:textualmente\s+)?(?:en|por)\s+((?:el|la|los|las)\s+[^.;:()]{4,90})")


def citaIndirecta(texto: str, fin: int) -> str:
    """Si justo después del documento (hasta el fin del paréntesis o de la frase) el informe dice
    que lo cita otro documento, devuelve ese otro («el informe del administrador»)."""
    resto = texto[fin:fin + 200]
    corte = len(resto)
    for c in (")", ".", ";"):
        i = resto.find(c)
        if i >= 0:
            corte = min(corte, i)
    m = _RE_INDIRECTA.search(resto[:corte])
    if not m or m.start() > 45:   # «…que según la normativa citada en el expediente» no es él
        return ""
    return re.split(r"\s+(?:y|e|con lo cual|por lo que|donde|que)\s+", m.group(1).strip())[0].strip(" ,")


def _fuenteDe(d: "DocCitado", docs: list["DocCitado"]) -> "DocCitado | None":
    """El documento del índice que corresponde a «el informe del administrador»: el que tiene
    las palabras importantes en su descripción (y mejor si está ubicado)."""
    palabras = [w for w in re.findall(r"[a-z0-9]{4,}", _sinTildes(d.cita_en).lower())
                if w not in ("del", "los", "las", "para", "sobre", "este", "esta", "contrato",
                             "convenio", "obra")]
    if not palabras:
        return None
    buenos = []
    for o in docs:
        if o is d:
            continue
        t = _sinTildes(o.descripcion() + " " + o.asunto).lower()
        if all(w in t for w in palabras):
            buenos.append(o)
    buenos.sort(key=lambda o: (not o.ubicaciones,))
    return buenos[0] if buenos else None


_AFINES = {"Oficio", "Informe", "Informe de fiscalización"}


def _tiposAfines(a: str, b: str) -> bool:
    """Un número abreviado con otro nombre del mismo papel: el «informe de fiscalización
    PCI-DGVI-SEI-2025-0055-O» es un oficio; en Conclusiones sale «Informe de fiscalización 0055-O»."""
    return a == b or (a in _AFINES and b in _AFINES)


# ---- lista «documentación adjunta» del informe (David 2026-12-24)
_RE_ADJUNTA = re.compile(r"(?i)documentaci[oó]n\s+(?:de\s+respaldo\s+)?adjunta|documentos\s+adjuntos|"
                         r"\bse\s+adjunta|\banexos?\s*:")
_RE_FIN_ADJUNTA = re.compile(r"(?i)^\s*(?:por\s+lo\s+expuesto|en\s+consecuencia|atentamente|elaborado\s+por|"
                             r"revisado\s+por|aprobado\s+por)")
# «X y certificación de…», «X; Y»: dos documentos en el mismo punto de la lista
_RE_SEP_ADJUNTA = re.compile(r";|,?\s+y\s+(?=(?:(?:el|la|los|las|su|sus)\s+)?(?:" + "|".join(e for _, e in _TIPOS)
                             + r"|kardex|cuentas\s+por\s+cobrar|registros?|estados?\s+de|extractos?|"
                               r"certificad[oa]s?|constancias?|adendas?|copias?)\b)", re.IGNORECASE)
_RE_FECHA_FINAL = re.compile(
    r"[\s,]*(?:\(\s*)?(?:(?:al|del?|de\s+fecha|con\s+fecha|emitid[oa]\s+el)\s+)?"
    r"(?:\d{1,2}/\d{1,2}/\d{4}|\d{1,2}\s+de\s+(?:" + _MES_RE + r")\s+(?:de|del)\s+\d{4})\s*\)?\s*$",
    re.IGNORECASE)
_RE_COLA_ADJUNTA = re.compile(r"(?i)[\s,]*(?:\((?:[^()]*)\)|(?:dos|tres|cuatro|\d+)\s+copias?|reverso|"
                              r"original|copia\s+certificada)\s*$")


def itemsAdjunta(parrafos: list[Parrafo]) -> list[Parrafo]:
    """Los puntos de la lista de documentación adjunta: los párrafos cortos que siguen a «Como
    documentación adjunta … se entrega:» (o todos los de un título «DOCUMENTACIÓN ADJUNTA»)."""
    items: list[Parrafo] = []
    dentro: str | None = None      # numeral del encabezado de la lista
    for p in parrafos:
        t = p.texto.strip()
        if p.titulo and _RE_ADJUNTA.search(p.titulo) and not p.es_tabla:
            if len(t) <= 250 and not _RE_FIN_ADJUNTA.match(t):
                items.append(p)
            continue
        if dentro is not None:
            if p.es_tabla or p.numeral != dentro or len(t) > 250 or _RE_FIN_ADJUNTA.match(t) \
                    or _RE_ADJUNTA.search(t):
                dentro = None
            else:
                items.append(p)
                continue
        if _RE_ADJUNTA.search(t) and len(t) < 200 and (t.endswith(":") or len(t) < 120) \
                and not p.es_tabla:
            dentro = p.numeral
    return items


def _limpiarNombreAdjunto(pieza: str) -> str:
    """«Kardex de … al 14/12/2026.» -> «Kardex de …»; sin fecha, sin «(…)» ni «dos copias» al final."""
    t = pieza.strip(" .,:;-–\t")
    t = re.sub(r"^\s*(?:\d{1,2}[.)]|[a-z][.)]|[-•–])\s+", "", t)
    while True:
        t2 = _RE_FECHA_FINAL.sub("", _RE_COLA_ADJUNTA.sub("", t)).strip(" .,:;-–")
        if t2 == t:
            break
        t = t2
    t = re.sub(r"^(?:el|la|los|las|su|sus)\s+", "", t, flags=re.IGNORECASE)
    return t[:1].upper() + t[1:]


def _sinFilaEnAdjunta(parrafos: list[Parrafo], docs) -> list[tuple[Parrafo, int, int, str, _dt.date | None]]:
    """[(párrafo, inicio, fin, nombre, fecha)] de lo que la lista de documentación adjunta nombra y
    no quedó en ninguna fila (no tiene número ni un nombre conocido)."""
    salida = []
    docs = list(docs)
    for p in itemsAdjunta(parrafos):
        texto = _expandir(p.texto)
        rangos = [(m.inicio, m.fin if m.fin > m.inicio else len(texto))
                  for d in docs for m in d.menciones if m.texto == p.texto]
        cortes = [0] + [x for m in _RE_SEP_ADJUNTA.finditer(texto) for x in (m.start(), m.end())] + [len(texto)]
        for a, b in zip(cortes[::2], cortes[1::2]):
            if b <= a or any(r0 < b and a < r1 for r0, r1 in rangos):
                continue        # ya es (parte de) una fila
            nombre = _limpiarNombreAdjunto(texto[a:b])
            if len(re.findall(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]{3,}", nombre)) < 2 or _RE_NO_DOC.search(nombre):
                continue
            # no repetir lo que ya tiene filas: «Copia del convenio…» (el convenio siempre es fila),
            # grupos en plural («Contratos, actas de recepción…», «Informes de segundo y tercer
            # desembolso»: cada uno ya es su fila) y la memoria fotográfica / visitas técnicas
            base = re.sub(r"(?i)^(?:copias?|originales?)\s+(?:simples?\s+|certificadas?\s+)?(?:del?\s+)?"
                          r"(?:(?:el|la|los|las)\s+)?", "", nombre)
            primera = re.sub(r"\W", "", _sinTildes(base.split()[0]).lower()) if base.split() else ""
            if primera.endswith("s") and primera not in ("analisis",) or primera == "convenio" or \
                    re.search(r"(?i)fotogr[aá]fic|inspecci[oó]n\s+en\s+territorio|visitas?\s+t[eé]cnicas?", base):
                continue
            fechas = fechasDe(texto[a:b])
            salida.append((p, a, b, nombre, fechas[0] if fechas else None))
    return salida


def _patronNombre(nombre: str) -> re.Pattern:
    """El nombre tal cual, sin importar mayúsculas, tildes ni espacios («Certificación de Secretaría
    General» = «certificacion de secretaria general»)."""
    vocales = {"a": "[aá]", "e": "[eé]", "i": "[ií]", "o": "[oó]", "u": "[uúü]", "n": "[nñ]"}
    partes = []
    for palabra in _sinTildes(nombre).lower().split():
        partes.append("".join(vocales.get(c, re.escape(c)) for c in palabra))
    return re.compile(r"(?<!\w)" + r"\s+".join(partes) + r"(?!\w)", re.IGNORECASE)


def detectarDocumentos(parrafos: list[Parrafo], datos: dict, reglas: dict | None = None) -> list[DocCitado]:
    """Todos los documentos que cita el informe, sin repetir, en orden de aparición."""
    reglas = reglas or {}
    convenio = datos.get("convenio", "")
    k_conv = _claveCod(convenio) if convenio else ""
    docs: dict[str, DocCitado] = {}
    orden: list[str] = []

    def agregar(tipo, codigo, nombre, p: Parrafo, ini, fin, fecha, monto):
        if codigo and re.search(r"[A-Za-z]", codigo) and len(re.split(r"[-/\s]", codigo)) >= 3:
            k = "cod|" + _claveCod(codigo)     # codigo fuerte: el mismo aunque cambie la palabra
        elif codigo:
            k = tipo.split(" ")[0].lower() + "|" + _claveCod(codigo)
        else:
            k = "n|" + _sinTildes(nombre).lower()
        # "Oficio Nro. 130" y "Oficio Nro. 130 GAD AMBUQUÍ 2023" son el mismo
        kc = _claveCod(codigo) if codigo else ""
        # "Memorando 0339-M" (abreviado, p. ej. en Conclusiones) = "Memorando
        # PCI-DFIS-SFIS-2026-0339-M" si es el único de ese tipo que termina así (caso David 029)
        if codigo and kc.count("_") <= 3 and re.search(r"\d{3,}", codigo):
            # (otro tipo vale: «Informe de fiscalización 0055-O» = «Oficio …-0055-O»)
            largos = [k2 for k2, d2 in docs.items() if k2 != k and d2.codigo and _tiposAfines(d2.tipo, tipo)
                      and _claveCod(d2.codigo).count("_") >= 4 and _claveCod(d2.codigo).endswith(kc)]
            if len(largos) == 1:
                k = largos[0]
        elif codigo and kc.count("_") >= 4:
            cortos = [k2 for k2, d2 in docs.items() if k2 != k and d2.codigo and _tiposAfines(d2.tipo, tipo)
                      and _claveCod(d2.codigo).count("_") <= 3 and kc.endswith(_claveCod(d2.codigo))
                      and re.search(r"\d{3,}", d2.codigo)]
            for k2 in cortos:    # el abreviado salió antes: pasa a ser el completo
                d = docs.pop(k2)
                if d.tipo != tipo and tipo == "Oficio":
                    tipo = d.tipo
                d.codigo, d.clave = codigo, k
                if k in docs:      # ya existía el completo: se juntan sus menciones
                    d0 = docs[k]
                    d0.menciones += [m for m in d.menciones if m not in d0.menciones]
                    d0.fechas += [f for f in d.fechas if f not in d0.fechas]
                    d0.montos += [x for x in d.montos if x not in d0.montos]
                    orden.remove(k2)
                else:
                    docs[k] = d
                    orden[orden.index(k2)] = k
        for k2 in list(docs):
            d2 = docs[k2]
            if not (codigo and d2.codigo and k2 != k and d2.tipo == tipo):
                continue
            kc2 = _claveCod(d2.codigo)
            if kc2.startswith(kc.rstrip("_") + "_") or kc.startswith(kc2.rstrip("_") + "_") or (
                    kc.count("_") >= 4 and kc2.count("_") >= 4 and (kc.endswith(kc2) or kc2.endswith(kc))):
                if len(kc) > len(kc2):   # gana el codigo mas completo
                    d = docs.pop(k2)
                    d.codigo, d.clave = codigo, k
                    docs[k] = d
                    orden[orden.index(k2)] = k
                else:
                    k = k2
                break
        if k not in docs:
            docs[k] = DocCitado(tipo=tipo, codigo=codigo, nombre=nombre, clave=k)
            orden.append(k)
        d = docs[k]
        if not any(m.texto == p.texto and m.inicio == ini for m in d.menciones):
            d.menciones.append(Mencion(p.numeral, p.texto, ini, fin))
        if fecha and fecha not in d.fechas:
            d.fechas.append(fecha)
        if monto and monto not in d.montos:
            d.montos.append(monto)
        return d

    for p in parrafos:
        if _RE_NO_DOC.search(p.texto) and len(p.texto) < 200:
            continue
        texto = _expandir(p.texto)
        hallados: list[tuple[int, int, str, str, str]] = []   # (ini, fin, tipo, codigo, nombre)
        ocupado: list[tuple[int, int]] = []
        # --- por nombre
        obligaciones = "COMPROMISO" in _sinTildes(p.titulo).upper()
        for rx, fn in ([] if obligaciones else _RE_NOMBRADOS):
            for m in rx.finditer(texto):
                hallados.append((m.start(), m.end(), "", "", fn(m)))
                ocupado.append((m.start(), m.end()))
        # --- por numero
        candidatos: list[tuple[int, int, str]] = []
        for m in _RE_NRO.finditer(texto):
            candidatos.append((m.start(1), m.end(1), m.group(1)))
        for m in _RE_CODIGO.finditer(texto):
            if not any(a <= m.start() < b for a, b, _ in candidatos):
                candidatos.append((m.start(), m.end(), m.group(0)))
        for rx in (_RE_SPI, _RE_TIPO_COMPROMISO, _RE_FACTURA_SUELTA, _RE_TIPO_NUMERO):
            for m in rx.finditer(texto):
                if not any(a <= m.start(1) < b for a, b, _ in candidatos):
                    candidatos.append((m.start(1), m.end(1), m.group(1)))
        for ini, fin, cod in sorted(candidatos):
            cod = " ".join(cod.split()).strip(" .,-/")
            if not re.search(r"\d", cod) or _RE_NO_CODIGO.match(cod.replace(" ", "")):
                continue
            k = _claveCod(cod)
            if re.fullmatch(r"_\d{4}_", k) or len(re.sub(r"\W", "", cod)) < 3:
                continue      # un año suelto o un numero corto sin tipo
            if "." in cod and re.search(r"\d\.\d", texto[ini:fin + 3]):
                continue      # partida presupuestaria
            tipo_ = _tipoAntes(texto, ini)
            if k_conv and k == k_conv:
                tipo, nombre = "Convenio", f"Convenio Nro. {convenio}"
                hallados.append((tipo_[1] if tipo_ else ini, fin, "Convenio", convenio, ""))
                continue
            por_prefijo = next((t for rx, t in _PREFIJOS if re.search(rx, cod)), "")
            if tipo_ and not (por_prefijo == "Proceso" and tipo_[0] in ("Contrato", "Proceso", "Consultoría")):
                tipo = tipo_[0]
                if tipo == "Convenio" and k_conv and (
                        _claveCod(cod).split("_")[1:2] == k_conv.split("_")[1:2]
                        or re.search(r"(?i)error|tipeo|corresponden?\s+al\s+convenio", texto)):
                    continue      # el mismo convenio mal escrito ("33-PS-2021")
            elif por_prefijo == "Proceso" and tipo_ and tipo_[0] == "Consultoría":
                tipo = "Consultoría"
            elif por_prefijo == "Proceso":
                tipo = "Proceso"
            else:
                tipo = next((t for rx, t in _PREFIJOS if re.search(rx, cod)), "")
                if texto[max(0, ini - 4):ini].strip().upper() == "SPI":
                    tipo = "Reporte SPI"
                if not tipo:
                    continue
            if tipo == "Proceso" and not re.search(r"[A-Z]{2,}", cod):
                continue
            if tipo == "Proceso":
                # Un proceso de contratación NO es un documento: «MCO-GADAMB-2021-003 / Contrato
                # 002-MCO-GADAM-2021» es el código del contrato (que ya tiene su fila) y «se
                # adjudicaron tres procesos…» lo dice el Oficio que ya tiene su fila.
                # Caso David 2026-12-07: «me sigues colocando el proceso con un acta de cierre».
                continue
            if tipo == "Informe" and re.fullmatch(r"\d{1,2}", cod):
                continue      # "Informe Nº 2" va por nombre
            if re.fullmatch(r"\d{1,3}", cod) and tipo not in ("Oficio", "Acta", "Resolución",
                                                                "Certificación presupuestaria"):
                continue
            hallados.append((tipo_[1] if tipo_ else ini, fin, tipo, cod, ""))
        # "Acta 22-2020" del Concejo: si el parrafo habla del Concejo, el acta es del Concejo
        hallados.sort()
        # los nombrados que contienen un codigo (Informe Nº 2 de Avance…) no se duplican
        limpio = []
        for h in hallados:
            if not h[3] and any(o[3] and h[0] <= o[0] < h[1] for o in hallados):
                pass
            limpio.append(h)
        # tabla de aclaraciones «DOCUMENTO: X | CITADO EN: Y»: X no está en el expediente, lo
        # conoce el informe porque Y lo cita (caso 029, numeral 10)
        en_doc = None
        if p.es_tabla:
            m_c = re.search(r"(?i)\|\s*CITAD[OA]S?\s+EN\s*:\s*([^|]+)", texto)
            if m_c and re.match(r"(?i)\s*DOCUMENTOS?\s*:", texto):
                en_doc = (m_c.start(), m_c.group(1).strip())
        fechas_ = []
        for idx, (ini, fin, tipo, cod, nombre) in enumerate(limpio):
            sig = limpio[idx + 1][0] if idx + 1 < len(limpio) else len(texto)
            primero_frase = idx == 0 or limpio[idx - 1][1] <= _inicioFrase(texto, ini)
            fechas_.append(_fechaJunto(texto, fin, sig) or _fechaAntesParentesis(texto, ini)
                           or (_fechaAntes(texto, ini) if (primero_frase or nombre)
                               and not _enParentesis(texto, ini) else None))
        # fila de una tabla del informe («COMPROBANTE: CE-2020-1401 / SPI 886732 | FECHA DE
        # TRANSFERENCIA: 11/09/2020»): la fecha de la fila vale para lo que está en ella
        if p.es_tabla and not all(fechas_):
            col = re.findall(r"(?i)(?:^|\|)\s*FECHA[^:|]{0,40}:\s*([^|]+)", texto)
            f_fila = fechasDe(col[0]) if len(col) == 1 else []
            if f_fila:
                fechas_ = [f or f_fila[0] for f in fechas_]
        # "Convocatoria Nro. X y Acta de Reunión Nro. Y del 26 de octubre de 2019": misma fecha
        for idx in range(len(limpio) - 2, -1, -1):
            if not fechas_[idx] and fechas_[idx + 1] and re.fullmatch(
                    r"\s*(?:,|y|e)\s*(?:el|la|los|las|del|de\s+la)?\s*(?:[a-záéíóúñ]+\s+){0,3}",
                    # «Memorandos A y B (fecha)»: el tipo de B es el mismo «Memorandos» de A
                    texto[limpio[idx][1]:limpio[idx + 1][0]] if limpio[idx + 1][0] > limpio[idx][1] else " y "):
                fechas_[idx] = fechas_[idx + 1]
        for idx, (ini, fin, tipo, cod, nombre) in enumerate(limpio):
            sig = limpio[idx + 1][0] if idx + 1 < len(limpio) else len(texto)
            monto = _montoCerca(texto, ini, fin, sig)
            if nombre:
                d = agregar("", "", nombre, p, ini, fin, fechas_[idx], monto)
            else:
                d = agregar(tipo, cod, "", p, ini, fin, fechas_[idx], monto)
            d.amparos.append(esAmparo(texto, ini, fin))
            d.negadas.append(esNegado(texto, ini, fin))
            if en_doc is not None and ini < en_doc[0] and not d.cita_en:
                d.cita_en = en_doc[1]     # tabla «DOCUMENTO | CITADO EN»: cita indirecta
            ci = citaIndirecta(texto, fin)
            if ci and not d.cita_en:
                d.cita_en = ci
            # documento que el beneficiario entregó en una visita técnica
            tn = _sinTildes(texto).lower()
            if "visita" in tn and re.search(r"(?i)entreg[oó]\s+(?:adem[aá]s\s+)?(?:el|la|los|las)?\s*$",
                                            texto[max(0, ini - 40):ini]):
                d.origen_sugerido = "gad"
        # el convenio se cita tambien por sus clausulas
        if convenio and re.search(r"(?i)cl[aá]usula", texto) and not re.search(r"(?i)modificatorio", texto):
            agregar("Convenio", convenio, "", p, 0, 0, None, "")
    # «Como documentación adjunta … se entrega:» TODO lo de esa lista es una fila, tenga o no
    # número (David 2026-12-24, 013-PSM-2023: «Kardex…», «certificación de Secretaría General…»)
    for p, ini, fin, nombre, fecha in _sinFilaEnAdjunta(parrafos, docs.values()):
        d = agregar("", "", nombre, p, ini, fin, fecha, "")
        d.amparos.append(False)
        d.negadas.append(False)
        # el mismo documento citado en otras partes del informe: misma fila, más numerales
        for p2 in parrafos:
            if p2 is p or (_RE_NO_DOC.search(p2.texto) and len(p2.texto) < 200):
                continue
            t2 = _expandir(p2.texto)
            for m2 in _patronNombre(nombre).finditer(t2):
                agregar("", "", nombre, p2, m2.start(), m2.end(), None, "")
                d.amparos.append(esAmparo(t2, m2.start(), m2.end()))
                d.negadas.append(esNegado(t2, m2.start(), m2.end()))
    # sin fecha en el resto del informe: la de su punto en la lista («Kardex … al 14/12/2026»)
    items = {p.texto for p in itemsAdjunta(parrafos)}
    for d in docs.values():
        if d.nombre and not d.fechas:
            for m in d.menciones:
                f_item = fechasDe(m.texto) if m.texto in items else []
                if len(f_item) == 1:
                    d.fechas.append(f_item[0])
                    break
    lista = [docs[k] for k in orden]
    # lo que el informe dice que no existe o falta, sin número y sin otra mención: no es fila
    lista = [d for d in lista if d.codigo or not any(d.negadas) or (d.fechas and not all(d.negadas))]
    # «oficio del 28/03/2024» y «Oficio del Prefecto del 28/03/2024» son el mismo
    for d in [x for x in lista if x.nombre.startswith("Oficio sin número del ")]:
        f = d.nombre.rsplit(" ", 1)[-1]
        otro = next((x for x in lista if x is not d and x.nombre.startswith("Oficio del ")
                     and x.nombre.endswith(" del " + f)), None)
        if otro is not None:
            otro.menciones += [m for m in d.menciones if m not in otro.menciones]
            otro.asunto = otro.asunto or d.asunto
            lista.remove(d)
    for d in lista:     # la fecha va en el nombre: «Oficio del Prefecto del 28/03/2024»
        m_f = re.search(r"del (\d{1,2}/\d{1,2}/\d{4})$", d.nombre)
        if m_f and not d.fechas:
            d.fechas = fechasDe(m_f.group(1))[:1]
    _documentosPropios(parrafos, lista)
    _completar(lista, datos)
    return [d for d in lista if d.menciones]


# Red de seguridad (revisión 2026-12-22, error 1): frases del informe que parecen un documento
# (tipo + número o fecha) y que no quedaron en ninguna fila. No se inventan filas: se avisan.
_RE_POSIBLE_DOC = re.compile(
    r"\b(actas?|oficios?|memorandos?|memor[aá]ndum|contratos?|convenios?|adendas?|planillas?|facturas?|"
    r"resoluci[oó]n(?:es)?|certificaci[oó]n(?:es)?|constancias?|comprobantes?|notificaci[oó]n(?:es)?|"
    r"[oó]rden(?:es)?\s+de\s+pago|informes?|p[oó]lizas?|garant[ií]as?)\b", re.IGNORECASE)
_RE_LUEGO_DOC = re.compile(
    r"^\s*(?:[\wáéíóúñÁÉÍÓÚÑ-]+\s+){0,5}?(?:N(?:ro|o|º|°)\.?\s|N\.\s?º|s/n\b|de\s+fecha\s|"
    r"del?\s+\d{1,2}(?:/|\s+de\s+))", re.IGNORECASE)


def posiblesOmitidos(parrafos: list[Parrafo], docs: list[DocCitado]) -> list[tuple[str, str]]:
    """[(numeral, frase)] de lo que parece un documento citado y no está en `docs`."""
    salida: list[tuple[str, str]] = []
    for p in parrafos:
        if _RE_NO_DOC.search(p.texto) and len(p.texto) < 200:
            continue
        texto = _expandir(p.texto)
        rangos = [(m.inicio, m.fin) for d in docs for m in d.menciones if m.texto == p.texto]
        for m in _RE_POSIBLE_DOC.finditer(texto):
            fin_frase = next((f for f in _finesFrase(texto) if f >= m.end()), len(texto))
            if not _RE_LUEGO_DOC.match(texto[m.end():min(fin_frase, m.end() + 90)]):
                continue
            # ya es parte de una fila, o el número que sigue en la frase es de una fila
            if any(a - 8 <= m.start() <= b or m.end() <= a <= min(fin_frase, m.end() + 90)
                   for a, b in rangos):
                continue
            if re.search(r"(?i)\b(?:presente|este|mismo)\s+$", texto[max(0, m.start() - 12):m.start()]):
                continue
            if _RE_NO_DOC.search(texto[m.start():m.start() + 80]) or esNegado(texto, m.start(), m.end()):
                continue
            ini = _inicioFrase(texto, m.start())
            frase = texto[ini:fin_frase + 1].strip()
            if (p.numeral, frase) not in salida:
                salida.append((p.numeral, frase))
    return salida


# «Visitas técnicas: No requeridas», «no se realizaron visitas», «sin visita técnica»...
_RE_SIN_VISITA = re.compile(
    r"visitas?\s+tecnicas?\W{0,8}(?:no\b|ningun|sin\b)|"
    r"\bno\s+(?:se\s+)?(?:realiz|efectu|hub|hiz|requiri|fue\s+necesari)\w*\s+(?:\w+\s+){0,2}visitas?|"
    r"\bsin\s+(?:realizar\s+)?(?:\w+\s+)?visitas?|\bninguna\s+visita")
# otros documentos: si uno de estos queda más cerca de la fecha que «visita», la fecha es de ese
_RE_OTRO_DOC = re.compile(r"\b(?:actas?\s+de\s+(?!(?:la\s+)?visita)|recepcion|oficio|memorando|contrato|"
                          r"convenio|comprobante|factura|resolucion|certificacion|planilla)")


def fechasDeVisita(texto: str) -> list[_dt.date]:
    """Fechas que son de una visita técnica, no solo fechas que aparecen junto a esas palabras.

    Caso David 2026-12-16: la fila «Visitas técnicas: | No requeridas: análisis documental. La
    existencia de la obra consta en el acta de recepción provisional (firmada el 15/04/2026)…»
    armaba un «Acta de la visita técnica del 15/04/2026» que no existe. Ahora: si el texto dice
    que no hubo visitas no sale ninguna; y cada fecha tiene que estar en la misma frase que
    «visita» y más cerca de esa palabra que de otro documento (acta de recepción, oficio…)."""
    tn = _sinTildes(texto or "").lower()
    if _RE_SIN_VISITA.search(tn):
        return []
    fines = _finesFrase(tn) + [len(tn)]
    visitas = [m.start() for m in re.finditer(r"visita", tn)]
    otros = [m.start() for m in _RE_OTRO_DOC.finditer(tn)]
    salida: list[_dt.date] = []
    for f in fechasDe(texto):
        posiciones = [m.start() for m in _RE_FECHA.finditer(tn) if _fechaDeMatch(m) == f]
        if not posiciones:     # «08 y 15/10/2026»: el primer día no tiene su propio match
            posiciones = [m.start() for m in re.finditer(r"\b\d{1,2}\s+y\s+\d{1,2}", tn)]
        for pos in posiciones:
            ini = max([x + 1 for x in fines if x < pos], default=0)
            fin = min(x for x in fines if x >= pos)
            dv = [abs(v - pos) for v in visitas if ini <= v < fin]
            if not dv:
                continue
            do = [abs(o - pos) for o in otros if ini <= o < fin]
            if do and min(do) < min(dv):
                continue
            if f not in salida:
                salida.append(f)
            break
    return salida


def _documentosPropios(parrafos: list[Parrafo], lista: list[DocCitado]) -> None:
    """Visitas técnicas (una por fecha) e inspección en territorio / memoria fotográfica."""
    visitas: dict[_dt.date, DocCitado] = {}
    inspeccion: DocCitado | None = None
    for p in parrafos:
        t = p.texto
        tn = _sinTildes(t).lower()
        if "visita" in tn and "tecnica" in tn:
            for f in fechasDeVisita(t):
                if f.year < 2023 and p.seccion != 0:
                    continue
                if f not in visitas:
                    orden = len(visitas) + 1
                    d = DocCitado(tipo="", codigo="", nombre=f"Acta de la visita técnica del {fechaTexto(f)}",
                                  clave=f"visita|{f.isoformat()}", fechas=[f], origen_sugerido="propio",
                                  archivo_sugerido="Acta de la visita técnica")
                    visitas[f] = d
                    _ = orden
                d = visitas[f]
                d.menciones.append(Mencion(p.numeral, t, 0, 0))
        if ("inspeccion en territorio" in tn or "registro fotografico" in tn or
                (p.titulo and "MEMORIA FOTOGR" in _sinTildes(p.titulo).upper())):
            if inspeccion is None:
                inspeccion = DocCitado(tipo="", codigo="", nombre="Registro fotográfico de la inspección en territorio",
                                       clave="inspeccion", origen_sugerido="propio",
                                       archivo_sugerido="Memoria fotográfica del informe")
            if not p.titulo or "MEMORIA FOTOGR" not in _sinTildes(p.titulo).upper() or not inspeccion.menciones \
                    or inspeccion.menciones[-1].numeral != p.numeral:
                inspeccion.menciones.append(Mencion(p.numeral, t, 0, 0))
            for f in fechasDe(t):
                if f.year >= 2023 and f not in inspeccion.fechas and "visita" not in tn:
                    inspeccion.fechas.append(f)
    # las fotos (n.º de fotografias) para la descripcion
    if inspeccion:
        fotos = 0
        for p in parrafos:
            fotos += len(re.findall(r"\bFoto\s+\d+", p.texto))
        if fotos:
            inspeccion.asunto = f"{fotos} fotografías"
        seccion_fotos = next((p.numeral for p in parrafos
                              if "MEMORIA FOTOGR" in _sinTildes(p.titulo).upper()), "")
        if seccion_fotos:
            inspeccion.archivo_sugerido = f"Memoria fotográfica del informe (numeral {seccion_fotos.split('.')[0]})"
            if not any(m.numeral.split(".")[0] == seccion_fotos.split(".")[0] for m in inspeccion.menciones):
                inspeccion.menciones.append(Mencion(seccion_fotos.split(".")[0], "", 0, 0))
        inspeccion.fechas.sort()
    lista.extend(sorted(visitas.values(), key=lambda d: d.fecha))
    if inspeccion and inspeccion.menciones:
        lista.append(inspeccion)


_VERBOS = (r"solicit[oó]|emiti[oó]|entreg[oó]|inform[oó]|remiti[oó]|autoriz[oó]|recomend[oó]|"
           r"certific[oó]|aprob[oó]|valid[oó]|dio\s+por\s+conocid[ao]|notific[oó]|pidi[oó]|"
           r"design[oó]|establece|fija|ampl[ií]a|adjudic[oó]|reprogram[oó]|devolvi[oó]")


def _asunto(d: DocCitado) -> str:
    """Para qué sirve el documento, tomado de la frase del informe que lo cita (corto)."""
    for m in d.menciones:
        if not m.texto or m.fin == 0:
            continue
        antes = m.texto[_inicioFrase(m.texto, m.inicio):m.inicio]
        if _enParentesis(m.texto, m.inicio) or not re.fullmatch(
                r"\s*(?:\d+(?:\.\d+)*\.?\s*)?(?:(?:Con|Mediante|Seg[uú]n|En)\s+)?(?:el|la|los|las)?\s*",
                antes, re.IGNORECASE):
            continue
        tramo = m.texto[m.fin:m.fin + 260]
        fin_frase = re.search(r"\.\s|\.$|;", tramo)
        tramo = tramo[:fin_frase.start()] if fin_frase else tramo
        v = re.search(rf"\b(?:se\s+)?(?:{_VERBOS})\b", tramo, re.IGNORECASE)
        if not v:
            continue
        frase = tramo[v.start():]
        # sin las personas: "a la Mgs. Lorena Hernández T., Directora Financiera (encargada),"
        frase = re.sub(r"\ba\s+(?:la|el)\s+(?:Mgs|Abg|Ing|Arq|Sr|Sra|Lcdo|Lcda|Dr|Dra|Msc|Econ)\.?\s[^,]*,"
                       r"(?:[^,]*\([^)]*\))?[^,]*,\s*", "a ", frase)
        frase = re.sub(r"\([^)]*\)", "", frase)
        frase = " ".join(frase.split()).strip(" ,")
        corte = re.search(r"\s(?:y|e)\s+(?:la|el|los|las|se|con)\s|,\s+(?:y\s+)?(?:la|el|con)\s", frase)
        if corte and len(frase[:corte.start()].split()) >= 3:
            frase = frase[:corte.start()]
        palabras = frase.split()
        if len(palabras) > 14:
            frase = " ".join(palabras[:14]).rstrip(",;:") + "…"
        if re.search(r"\b(?:Mgs|Abg|Ing|Arq|Sr|Msc)\.", frase):
            continue
        return frase[0].lower() + frase[1:] if frase else ""
    return ""


def _completar(lista: list[DocCitado], datos: dict) -> None:
    conv = datos.get("convenio", "")
    for d in lista:
        if d.tipo == "Convenio" and conv and _claveCod(d.codigo) == _claveCod(conv):
            d.nombre = f"Convenio Nro. {conv}"
            if datos.get("suscripcion") and datos["suscripcion"] not in d.fechas:
                d.fechas.insert(0, datos["suscripcion"])
        if not d.asunto and d.tipo not in ("Convenio", "Factura", "Reporte SPI"):
            d.asunto = _asunto(d)
        d.fechas.sort() if d.nombre.startswith("Acta de la visita") else None


# ====================================================================== 3. secciones
SECCIONES = {
    "A": "ORIGEN Y PRIORIZACIÓN",
    "B": "SUSCRIPCIÓN Y MODIFICATORIOS DEL CONVENIO",
    "C": "TRANSFERENCIAS DE RECURSOS",
    "D": "CONTRATACIÓN Y EJECUCIÓN",
    "E": "CIERRE DEL CONVENIO",
}


_TIPOS_EJECUCION = {"Contrato", "Proceso", "Consultoría", "Factura", "Planilla", "Acta de recepción provisional",
                    "Acta de recepción definitiva", "Acta de entrega recepción", "Acta de inicio",
                    "Resolución de adjudicación", "Resolución de inicio", "Póliza", "Garantía", "Orden de pago"}


def fechaReferencia(d: DocCitado) -> _dt.date | None:
    """Para ordenar los que no tienen fecha: la fecha de la frase (o del párrafo) que los cita."""
    if d.fecha:
        return d.fecha
    for m in d.menciones:
        if not m.numeral.startswith("2."):
            continue
        f = fechasDe(m.frase) or fechasDe(m.texto)
        if f:
            return f[0]
    return None


def clasificar(d: DocCitado, datos: dict) -> str:
    texto = _sinTildes(" ".join(m.frase for m in d.menciones[:3])).lower()
    nombre = _sinTildes(d.nombre or d.tipo).lower()
    f = fechaReferencia(d)
    susc, fin = datos.get("suscripcion"), datos.get("fin_plazo")
    if not f and d.codigo:
        anio = re.findall(r"(?<!\d)(20\d\d)(?!\d)", d.codigo)
        if anio:
            a = int(anio[-1])
            if fin and a > fin.year:
                return "E"
            if susc and a < susc.year:
                return "A"
    if d.origen_sugerido in ("propio", "gad") or "visita" in nombre or "inspeccion" in nombre:
        return "E"
    if f and fin and f > fin and "adenda" not in nombre:
        return "E"
    if f and susc and f < susc:
        return "A"
    if any(x in nombre for x in ("asamblea", "formato de inversion", "presupuesto participativo",
                                 "definicion de proyectos")):
        return "A"
    if d.tipo == "Convenio" or "modificatorio" in nombre or "adenda" in nombre or "fiel cumplimiento" in nombre:
        return "B" if "fiel cumplimiento" not in nombre else "E"
    if d.tipo in _TIPOS_EJECUCION or any(x in nombre for x in (
            "estudios", "planilla", "sercop", "avance de obra", "acta de recepcion", "acta de inicio")):
        return "D"
    if d.tipo in ("Comprobante de egreso", "Compromiso presupuestario", "Reporte SPI") or any(
            x in nombre for x in ("desembolso", "reporte bce", "anticipo")):
        return "C"
    if (f and susc and f == susc) or "secretaria general" in texto:
        return "B"
    if d.tipo in ("Comprobante de egreso", "Compromiso presupuestario", "Reporte SPI") or \
            "desembolso" in nombre or "reporte bce" in nombre or "anticipo" in nombre:
        return "C"
    if d.tipo == "Certificación presupuestaria":
        return "C"
    if "modificatorio" in texto or "prorroga" in texto or "ampliacion de plazo" in texto:
        return "B"
    if "desembolso" in texto or "transferencia" in texto:
        return "C"
    if f is None and not d.tipo:
        return "D"
    return "D"


def _rangoAnios(docs: list[DocCitado]) -> str:
    anios = sorted({f.year for d in docs for f in d.fechas})
    if not anios:
        return ""
    return f" ({anios[0]})" if anios[0] == anios[-1] else f" ({anios[0]}-{anios[-1]})"


# ====================================================================== 4. ubicar en carpetas
ORIGENES = {
    "financiero": "Digital (Dir. Financiera)",
    "carpeta": "Físico (carpeta del convenio)",
    "gad": "Físico (GAD Parroquial)",
    "propio": "Propio (inspección)",
    "digital": "Digital",
    "indirecta": "Cita indirecta",
    "": "Por confirmar",
}
DEFINICION_ORIGEN = {
    "financiero": "copia digital de los expedientes de pago remitidos por la Dirección Financiera del "
                  "GAD Municipal, que esa Dirección mantiene como respaldo.",
    "carpeta": "carpetas del convenio que reposan en la Dirección de Participación Ciudadana y "
               "Gobernabilidad (escaneadas).",
    "gad": "documentos entregados por el beneficiario o revisados en sus instalaciones durante las "
           "visitas técnicas.",
    "propio": "registros elaborados por el técnico del GAD Municipal en las visitas e inspecciones en "
              "territorio.",
    "digital": "archivo digital de la carpeta del convenio.",
    "indirecta": "documento que el informe conoce porque otro documento lo cita o transcribe; se "
                 "indica en cuál, y el respaldo es ese documento (cita indirecta).",
    "": "documento citado en el informe que el programa no encontró en las carpetas revisadas; "
        "complete el archivo o márquelo como físico.",
}


def origenDeRuta(ruta: Path, reglas: dict | None = None) -> str:
    reglas = reglas or {}
    partes = _sinTildes(" / ".join(ruta.parts[-4:])).lower()
    for clave, palabras in (reglas.get("origen_por_carpeta") or {
        "financiero": ["financier", "05_", "comprobante", "egreso", "ce-20", "ce_20", "pago"],
        "propio": ["06_campo", "campo", "visita", "inspeccion", "fotograf"],
        "carpeta": ["folder", "carpeta", "documentacion", "fisic", "escanead", "scan"],
    }).items():
        if any(p in partes for p in palabras):
            return clave
    return "digital"


@dataclass
class Ubicador:
    carpetas: list
    config: dict | None = None
    cache_ruta: str | Path | None = None
    avance: object = None
    reglas: dict | None = None
    informe: Path | None = None
    convenio: str = ""      # número del convenio del informe (para esPrincipal)

    def __post_init__(self):
        from salida.entrega import (Buscador, LectorGrandes, listarArchivos, quitarInformes,
                                    _CARPETAS_SALIDA)
        self.avance = self.avance or (lambda t: None)
        self.avance("Buscando archivos en las carpetas elegidas…")
        archivos = [p for p in listarArchivos(self.carpetas)
                    if not any(_CARPETAS_SALIDA.match(x) for x in p.parent.parts)
                    and SUFIJO.lower() not in p.name.lower()]
        # el informe no se cita a sí mismo: fuera el informe (todas sus versiones) y los índices
        archivos, self.informes = quitarInformes(archivos, self.informe, self.cache_ruta)
        self.buscador = Buscador(archivos)
        self.lector = LectorGrandes(self.config, self.cache_ruta, self.avance)
        self.pdfs = [p for _, p in self.buscador.por_ext.get("pdf", [])]

    def _orden(self, p: Path):
        o = origenDeRuta(p, self.reglas)
        return ({"financiero": 0, "carpeta": 1, "digital": 2, "gad": 3, "propio": 4}.get(o, 5),
                self.buscador.orden[p])

    @staticmethod
    def _esOtroDocumento(p: Path, b) -> bool:
        """'23-03 - 28 abr 2021 - Memorando Nro. IMI-OC-2021-00254-M.pdf' es un memorando, no el
        proceso MCO-GADAMB-2021-002 que ese memorando cita."""
        from salida import extraer_documento as ed
        stem = ed.textoNorm(p.stem)
        tipos = [t for t in ed.TIPOS if f"_{t}_" in stem]
        if not tipos or (b.tipo and b.tipo in tipos):
            return False
        return bool(re.search(r"\d+[-_][a-z0-9]+[-_]\d", p.stem.lower()))

    @staticmethod
    def _elegirUna(d: DocCitado) -> None:
        """Un documento = UN archivo en el índice (si no, la carpeta de entrega saca el mismo
        documento 2 o 3 veces). Se prefiere el seguro y, entre los seguros, el archivo suelto
        (un PDF que es solo ese documento) antes que unas hojas de un expediente. Unas hojas
        DUDOSAS de un PDF grande solo quedan si no hay nada más (un plano no es un oficio)."""
        if len(d.ubicaciones) <= 1:
            return
        orden = sorted(range(len(d.ubicaciones)), key=lambda i: (
            not d.ubicaciones[i]["seguro"], d.ubicaciones[i]["paginas"] is not None, i))
        elegida = d.ubicaciones[orden[0]]
        d.otras_copias = [d.ubicaciones[i] for i in orden[1:]] + d.otras_copias
        d.ubicaciones = [elegida]

    def ubicar(self, d: DocCitado, maximo: int = 3) -> None:
        from salida import extraer_documento as ed
        from salida.entrega import _huella, _paginas
        texto = d.descripcion() if not d.nombre else d.nombre + (f" {d.codigo}" if d.codigo else "")
        b = ed.preparar(texto, d.fecha, excluir=[])
        if d.nombre and not d.codigo:
            b.codigos, b.numeros = [], []
        if not (b.codigos or b.numeros) and not (d.fecha and b.tipo):
            # kardex = cuentas por cobrar: el archivo que nombra cualquiera de los dos (David 2026-12-24)
            if ed.nombresDelMismo(texto):
                for p in self.buscador.porDocumento(texto)[:1]:
                    d.ubicaciones.append({"archivo": p.name, "ruta": p, "paginas": None,
                                          "total": _paginas(p, self.buscador.npags), "seguro": False,
                                          "nota": "el nombre del archivo nombra este documento"})
                    d.revisar.append("ubicado por el nombre del archivo: confirme que sea el documento")
                    return
            d.revisar.append("sin número ni fecha para buscarlo: escriba el archivo")
            return
        patrones = [re.compile(ed.patronNumero(n, b.tipo)) for n in b.numeros]
        patrones += [re.compile(x) for x in map(ed.patronParecido, b.codigos) if x and b.tipo]
        vistos: set[str] = set()
        citas: list[str] = []       # documentos que solo lo MENCIONAN (para explicarlo)
        fuertes = [k for k in b.codigos if not ed.esDebil(k)]
        menciones: list[str] = []   # «archivo» (hoja n) donde aparece su número: cita indirecta
        primero: dict[str, Path] = {}   # huella -> primer archivo con ese contenido
        for p in sorted(self.pdfs, key=self._orden):
            if len(d.ubicaciones) >= maximo:
                break
            try:
                h = _huella(p, self.buscador.huellas)
            except OSError:
                continue
            if h in vistos:
                if any(x["ruta"] == primero.get(h) for x in d.ubicaciones):
                    # el mismo archivo guardado dos veces (CE 2023/1504, caso David 2026-12-22)
                    d.otras_copias.append({"archivo": p.name, "ruta": p, "paginas": None, "seguro": True})
                continue
            vistos.add(h)
            primero[h] = p
            # archivo suelto que ya se llama como el documento
            if b.codigos and all(ed.codigoEnNombre(k, p.stem) or k in ed.claveCodigo(p.stem)
                                 for k in b.codigos):
                n = _paginas(p, self.buscador.npags) or 0
                if n and n <= ed.UMBRAL_PAGINAS:
                    d.ubicaciones.append({"archivo": p.name, "ruta": p, "paginas": None, "total": n,
                                          "seguro": True, "nota": "el nombre del archivo tiene su número"})
                    continue
            todo = self.lector.claveTodo(p)
            if b.codigos or b.numeros:
                if not (any(k in todo for k in b.codigos) or any(r.search(todo) for r in patrones)):
                    continue
            elif d.fecha and not any(x in todo.replace("0", "o") or x in todo
                                     for x in (f"_{d.fecha.year}_",)):
                continue
            leido = self.lector.documentos(p)
            if isinstance(leido, Exception):
                continue
            textos, docs = leido
            if fuertes and not (ed.esTrabajoPropio(p.name, textos[0] if textos else "")):
                hojas_m = [i for i, t in enumerate(textos)
                           if any(k in ed.claveCodigo(t or "") for k in fuertes)]
                if hojas_m:
                    menciones.append(f"«{p.name}» ({textoPaginas(hojas_m[:3], len(textos))})")
            u = ed.ubicar(b, textos, docs)
            if u is None:
                continue
            if d.ubicaciones and not u.seguro:
                if u.paginas and len(u.paginas) >= len(textos):
                    d.otras_copias.append({"archivo": p.name, "ruta": p, "paginas": None, "seguro": False})
                continue      # otra copia: solo si es segura
            total = len(textos)
            paginas = None if len(u.paginas) >= total else u.paginas
            if paginas is None and self._esOtroDocumento(p, b):
                continue      # el archivo es OTRO documento que solo cita a este
            if any(x["ruta"] == p and x["paginas"] == paginas for x in d.ubicaciones):
                continue
            # su propio informe de visita / reunión menciona el documento, no lo es
            if ed.esTrabajoPropio(p.name, textos[u.paginas[0]]) and \
                    not ed.pideTrabajoPropio(texto):
                continue
            # tiene que SER ese documento (un acta, no unos comprobantes que traen su número;
            # el número en su título, no un memorando que lo cita)
            ok, que, hojas, ampliado = ed.comprobar(b, textos, u.paginas)
            if ok is False:
                if que and not b.tipo:
                    citas.append(f"«{que}» ({p.name}, {textoPaginas(hojas or u.paginas, total)})")
                continue
            nota_u = u.explicacion
            comp = None
            if ampliado and hojas:
                comp = hojas
                paginas = hojas if len(hojas) < total else None
                nota_u += "; las hojas halladas eran parte de un documento más largo: va completo"
                d.revisar.append("se tomó el documento completo: revise que sea el correcto")
            fecha_doc = next((m.get("fecha") for pags, m in docs if pags and pags[0] == u.paginas[0]), "")
            d.ubicaciones.append({"archivo": p.name, "ruta": p, "paginas": paginas, "total": total,
                                  "seguro": u.seguro and not comp, "nota": nota_u,
                                  "fecha_doc": fecha_doc or ""})
        if not d.fechas:   # el informe no da la fecha: la del documento hallado
            for x in d.ubicaciones:
                try:
                    f = _dt.date.fromisoformat(x.get("fecha_doc") or "")
                except ValueError:
                    continue
                if x["seguro"]:
                    d.fechas.append(f)
                    d.fecha_del_documento = True
                    break
        self._elegirUna(d)
        if not d.ubicaciones and menciones and not d.cita_en and esPrincipal(d.descripcion(),
                                                                              self.convenio):
            # un convenio, contrato o acta no se da por «cita indirecta» solo porque otro documento
            # lo nombre: falta y se marca para revisar (revisión 2026-12-22, error 2)
            d.revisar.append("documento principal sin PDF propio: solo se menciona en "
                             + "; ".join(menciones[:3]) + ". Consígalo; si de verdad no existe, "
                             "ponga «Cita indirecta» en el ORIGEN a mano")
            return
        if not d.ubicaciones and menciones and not d.cita_en:
            # REGLA DE DAVID (2026-12-14): «yo trabajo con lo que me dan». Si no hay el documento
            # pero otro documento del expediente lo cita, es cita indirecta: no hay que buscarlo
            d.cita_en = menciones[0]
            return
        if not d.ubicaciones and citas:
            d.revisar.append("no tiene documento propio; solo se menciona en " + "; ".join(citas[:3]))
        elif not d.ubicaciones:
            d.revisar.append("no se encontró en las carpetas revisadas")
        elif not any(x["seguro"] for x in d.ubicaciones):
            d.revisar.append("ubicación dudosa: confirme el archivo y las hojas")


# documentos que son el centro del expediente: si faltan, faltan (no son «cita indirecta»)
_RE_PRINCIPAL = re.compile(
    r"^(?:convenio|(?:primera|segunda|tercera|cuarta|quinta)?\s*adenda|contrato|"
    r"acta\s+de\s+(?:entrega\s+)?recepcion|acta\s+de\s+fiel\s+cumplimiento|acta\s+de\s+cierre|"
    r"acta\s+de\s+inicio)", re.IGNORECASE)


def esPrincipal(nombre: str, convenio: str = "") -> bool:
    """True para el convenio, sus modificatorios y adendas, sus contratos y las actas de
    recepción, inicio o fiel cumplimiento. Con `convenio`: otro convenio («Convenio 33-PSM-2020»
    de una etapa anterior) o un contrato de un año anterior al convenio (caso 029: «Contrato
    041-GPI-PS-2021» de otro convenio, citado para explicar un saldo) no son de este expediente."""
    n = _sinTildes(nombre or "").strip()
    if not _RE_PRINCIPAL.match(n):
        return False
    if not convenio:
        return True
    from salida.extraer_documento import claveCodigo
    if re.match(r"(?i)convenio(?!\s+modificatorio)", n):
        codigos = _RE_CODIGO.findall(n.upper())
        return not codigos or any(claveCodigo(c) == claveCodigo(convenio) for c in codigos)
    if re.match(r"(?i)contrato", n):
        anio_conv = re.findall(r"(20\d\d)(?!\d)", convenio)
        anio_doc = re.findall(r"(?<!\d)(20\d\d)(?!\d)", n)
        if anio_conv and anio_doc and int(anio_doc[-1]) < int(anio_conv[-1]):
            return False
    return True


def textoPaginas(paginas: list[int] | None, total: int | None = None) -> str:
    """[0,1,2,7] -> 'pp. 1-3 y 8'; una sola -> 'p. 5'."""
    if not paginas:
        return f"{total} pp." if total and total > 1 else ""
    rangos = []
    ini = ant = None
    for p in sorted(paginas) + [None]:
        if p is not None and ant is not None and p == ant + 1:
            ant = p
            continue
        if ini is not None:
            rangos.append(f"{ini + 1}" if ini == ant else f"{ini + 1}-{ant + 1}")
        ini = ant = p
    pre = "p." if len(paginas) == 1 else "pp."
    texto = rangos[0] if len(rangos) == 1 else ", ".join(rangos[:-1]) + " y " + rangos[-1]
    return f"{pre} {texto}"


def celdaArchivo(d: DocCitado) -> str:
    if d.ubicaciones:
        partes = []
        for u in d.ubicaciones:
            pag = textoPaginas(u["paginas"], u.get("total"))
            if u["paginas"]:
                partes.append(f"{u['archivo']}, {pag}")
            else:
                partes.append(f"{u['archivo']} ({pag})" if pag else u["archivo"])
        return "; ".join(partes)
    if d.archivo_sugerido:
        return d.archivo_sugerido
    if d.cita_en:
        t = f"Cita indirecta: se cita en {d.cita_en}"
        if d.fuente is not None:
            t += f" ({d.fuente.descripcion()}"
            if d.fuente.ubicaciones:
                t += f", archivo {d.fuente.ubicaciones[0]['archivo']}"
            t += ")"
        return t
    return ""


def origenDe(d: DocCitado, reglas: dict | None = None) -> str:
    claves = []
    for u in d.ubicaciones:
        o = origenDeRuta(u["ruta"], reglas) if isinstance(u.get("ruta"), Path) else "digital"
        if o not in claves:
            claves.append(o)
    if not claves and d.cita_en:
        claves = ["indirecta"]
    if not claves:
        claves = [d.origen_sugerido] if d.origen_sugerido else [""]
    d.origen = " y ".join(ORIGENES[c] if i == 0 else ORIGENES[c][0].lower() + ORIGENES[c][1:]
                          for i, c in enumerate(claves))
    d.origen = d.origen.replace(" y físico", " y Físico").replace(" y digital", " y Digital")
    return " y ".join(claves)


# ====================================================================== 5. armar todo
@dataclass
class Indice:
    convenio: str
    datos: dict
    secciones: list[tuple[str, str, list[DocCitado]]]   # (letra, titulo, docs)
    informe: Path
    claves_origen: list[str] = field(default_factory=list)
    normativa: list[DocCitado] = field(default_factory=list)   # normas citadas: fuera de la tabla
    # frases que parecen un documento y no quedaron en ninguna fila: (numeral, frase)
    dudas: list[tuple[str, str]] = field(default_factory=list)
    # lo que usted cambió, agregó o quitó a mano en el Word del índice (se lleva de una
    # actualización a la siguiente en una hoja oculta del Excel de revisión)
    a_mano: dict = field(default_factory=dict)

    @property
    def documentos(self) -> list[DocCitado]:
        return [d for _, _, ds in self.secciones for d in ds]


CITA_ELEGIDA = "otro documento (usted lo marcó como cita en la revisión)"


def _aplicarClases(docs: list[DocCitado], convenio: str, memoria) -> dict[int, str]:
    """Lo que David eligió en la revisión (cita o clase de documento) para cada fila del índice:
    {id(doc): elegido}. La clase cambia el nombre de la fila."""
    if memoria is None or not memoria.hayDecisiones(convenio):
        return {}
    memoria.usarIndice(convenio, [d.descripcion() for d in docs])
    elegidas = {id(d): memoria.clase(convenio, d.descripcion()) for d in docs}
    nombres = {id(d): memoria.nombreDe(convenio, d.descripcion()) for d in docs}
    for d in docs:
        if elegidas[id(d)] and nombres[id(d)] != d.descripcion():
            d.nombre_elegido = nombres[id(d)]
            d.tipo = elegidas[id(d)]
    return {k: v for k, v in elegidas.items() if v}


def armarIndice(informe: str | Path, carpetas: list | None = None, config: dict | None = None,
                cache_ruta=None, avance=None, memoria=None) -> Indice:
    avance = avance or (lambda t: None)
    reglas = cargarReglas()
    avance("Leyendo el informe final…")
    parrafos, datos = leerInforme(informe)
    docs = detectarDocumentos(parrafos, datos, reglas)
    dudas = posiblesOmitidos(parrafos, docs)
    normas = [d for d in docs if d.normativa]
    docs = [d for d in docs if not d.normativa]
    elegidas = _aplicarClases(docs, datos.get("convenio") or _convenioDe(Path(informe).stem.replace("_", " ")), memoria)
    if carpetas:
        u = Ubicador(carpetas, config, cache_ruta, avance, reglas, Path(informe))
        u.convenio = datos.get("convenio", "")
        for i, d in enumerate(docs, start=1):
            avance(f"Ubicando documento {i} de {len(docs)}: {d.descripcion()[:60]}")
            if d.origen_sugerido == "propio" or elegidas.get(id(d)) == "cita":
                continue
            u.ubicar(d)
    elif docs:
        for d in docs:
            if d.origen_sugerido != "propio":
                d.revisar.append("no se buscaron archivos (no se eligieron carpetas)")
    for d in docs:      # lo que David eligió en la revisión manda sobre la regla de las citas
        if elegidas.get(id(d)) == "cita":
            d.cita_en, d.revisar = d.cita_en or CITA_ELEGIDA, []
        elif elegidas.get(id(d)) and d.cita_en and not d.ubicaciones:
            d.revisar.append(f"solo se menciona en {d.cita_en}; usted dijo que es un documento propio "
                             f"({elegidas[id(d)]}): falta su archivo")
            d.cita_en = ""
    for d in docs:
        if d.cita_en and not d.ubicaciones:
            d.fuente = _fuenteDe(d, docs)
            d.revisar = [x for x in d.revisar if "no se encontr" not in x.lower()]
    claves_origen: list[str] = []
    grupos: dict[str, list[DocCitado]] = {k: [] for k in SECCIONES}
    for d in docs:
        for c in origenDe(d, reglas).split(" y "):
            if c not in claves_origen:
                claves_origen.append(c)
        grupos[clasificar(d, datos)].append(d)
    secciones = []
    for letra, titulo in SECCIONES.items():
        ds = sorted(grupos[letra], key=lambda d: (fechaReferencia(d) or _dt.date.max, docs.index(d)))
        if ds:
            for d in ds:
                d.seccion = letra
            secciones.append((letra, titulo + _rangoAnios(ds), ds))
    orden = ["financiero", "carpeta", "digital", "gad", "propio", ""]
    claves_origen.sort(key=lambda c: orden.index(c) if c in orden else 9)
    return Indice(datos.get("convenio", ""), datos, secciones, Path(informe), claves_origen, normas, dudas)


def rutaSalida(informe: str | Path, extension: str = ".docx") -> Path:
    informe = Path(informe)
    _, datos = leerInforme(informe)
    nro = datos.get("convenio") or informe.stem
    base = informe.parent / f"{nro}{SUFIJO}{extension}"
    if not base.exists():
        return base
    i = 2
    while True:
        p = base.with_name(f"{nro}{SUFIJO}_{i}{extension}")
        if not p.exists():
            return p
        i += 1


# ====================================================================== 6. escribir
AMARILLO = "FFF2CC"
CABECERA = "D9E2F3"
COLUMNAS = [("N.º", 520), ("DOCUMENTO", 2430), ("FECHA", 1250), ("NUMERAL DEL INFORME", 1150),
            ("ARCHIVO", 2650), ("ORIGEN", 1300)]
NO_UBICADO = "No ubicado en las carpetas revisadas"


def _fechasCelda(d: DocCitado) -> str:
    if not d.fechas:
        return ""
    fs = sorted(d.fechas) if d.nombre.startswith("Registro fotográfico") else d.fechas[:1]
    return " y ".join(fechaTexto(f) for f in fs[:3])


def filas(indice: Indice) -> list[dict]:
    """Las filas del índice, numeradas, con lo que hay que revisar."""
    salida = []
    n = 0
    for letra, titulo, ds in indice.secciones:
        for d in ds:
            n += 1
            u = d.usuario
            archivo = u.get("archivo") or celdaArchivo(d) or NO_UBICADO
            revisar = list(d.revisar)
            if u.get("agregado"):
                revisar = ["fila agregada a mano en el índice anterior (se conservó)"]
            elif u:
                revisar.append("cambiado a mano en el índice anterior: se conservó lo suyo ("
                               + ", ".join(k for k in ("documento", "fecha", "archivo", "origen") if k in u) + ")")
            if u.get("agregado") or u.get("fecha"):
                pass
            elif not d.fechas and d.origen_sugerido != "propio":
                revisar.append("sin fecha en el informe")
            elif d.fecha_del_documento:
                revisar.append("fecha leída del documento (el informe no la da)")
            salida.append({
                "n": n, "seccion": f"{letra}. {titulo}", "documento": u.get("documento") or d.descripcion(),
                "fecha": u.get("fecha") or _fechasCelda(d), "numerales": "; ".join(d.numerales) or u.get("numerales", ""),
                "archivo": archivo, "origen": u.get("origen") or d.origen, "revisar": "; ".join(revisar),
                "ubicado": "; ".join(f"{u['archivo']}: {u['nota']}" for u in d.ubicaciones)
                + ("; OTRAS COPIAS (no se usan): " + "; ".join(
                    f"{u['archivo']}" + (f", {textoPaginas(u['paginas'])}" if u["paginas"] else "")
                    + ("" if u["seguro"] else " (dudosa)") for u in d.otras_copias)
                   if d.otras_copias else ""),
                "texto": next((m.frase for m in d.menciones if m.frase), "")[:600],
                "rutas": "; ".join(str(u["ruta"]) for u in d.ubicaciones),
                "dudoso_archivo": not u.get("archivo") and (
                    archivo == NO_UBICADO or any("dudosa" in r or "no se" in r for r in d.revisar)),
                "dudosa_fecha": not (u.get("fecha") or u.get("agregado")) and (
                    (not d.fechas and d.origen_sugerido != "propio") or d.fecha_del_documento),
                "doc": d,
            })
    return salida


def _celda(celda, texto: str, negrita=False, centro=False, relleno: str | None = None, tam=8):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    celda.text = ""
    p = celda.paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    if centro:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(texto)
    r.font.name = "Century Gothic"
    r.font.size = Pt(tam)
    r.bold = negrita
    rpr = r._element.get_or_add_rPr()
    fuentes = rpr.find(qn("w:rFonts"))
    if fuentes is None:
        fuentes = OxmlElement("w:rFonts")
        rpr.insert(0, fuentes)
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        fuentes.set(qn(a), "Century Gothic")
    tcpr = celda._tc.get_or_add_tcPr()
    va = OxmlElement("w:vAlign")
    va.set(qn("w:val"), "center")
    tcpr.append(va)
    if relleno:
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), relleno)
        tcpr.append(shd)


def _parrafo(doc, partes, estilo=None, centro=False, tam=9, antes=0, despues=6, sangria=True):
    """partes: [(texto, negrita)]"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    p = doc.add_paragraph()
    if estilo:
        try:
            p.style = doc.styles[estilo]
        except KeyError:
            pass
        # que el titulo no herede la numeracion automatica del informe
        ppr = p._p.get_or_add_pPr()
        num = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl")
        ilvl.set(qn("w:val"), "0")
        nid = OxmlElement("w:numId")
        nid.set(qn("w:val"), "0")
        num.append(ilvl)
        num.append(nid)
        ppr.append(num)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centro else WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(antes)
    p.paragraph_format.space_after = Pt(despues)
    if sangria and not centro:
        p.paragraph_format.left_indent = Pt(18)
    for texto, negrita in partes:
        r = p.add_run(texto)
        r.font.name = "Century Gothic"
        r.font.size = Pt(tam)
        r.bold = negrita
        rpr = r._element.get_or_add_rPr()
        fuentes = rpr.find(qn("w:rFonts"))
        if fuentes is None:
            fuentes = OxmlElement("w:rFonts")
            rpr.insert(0, fuentes)
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            fuentes.set(qn(a), "Century Gothic")
    return p


def _tabla(doc, filas_: list[dict]):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Twips
    t = doc.add_table(rows=1, cols=len(COLUMNAS))
    tblpr = t._tbl.tblPr
    bordes = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{lado}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "8EAADB")
        bordes.append(b)
    tblpr.append(bordes)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblpr.append(jc)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    t.autofit = False
    for gc, (_, ancho) in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), COLUMNAS):
        gc.set(qn("w:w"), str(ancho))
    tblw = tblpr.find(qn("w:tblW"))
    if tblw is None:
        tblw = OxmlElement("w:tblW")
        tblpr.append(tblw)
    tblw.set(qn("w:w"), str(sum(a for _, a in COLUMNAS)))
    tblw.set(qn("w:type"), "dxa")
    for i, (nombre, ancho) in enumerate(COLUMNAS):
        c = t.rows[0].cells[i]
        c.width = Twips(ancho)
        _celda(c, nombre, negrita=True, centro=True, relleno=CABECERA)
    trpr = t.rows[0]._tr.get_or_add_trPr()
    for etiqueta in ("w:tblHeader", "w:cantSplit"):
        trpr.append(OxmlElement(etiqueta))
    for f in filas_:
        fila = t.add_row()
        fila._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        valores = [str(f["n"]), f["documento"], f["fecha"] or "—", f["numerales"] or "—", f["archivo"], f["origen"]]
        for i, v in enumerate(valores):
            c = fila.cells[i]
            c.width = Twips(COLUMNAS[i][1])
            amarillo = (i == 4 and f["dudoso_archivo"]) or (i == 2 and f["dudosa_fecha"]) or \
                       (i == 5 and f["origen"].startswith("Por confirmar"))
            _celda(c, v, centro=i in (0, 2, 3), relleno=AMARILLO if amarillo else None)
    return t


def _limpiarCuerpo(doc) -> None:
    """Deja solo el encabezado, pie, estilos y márgenes del informe."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml.ns import qn
    cuerpo = doc.element.body
    for el in list(cuerpo):
        if el.tag != qn("w:sectPr"):
            cuerpo.remove(el)
    # las fotos del informe ya no se usan: fuera del archivo
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype in (RT.IMAGE, RT.CHART, RT.OLE_OBJECT, RT.PACKAGE, RT.HYPERLINK, RT.DIAGRAM_DATA,
                           RT.DIAGRAM_LAYOUT, RT.DIAGRAM_QUICK_STYLE, RT.DIAGRAM_COLORS):
            del doc.part.rels[rid]
    # secciones extra (orientacion distinta) no hacen falta: se queda la ultima


def textoNorma(d: DocCitado) -> str:
    n = d.numerales
    return d.descripcion() + (f" (numeral {', '.join(n)})" if n else "")


def escribirDocx(indice: Indice, ruta: str | Path, hoy: _dt.date | None = None) -> Path:
    import docx
    ruta = Path(ruta)
    hoy = hoy or _dt.date.today()
    doc = docx.Document(str(indice.informe))
    _limpiarCuerpo(doc)
    datos = indice.datos
    conv = indice.convenio
    benef = datos.get("beneficiario", "")
    titulo_informe = "INFORME TÉCNICO ECONÓMICO DE LIQUIDACIÓN Y CIERRE"
    for t in datos.get("titulo", []):
        if "INFORME" in t.upper():
            titulo_informe = re.split(r"\s+DEL\s+CONVENIO", t.strip().upper())[0]
            break
    _parrafo(doc, [("ÍNDICE DE DOCUMENTOS DE RESPALDO", True)], estilo="Heading 1", centro=True, tam=11,
             despues=0)
    _parrafo(doc, [(f"{titulo_informe} – CONVENIO NRO. {conv}" + (f" ({benef.upper()})" if benef else ""),
                    True)], estilo="Heading 1", centro=True, tam=11, despues=10)
    fs = filas(indice)
    intro = [(f"El presente índice relaciona los documentos que sustentan el "
              f"{titulo_informe.lower()} del Convenio Nro. {conv}, con el numeral del informe en el que se "
              "citan, el archivo y las páginas donde se encuentran, y su origen. ", False)]
    for c in indice.claves_origen:
        intro.append((ORIGENES[c] + ":", True))
        intro.append((" " + DEFINICION_ORIGEN[c] + " ", False))
    _parrafo(doc, intro, despues=8)
    for letra, titulo, ds in indice.secciones:
        _parrafo(doc, [(f"{letra}. {titulo}", True)], estilo="Heading 2", tam=10, antes=6, despues=6)
        _tabla(doc, [f for f in fs if f["doc"] in ds])
        _parrafo(doc, [("", False)], despues=0)
    if indice.normativa:
        _parrafo(doc, [("Normativa citada en el informe ", True),
                       ("(no es documento de respaldo del expediente; no se busca ni se adjunta): "
                        + "; ".join(textoNorma(d) for d in indice.normativa) + ".", False)],
                 tam=8, despues=6)
    # nota y resumen
    total = len(fs)
    ubicados = sum(1 for f in fs if f["doc"].ubicaciones)
    propios = sum(1 for f in fs if f["doc"].origen_sugerido == "propio")
    por_rev = [str(f["n"]) for f in fs if f["revisar"]]
    version = re.search(r"(?i)\bv(\d{1,3})\b", indice.informe.stem)
    nota = (f"Nota: {total} documentos en total. Los numerales remiten al {titulo_informe.lower()}"
            + (f" (v{version.group(1)})" if version else "") + ". "
            "Las páginas corresponden a los archivos indicados en la columna ARCHIVO. ")
    if any(f["doc"].ubicaciones for f in fs):
        nota += f"El programa ubicó {ubicados} documento(s) en las carpetas del convenio"
        nota += f" y {propios} son registros propios del técnico. " if propios else ". "
    nota += ("Ningún documento marcado como Digital (Dir. Financiera) se entrega en original, porque la fuente "
             "es el expediente digital de esa Dirección. " if "financiero" in indice.claves_origen else "")
    _parrafo(doc, [(nota, False)], tam=8, despues=4)
    if por_rev:
        _parrafo(doc, [("Para revisar antes de entregar (celdas en amarillo): ", True),
                       (f"documentos {', '.join(por_rev)}. Complete el archivo, las páginas o la fecha, o "
                        "márquelos como físicos en la columna ORIGEN, y borre esta nota.", False)],
                 tam=8, despues=10)
    elaborado = datos.get("elaborado") or []
    if elaborado:
        for linea in elaborado:
            if re.match(r"(?i)fecha de elaboraci", linea):
                linea = f"Fecha de elaboración: {hoy.strftime('%d/%m/%Y')}"
            _parrafo(doc, [(linea, False)], tam=8, despues=0, sangria=False)
        if not any(re.match(r"(?i)fecha de elaboraci", x) for x in elaborado):
            _parrafo(doc, [(f"Fecha de elaboración: {hoy.strftime('%d/%m/%Y')}", False)], tam=8, despues=0,
                     sangria=False)
    else:
        _parrafo(doc, [(f"Fecha de elaboración: {hoy.strftime('%d/%m/%Y')}", False)], tam=8, despues=0)
    try:
        doc.core_properties.title = f"Índice de documentos de respaldo {conv}"
    except Exception:
        pass
    tmp = ruta.with_name(ruta.stem + ".~tmp.docx")
    doc.save(str(tmp))
    tmp.replace(ruta)
    return ruta


def escribirExcel(indice: Indice, ruta: str | Path) -> Path:
    """Mismo índice en Excel, con columnas de revisión (cómo se ubicó, texto del informe, ruta)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    ruta = Path(ruta)
    wb = Workbook()
    ws = wb.active
    ws.title = "INDICE"
    cab = ["N.º", "SECCIÓN", "DOCUMENTO", "FECHA", "NUMERAL DEL INFORME", "ARCHIVO", "ORIGEN", "REVISAR",
           "CÓMO SE UBICÓ", "LO QUE DICE EL INFORME", "RUTA COMPLETA"]
    anchos = [6, 26, 48, 14, 18, 48, 22, 30, 50, 70, 60]
    ws.append(cab)
    fino = Side(style="thin", color="8EAADB")
    for c, w in zip(ws[1], anchos):
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=CABECERA)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    amarillo = PatternFill("solid", fgColor=AMARILLO)
    for f in filas(indice):
        ws.append([f["n"], f["seccion"], f["documento"], f["fecha"], f["numerales"], f["archivo"], f["origen"],
                   f["revisar"], f["ubicado"], f["texto"], f["rutas"]])
        fila = ws[ws.max_row]
        for c in fila:
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.border = Border(top=fino, bottom=fino, left=fino, right=fino)
        if f["dudoso_archivo"]:
            fila[5].fill = amarillo
        if f["dudosa_fecha"]:
            fila[3].fill = amarillo
        if f["revisar"]:
            fila[7].fill = amarillo
    for d in indice.normativa:
        ws.append(["—", "Normativa citada (no se adjunta)", d.descripcion(), _fechasCelda(d),
                   "; ".join(d.numerales), "No se adjunta: es normativa, no documento del expediente",
                   "", "", "", next((m.frase for m in d.menciones if m.frase), "")[:600], ""])
        for c in ws[ws.max_row]:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    if indice.dudas:   # lo que parece un documento y no tiene fila: para revisar a mano
        wr = wb.create_sheet("REVISAR - SIN FILA")
        wr.append(["NUMERAL DEL INFORME", "FRASE QUE PARECE UN DOCUMENTO (no está en el índice)"])
        for c in wr[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=CABECERA)
        wr.column_dimensions["A"].width = 20
        wr.column_dimensions["B"].width = 120
        for numeral, frase in indice.dudas:
            wr.append([numeral, frase[:1000]])
            for c in wr[wr.max_row]:
                c.alignment = Alignment(vertical="top", wrap_text=True)
                c.fill = amarillo
    if any(indice.a_mano.get(k) for k in ("cambiados", "agregados", "quitados")):
        oculta = wb.create_sheet(HOJA_A_MANO)
        oculta.sheet_state = "hidden"
        texto = json.dumps(indice.a_mano, ensure_ascii=False)
        for i in range(0, len(texto), 30000):
            oculta.append([texto[i:i + 30000]])
    tmp = ruta.with_name(ruta.stem + ".~tmp.xlsx")
    wb.save(str(tmp))
    tmp.replace(ruta)
    return ruta


# ====================================================================== 7. actualizar el que ya hay
# David (2026-12-30): «para crear el índice desde informe generalmente crea un nuevo archivo, no
# actualiza el que se tenía; eso no quisiera que pase». Ahora se ACTUALIZA el índice del convenio
# (el elegido en la pantalla, o el más nuevo junto al informe); el anterior va a la Papelera (o a
# _REEMPLAZADOS_…) y lo que usted cambió a mano en su Word se conserva.
def _norm(t: str) -> str:
    t = "".join(c for c in unicodedata.normalize("NFD", t or "") if unicodedata.category(c) != "Mn")
    return " ".join(t.lower().split())


def _esIndiceDe(ruta: Path, nro: str) -> bool:
    if ruta.suffix.lower() != ".docx" or not ruta.is_file():
        return False
    nombre = _norm(ruta.stem).replace(" ", "_")
    if not re.search(r"indice", nombre):
        return False
    if not nro:
        return True
    from salida.estado_convenio import numeroConvenio
    otro = numeroConvenio(ruta)
    return not otro or otro.upper().lstrip("0") == nro.upper().lstrip("0")


def indiceExistente(informe: str | Path, elegido: str | Path | None = None, nro: str | None = None) -> Path | None:
    """El índice que ya tiene este convenio: el elegido en la pantalla (si es un índice .docx del
    mismo convenio) o el más nuevo de «<NRO>_INDICE_DOCUMENTOS_RESPALDO(_n).docx» junto al informe."""
    informe = Path(informe)
    if nro is None:
        _, datos = leerInforme(informe)
        nro = datos.get("convenio") or ""
    if elegido:
        e = Path(elegido)
        if _esIndiceDe(e, nro) and not e.name.endswith("_revision.xlsx"):
            return e
    base = nro or informe.stem
    rx = re.compile(re.escape(f"{base}{SUFIJO}") + r"(?:_\d+)?\.docx$", re.IGNORECASE)
    try:
        hay = [p for p in informe.parent.iterdir() if rx.match(p.name) and p.is_file()]
    except OSError:
        hay = []
    return max(hay, key=lambda p: p.stat().st_mtime) if hay else None


def _filasDocxIndice(ruta: Path) -> list[dict]:
    """Filas del Word del índice: {n, seccion, documento, fecha, numerales, archivo, origen}."""
    from salida.entrega import _filasDocx
    salida, seccion, cols = [], "", None
    for tipo, dato in _filasDocx(ruta):
        if tipo == "p":
            if cols is None and re.match(r"^[A-Z]\.\s", dato):
                seccion = dato
            continue
        if tipo == "fin_tabla":
            cols = None
            continue
        cab = [_norm(x) for x in dato]
        if cols is None:
            if "archivo" in cab and "documento" in cab:
                cols = {k: cab.index(k) for k in ("documento", "fecha", "archivo", "origen") if k in cab}
                cols["n"] = 0
                cols["numerales"] = next((i for i, x in enumerate(cab) if x.startswith("numeral")), None)
            continue

        def c(k):
            i = cols.get(k)
            v = dato[i].strip() if i is not None and i < len(dato) else ""
            return "" if v in ("—", "-") else v
        if not (c("documento") or c("archivo")):
            continue
        salida.append({"n": c("n"), "seccion": seccion, "documento": c("documento"), "fecha": c("fecha"),
                       "numerales": c("numerales"), "archivo": c("archivo"), "origen": c("origen")})
    return salida


def _filasXlsxRevision(ruta: Path) -> list[dict]:
    """Lo que el programa escribió la vez pasada (el Excel de revisión)."""
    from openpyxl import load_workbook
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        ws = wb["INDICE"] if "INDICE" in wb.sheetnames else wb.worksheets[0]
        filas_ = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not filas_:
        return []
    cab = [_norm(str(x or "")) for x in filas_[0]]
    i = {k: (cab.index(k) if k in cab else None) for k in ("documento", "fecha", "archivo", "origen", "seccion")}
    i["n"] = 0
    salida = []
    for f in filas_[1:]:
        def c(k):
            j = i.get(k)
            v = f[j] if j is not None and j < len(f) else ""
            return " ".join(str(v or "").split())
        if c("n") in ("—", "") or c("seccion").startswith("Normativa"):
            continue
        salida.append({"n": c("n"), "seccion": c("seccion"), "documento": c("documento"), "fecha": c("fecha"),
                       "archivo": c("archivo"), "origen": c("origen")})
    return salida


def cambiosDelUsuario(docx: str | Path, xlsx: str | Path | None = None) -> dict:
    """Compara el Word del índice anterior con lo que escribió el programa (su Excel de revisión):
    {"cambiados": {documento original: {campo: valor suyo}}, "agregados": [fila], "quitados": [documento]}.
    Sin el Excel no se puede saber qué cambió usted: no se toca nada."""
    docx = Path(docx)
    xlsx = Path(xlsx) if xlsx else docx.with_name(docx.stem + "_revision.xlsx")
    vacio = {"cambiados": {}, "agregados": [], "quitados": []}
    if not (docx.is_file() and xlsx.is_file()):
        return vacio
    try:
        suyas, nuestras = _filasDocxIndice(docx), _filasXlsxRevision(xlsx)
    except Exception:
        return vacio
    if not suyas:
        return vacio
    libres = list(nuestras)
    pares = []
    for f in suyas:   # 1.º el mismo documento; 2.º el mismo N.º
        k = next((g for g in libres if _norm(g["documento"]) == _norm(f["documento"])), None)
        if k is not None:
            libres.remove(k)
        pares.append([f, k])
    for par in pares:
        if par[1] is None:
            k = next((g for g in libres if g["n"] and g["n"] == par[0]["n"]), None)
            if k is not None:
                libres.remove(k)
                par[1] = k
    nuevos = {"cambiados": {}, "agregados": [], "quitados": [_norm(g["documento"]) for g in libres if g["documento"]]}
    for f, g in pares:
        if g is None:
            nuevos["agregados"].append(f)
            continue
        cambio = {}
        for campo in ("documento", "fecha", "archivo", "origen"):
            if _norm(f[campo]) != _norm(g[campo]) and f[campo]:
                cambio[campo] = f[campo]
        if cambio:
            nuevos["cambiados"][_norm(g["documento"])] = cambio
    return _sumarCambios(_leerAMano(xlsx), nuevos)


HOJA_A_MANO = "_a_mano"


def _leerAMano(xlsx: Path) -> dict:
    """Lo hecho a mano en las veces anteriores (hoja oculta del Excel de revisión)."""
    vacio = {"cambiados": {}, "agregados": [], "quitados": []}
    try:
        from openpyxl import load_workbook
        wb = load_workbook(xlsx, read_only=True)
        try:
            if HOJA_A_MANO not in wb.sheetnames:
                return vacio
            texto = "".join(str(v) for (v,) in wb[HOJA_A_MANO].iter_rows(min_col=1, max_col=1, values_only=True)
                            if v)
        finally:
            wb.close()
        d = json.loads(texto)
        return {k: d.get(k) or type(vacio[k])() for k in vacio}
    except Exception:
        return vacio


def _sumarCambios(base: dict, nuevos: dict) -> dict:
    """Junta lo de antes con lo nuevo. Lo nuevo se compara con el Excel de la vez pasada, que ya
    tenía lo suyo: por eso un cambio sobre una fila que usted agregó se anota en esa fila, y un
    documento que usted renombró se sigue reconociendo por su nombre original."""
    out = {"cambiados": {k: dict(v) for k, v in base["cambiados"].items()},
           "agregados": [dict(f) for f in base["agregados"]], "quitados": list(base["quitados"])}
    original = {_norm(v["documento"]): k for k, v in out["cambiados"].items() if v.get("documento")}
    agregado = {_norm(f["documento"]): f for f in out["agregados"]}
    for k, cambio in nuevos["cambiados"].items():
        if k in agregado:
            agregado[k].update(cambio)
        else:
            out["cambiados"].setdefault(original.get(k, k), {}).update(cambio)
    for q in nuevos["quitados"]:
        if q in agregado:
            out["agregados"].remove(agregado.pop(q))
        elif original.get(q, q) not in out["quitados"]:
            out["quitados"].append(original.get(q, q))
            out["cambiados"].pop(original.get(q, q), None)
    for f in nuevos["agregados"]:
        if _norm(f["documento"]) not in agregado:
            out["agregados"].append(f)
            agregado[_norm(f["documento"])] = f
    return out


def aplicarCambiosDelUsuario(indice: Indice, cambios: dict) -> dict:
    """Pone en el índice nuevo lo que usted cambió, agregó o quitó a mano en el anterior."""
    usados = {"cambiados": 0, "agregados": 0, "quitados": 0}
    quitados = set(cambios.get("quitados") or [])
    cambiados = cambios.get("cambiados") or {}
    nuevas = []
    for letra, titulo, ds in indice.secciones:
        quedan = []
        for d in ds:
            k = _norm(d.descripcion())
            if k in quitados:
                usados["quitados"] += 1
                continue
            if k in cambiados:
                d.usuario = dict(cambiados[k])
                usados["cambiados"] += 1
            quedan.append(d)
        nuevas.append((letra, titulo, quedan))
    indice.secciones = nuevas
    ya = {_norm(d.descripcion()) for d in indice.documentos}
    for f in cambios.get("agregados") or []:
        if _norm(f["documento"]) in ya:
            continue   # el programa ahora también lo encontró
        letra = (f.get("seccion") or "")[:1].upper()
        destino = next((ds for l, _, ds in indice.secciones if l == letra), None)
        if destino is None:
            if not indice.secciones:
                continue
            destino = indice.secciones[-1][2]
        d = DocCitado(tipo="", codigo="", nombre=f["documento"] or f["archivo"], clave="mano:" + _norm(f["documento"]))
        d.usuario = {"agregado": True, **{k: f[k] for k in ("documento", "fecha", "archivo", "origen", "numerales")
                                          if f.get(k)}}
        destino.append(d)
        usados["agregados"] += 1
    return usados


def _retirarAnterior(rutas: list[Path]) -> str:
    """El índice anterior (y su Excel) a la Papelera o a _REEMPLAZADOS_<nombre>\\<fecha>."""
    from salida.actualizar_carpeta import _retirar
    momento = _dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
    donde = ""
    for p in rutas:
        if p.exists():
            donde = _retirar(p, p.with_suffix(""), momento)
    return donde


def crearIndice(informe: str | Path, carpetas: list | None = None, destino: str | Path | None = None,
                config: dict | None = None, cache_ruta=None, avance=None, memoria=None,
                actualizar: str | Path | None = None, nuevo: bool = False) -> dict:
    """Lo que usa la pantalla: arma el índice y guarda el .docx (y el Excel de revisión) junto
    al informe, o en `destino`. Si el convenio ya tiene índice (`actualizar`, o el más nuevo junto
    al informe) se ACTUALIZA ese mismo archivo, conservando lo cambiado a mano; nuevo=True arma
    uno aparte (_2, _3…) como antes."""
    avance = avance or (lambda t: None)
    indice = armarIndice(informe, carpetas, config, cache_ruta, avance, memoria)
    if not indice.documentos:
        raise ValueError("No se encontraron documentos citados en el informe. ¿Es el informe final (.docx)?")
    anterior = None
    if destino:
        ruta = Path(destino)
        anterior = ruta if ruta.exists() else None
    elif not nuevo:
        anterior = indiceExistente(informe, actualizar, indice.convenio or None)
        ruta = anterior or rutaSalida(informe)
    else:
        ruta = rutaSalida(informe)
    usados, aviso, retirado = {"cambiados": 0, "agregados": 0, "quitados": 0}, "", ""
    xlsx_final = ruta.with_name(ruta.stem + "_revision.xlsx")
    if anterior is not None:
        avance("Revisando lo que usted cambió a mano en el índice anterior…")
        indice.a_mano = cambiosDelUsuario(anterior, xlsx_final)
        usados = aplicarCambiosDelUsuario(indice, indice.a_mano)
    avance("Escribiendo el índice…")
    if anterior is None:
        escribirDocx(indice, ruta)
        xlsx = escribirExcel(indice, xlsx_final)
    else:
        # se escribe aparte y recién al final se cambia por el anterior: si algo falla, el
        # anterior queda como estaba
        tmp = ruta.with_name(".~nuevo_" + ruta.name)
        tmp_x = ruta.with_name(".~nuevo_" + xlsx_final.name)
        escribirDocx(indice, tmp)
        escribirExcel(indice, tmp_x)
        try:
            retirado = _retirarAnterior([ruta, xlsx_final])
            tmp.replace(ruta)
            tmp_x.replace(xlsx_final)
            xlsx = xlsx_final
        except OSError:
            # abierto en Word o Excel: no se puede cambiar; queda uno nuevo al lado
            otra = rutaSalida(informe) if ruta.exists() else ruta
            tmp.replace(otra)
            xlsx = otra.with_name(otra.stem + "_revision.xlsx")
            tmp_x.replace(xlsx)
            aviso = (f"El índice anterior «{ruta.name}» está abierto (en Word o Excel) y no se pudo "
                     f"actualizar: el nuevo quedó como «{otra.name}». Cierre el anterior y vuelva a crear "
                     "el índice para que quede en un solo archivo.")
            ruta, retirado = otra, ""
    fs = filas(indice)
    return {"docx": ruta, "xlsx": xlsx, "documentos": len(fs),
            "ubicados": sum(1 for f in fs if f["doc"].ubicaciones),
            "revisar": sum(1 for f in fs if f["revisar"]), "convenio": indice.convenio, "filas": fs,
            "sin_fila": list(indice.dudas), "actualizado": anterior is not None and not aviso,
            "retirado": retirado, "aviso": aviso, "a_mano": usados}
