"""Paquete para el informe de cierre (pantalla 8).

Objetivo: AHORRAR TOKENS. En vez de mandar a Claude los PDF escaneados (cada pagina
viaja como imagen), el programa hace aqui, gratis, la parte mecanica:

1. lee el texto de cada pagina (texto del PDF o OCR con Tesseract, con cache),
2. quita las paginas repetidas y separa los documentos (mismas piezas del lote),
3. detecta tipo, numero, fecha, montos y codigos de cada documento,
4. marca un checklist preliminar A01-A13 (esta / solo citado / no hallado),
5. arma un texto compacto: indice + montos + linea de tiempo + el texto limpio de los
   documentos clave (completo) y solo lo esencial de planillas, facturas, etc.

Salida en <carpeta>_PAQUETE_CIERRE\\:
  PAQUETE_PARA_CLAUDE.md (o _parte_1, _parte_2... si es muy grande) -> se manda a Claude
  TEXTO_COMPLETO.md -> todo el texto, por si Claude pide una pagina omitida
  INDICE_CARPETA.xlsx -> indice, checklist, montos y linea de tiempo para revisar a mano
Los PDF nunca se modifican. Las reglas estan en config/reglas/paquete_cierre.json.
"""
from __future__ import annotations

import datetime as _dt
import json
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from utilidades.comunes import resolver_ruta

SUFIJO_CARPETA = "_PAQUETE_CIERRE"
NOMBRE_PAQUETE = "PAQUETE_PARA_CLAUDE"
NOMBRE_COMPLETO = "TEXTO_COMPLETO.md"
NOMBRE_INDICE = "INDICE_CARPETA.xlsx"

COMPLETO, RESUMIDO, COPIA = "completo", "resumido", "copia"

_MESES = ["", "ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
_NUM = r"\d{1,3}(?:[.,\s]\d{3})+(?:[.,]\d{1,2})?|\d+[.,]\d{2}\b|\d{4,}"
_MONEDA = re.compile(r"(?i)(?:usd|us\s?\$|\$)\s*(" + _NUM + r")|(" + _NUM + r")\s*(?:usd|d[oó]lares)\b")
_DECIMAL = re.compile(r"(?<![\d.,/-])(\d{1,3}(?:[.,]\d{3})+[.,]\d{2}|\d{1,3}[.,]\d{2})(?![\d.,/-])")
_RUC = re.compile(r"\b\d{10}001\b")
_CONVENIO_NRO = re.compile(r"\b\d{1,4}-(?:[A-Z]{2,6}-){1,3}20\d\d\b")


def cargarReglas(nombre: str = "paquete_cierre.json") -> dict:
    with open(resolver_ruta("config/reglas") / nombre, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


# ====================================================================== utilidades
def sinTildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn")


def valorMonto(crudo: str) -> float | None:
    """'15.395,44' / '15,395.44' / '231 000,00' / '1500' -> float."""
    s = crudo.strip().replace(" ", "")
    if not s:
        return None
    ult = max(s.rfind("."), s.rfind(","))
    if ult >= 0 and len(s) - ult - 1 in (1, 2):      # separador decimal
        entero, dec = s[:ult], s[ult + 1:]
        entero = re.sub(r"[.,]", "", entero)
        s = f"{entero}.{dec}"
    else:
        s = re.sub(r"[.,]", "", s)
    try:
        v = float(s)
    except ValueError:
        return None
    return v


def textoMonto(v: float) -> str:
    """231000.0 -> '231.000,00' (formato de los informes)."""
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fechaCorta(iso: str | None) -> str:
    if not iso:
        return ""
    try:
        d = _dt.date.fromisoformat(iso)
    except ValueError:
        return iso
    return f"{d.day:02d}/{d.month:02d}/{d.year}"


def rangos(numeros: list[int]) -> str:
    """[1,2,3,5] -> '1-3, 5' (numeros ya en 1-based)."""
    partes, ini, ant = [], None, None
    for n in numeros:
        if ini is None:
            ini = ant = n
        elif n == ant + 1:
            ant = n
        else:
            partes.append(str(ini) if ini == ant else f"{ini}-{ant}")
            ini = ant = n
    if ini is not None:
        partes.append(str(ini) if ini == ant else f"{ini}-{ant}")
    return ", ".join(partes)


def limpiarLinea(linea: str) -> str:
    linea = re.sub(r"[ \t]+", " ", linea).strip(" |_~-=.·•\t")
    return linea


def esBasura(linea: str) -> bool:
    """Lineas de OCR sin contenido: rayas, sellos, firmas, ruido."""
    if len(linea) < 3:
        return True
    if sum(ch.isalnum() for ch in linea) / len(linea) < 0.5:
        return True
    tiene_digito = bool(re.search(r"\d", linea))
    fichas = linea.split()
    buenas = [f for f in fichas
              if re.fullmatch(r"[\W_]*[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]{3,}[\W_]*", f)
              and re.search(r"[aeiouáéíóúAEIOUÁÉÍÓÚ]", f)]
    if not tiene_digito and len(buenas) < 2 and len(linea) < 14:
        return True
    return len(fichas) >= 4 and len(buenas) / len(fichas) < 0.35 and not tiene_digito


# ====================================================================== modelo
@dataclass
class Monto:
    valor: float
    linea: str
    pagina: int            # 1-based dentro de su PDF
    con_moneda: bool


@dataclass
class DocPaquete:
    id: str
    pdf: str
    paginas: list[int]                 # 0-based en su PDF
    tipo: str
    numero: str
    fecha: str                         # ISO o ""
    textos: list[str]                  # texto crudo por pagina (mismo orden que paginas)
    confianzas: list[float]
    montos: list[Monto] = field(default_factory=list)
    codigos: list[str] = field(default_factory=list)
    detalle: str = COMPLETO
    copia_de: str = ""
    paginas_incluidas: list[int] = field(default_factory=list)
    notas: list[str] = field(default_factory=list)

    @property
    def pags(self) -> str:
        return rangos([p + 1 for p in self.paginas])

    def titulo(self) -> str:
        t = self.tipo or "Documento"
        if self.numero:
            t += f" Nro. {self.numero}"
        if self.fecha:
            t += f" ({fechaCorta(self.fecha)})"
        return t


# ====================================================================== lectura
def motivoError(pdf: Path, e: Exception) -> str:
    """Explicacion corta de por que no se pudo leer un PDF (vacio, danado, sin permiso...)."""
    try:
        if pdf.stat().st_size == 0:
            return "archivo vacío (0 bytes)"
    except OSError:
        return "no se pudo abrir (¿se movió o no hay permiso?)"
    if isinstance(e, PermissionError):
        return "sin permiso o abierto en otro programa"
    texto = str(e) or type(e).__name__
    return "PDF dañado o no se pudo leer: " + (texto if len(texto) <= 120 else texto[:117] + "…")


def _leerPdf(pdf: Path, config: dict, cache, avance, cancelado, etiqueta: str, progreso=None):
    from salida.escaneado import textoPaginas
    return textoPaginas(pdf, config, cache, avance=avance, cancelado=cancelado, etiqueta=etiqueta,
                        progreso=progreso)


def separarDocumentos(textos: list[str], confs: list[float], reglas_orden: dict | None = None
                      ) -> tuple[list, list[dict]]:
    """Repetidas (confianza alta) fuera + separacion + orden: mismas piezas del lote."""
    from segmentacion.ordenador import (calcularHuellas, cargarReglasOrden, detectarRepetidas,
                                        reordenarDocumentos)
    from segmentacion.segmentador import Segmentador
    seg = Segmentador()
    reglas_orden = reglas_orden or cargarReglasOrden()
    huellas = calcularHuellas(textos, seg, reglas_orden)
    repetidas = detectarRepetidas(huellas, reglas_orden)
    quitar = {r.pagina: r for r in repetidas if r.confianza == "alta"}
    baja = {i for i, c in enumerate(confs) if c and c < 60}
    documentos, _ = seg.segmentar(textos, baja, set(quitar))
    reordenarDocumentos(documentos, huellas, reglas_orden)
    quitadas = [{"pagina": r.pagina, "igual_a": r.igual_a, "similitud": r.similitud}
                for r in quitar.values()]
    return documentos, quitadas


def detectarMontos(textos: list[str], paginas: list[int], reglas: dict) -> list[Monto]:
    clave = re.compile(reglas["palabras_monto"])
    salida, vistos = [], set()
    for texto, pag in zip(textos, paginas):
        for linea in (texto or "").splitlines():
            linea = limpiarLinea(linea)
            if not linea:
                continue
            encontrados = []
            for m in _MONEDA.finditer(linea):
                encontrados.append((m.group(1) or m.group(2), True))
            if not encontrados and clave.search(linea):
                for m in _DECIMAL.finditer(linea):
                    encontrados.append((m.group(1), False))
            for crudo, moneda in encontrados:
                v = valorMonto(crudo)
                if v is None or v < 1 or (not moneda and v < 10) or v > 50_000_000:
                    continue
                if 1900 <= v <= 2100 and float(v).is_integer():   # anios
                    continue
                k = (round(v, 2), pag)
                if k in vistos:
                    continue
                vistos.add(k)
                salida.append(Monto(v, linea[:160], pag + 1, moneda))
    return salida


def detectarCodigos(textos: list[str], reglas: dict) -> list[str]:
    patron = re.compile(reglas["codigos"])
    vistos: dict[str, None] = {}
    for t in textos:
        for m in patron.finditer(t or ""):
            vistos.setdefault(m.group(0).strip("-"), None)
        for m in _RUC.finditer(t or ""):
            vistos.setdefault("RUC " + m.group(0), None)
    return list(vistos)[:25]


def adivinarConvenio(textos: list[str], nombres: list[str]) -> str:
    for n in nombres:
        m = _CONVENIO_NRO.search(n.upper())
        if m:
            return m.group(0)
    cuenta: dict[str, int] = {}
    for t in textos:
        for m in re.finditer(r"(?i)convenio\s+(?:nro\.?|n[°ºo]\.?|no\.?|n[uú]mero)?\s*(" +
                             _CONVENIO_NRO.pattern + ")", t or ""):
            cuenta[m.group(1).upper()] = cuenta.get(m.group(1).upper(), 0) + 1
    return max(cuenta, key=cuenta.get) if cuenta else ""


def _palabras(texto: str) -> frozenset:
    return frozenset(w for w in re.findall(r"[a-z0-9]{3,}", sinTildes(texto.lower())))


# ====================================================================== seleccion y limpieza
def elegirPaginas(d: DocPaquete, reglas: dict) -> None:
    n = len(d.paginas)
    tope = reglas["maximo_paginas_completas_por_tipo"].get(d.tipo, reglas["maximo_paginas_completas"])
    if d.tipo in reglas["tipos_completos"] and n <= tope:
        d.detalle, d.paginas_incluidas = COMPLETO, list(range(n))
        return
    ini, fin = int(reglas["resumen_paginas_inicio"]), int(reglas["resumen_paginas_final"])
    if d.tipo in reglas["tipos_completos"]:
        ini = max(ini, tope - fin)
    if n <= ini + fin:
        d.detalle, d.paginas_incluidas = COMPLETO, list(range(n))
        return
    d.detalle = RESUMIDO
    d.paginas_incluidas = list(range(ini)) + list(range(n - fin, n))


def claveLinea(linea: str) -> str:
    """Clave para reconocer membretes y pies aunque el OCR cambie letras sueltas."""
    return re.sub(r"[^a-z]", "", sinTildes(linea.lower()))[:22]


def lineasRepetidas(textos: list[str], zona: int = 6) -> set[str]:
    """Membretes y pies: lineas de la parte de arriba o de abajo de la pagina que salen
    en 3 o mas paginas de los PDF del convenio (se comparan por su clave, no letra por letra)."""
    cuenta: dict[str, int] = {}
    for t in textos:
        lineas = [limpiarLinea(x) for x in (t or "").splitlines()]
        lineas = [x for x in lineas if x]
        bordes = lineas[:zona] + lineas[-zona:]
        for k in {claveLinea(x) for x in bordes}:
            if len(k) >= 8:
                cuenta[k] = cuenta.get(k, 0) + 1
    minimo = 3 if len(textos) >= 4 else 99
    return {k for k, c in cuenta.items() if c >= minimo}


def textoLimpio(texto: str, repetidas: set[str]) -> str:
    salida, anterior = [], None
    todas = [x for x in (limpiarLinea(y) for y in (texto or "").splitlines()) if x]
    n = len(todas)
    for i, l in enumerate(todas):
        if esBasura(l):
            continue
        if (i < 6 or i >= n - 6) and claveLinea(l) in repetidas:
            continue
        if l == anterior:
            continue
        salida.append(l)
        anterior = l
    # une lineas cortadas en medio de una frase (OCR) para ahorrar saltos
    unido: list[str] = []
    for l in salida:
        if unido and unido[-1][-1:].isalpha() and l[:1].islower():
            unido[-1] += " " + l
        else:
            unido.append(l)
    return "\n".join(unido)


# ====================================================================== principal
def analizarPdfs(pdfs: list[Path], config: dict, cache, reglas: dict,
                 avance: Callable[[str], None] | None = None, cancelado: Callable[[], bool] | None = None,
                 previas: list | None = None, nombrar: Callable[[Path], str] | None = None,
                 progreso: Callable[[int, int, str, int, int], None] | None = None,
                 saltar=None) -> dict:
    """Lee (o toma lo ya leido), quita paginas repetidas, separa documentos y marca copias.
    nombrar: como se llama cada PDF en los resultados (por defecto su nombre de archivo).
    progreso(archivo, archivos, nombre, paginas_listas, paginas): para las barras de la pantalla.
    saltar: threading.Event; si el usuario lo activa, se deja de leer el archivo actual (queda en
    "omitidos", sin documentos) y se sigue con el siguiente. Lo ya leido de el queda en el cache."""
    from ocr.procesador import CanceladoPorUsuario
    avance = avance or (lambda t: None)
    omitidos: list[Path] = []
    errores: dict[Path, str] = {}       # PDF que no se pudieron leer (vacios, danados...): van tambien en omitidos
    previas = list(previas or [])
    nombrar = nombrar or (lambda x: x.name)
    docs: list[DocPaquete] = []
    quitadas_total: list[dict] = []
    total_paginas = 0
    todos_textos: list[str] = []
    nombres: list[str] = []
    lecturas: list[tuple[str, list[tuple[str, float]]]] = []
    fuentes = [(nombre, leidas, None) for nombre, leidas in previas] + [(None, None, p) for p in pdfs]
    for n, (nombre, leidas, pdf) in enumerate(fuentes, start=1):
        etiqueta = f"[{n}/{len(fuentes)}] {pdf.name if pdf is not None else nombre}: "
        if pdf is not None:
            avance(etiqueta + "leyendo…")
            if saltar is not None:
                saltar.clear()
            prog = (lambda h, t, n=n, x=pdf.name: progreso(n, len(fuentes), x, h, t)) if progreso else None
            parar = (lambda: bool((cancelado and cancelado()) or saltar.is_set())) if saltar is not None else cancelado
            try:
                leidas = _leerPdf(pdf, config, cache, avance, parar, etiqueta, prog)
            except CanceladoPorUsuario:
                if saltar is None or not saltar.is_set() or (cancelado and cancelado()):
                    raise
                saltar.clear()
                omitidos.append(pdf)
                avance(etiqueta + "omitido (lo saltó el usuario)")
                continue
            except Exception as e:  # un archivo vacio o danado no detiene a los demas
                omitidos.append(pdf)
                errores[pdf] = motivoError(pdf, e)
                avance(etiqueta + "no se pudo leer: " + errores[pdf])
                continue
            nombre = nombrar(pdf)
        # dos expedientes pueden traer un "escaneo.pdf" cada uno: nombres unicos
        base, k = nombre, 2
        while nombre in nombres:
            nombre = f"{Path(base).stem} ({k}){Path(base).suffix}"
            k += 1
        nombres.append(nombre)
        leidas = [(t, float(c)) for t, c in leidas]
        lecturas.append((nombre, leidas))
        textos = [t for t, _ in leidas]
        confs = [c for _, c in leidas]
        total_paginas += len(textos)
        todos_textos.extend(textos)
        avance(etiqueta + "separando documentos…")
        documentos, quitadas = separarDocumentos(textos, confs)
        for q in quitadas:
            quitadas_total.append(dict(q, pdf=nombre))
        for d in documentos:
            meta = d.metadatos
            docs.append(DocPaquete(
                id="", pdf=nombre, paginas=list(d.paginas),
                tipo=meta["tipo"]["valor"] or "Otro", numero=meta["numero"]["valor"] or "",
                fecha=meta["fecha"]["valor"] or "",
                textos=[textos[p] for p in d.paginas], confianzas=[confs[p] for p in d.paginas]))

    avance("Buscando montos, códigos y copias…")
    for i, d in enumerate(docs, start=1):
        d.id = f"D{i:02d}"
        d.montos = detectarMontos(d.textos, d.paginas, reglas)
        d.codigos = detectarCodigos(d.textos, reglas)
        elegirPaginas(d, reglas)
        malas = [d.paginas[k] + 1 for k, c in enumerate(d.confianzas)
                 if 0 < c < float(reglas["confianza_ocr_dudosa"]) or (c == 0 and not d.textos[k].strip())]
        if malas:
            d.notas.append("OCR dudoso o vacío en pág. " + rangos(malas))
    _marcarCopias(docs, reglas)
    membretes = lineasRepetidas(todos_textos)

    return {"docs": docs, "quitadas": quitadas_total, "nombres": nombres, "lecturas": lecturas, "omitidos": omitidos,
            "errores": errores, "paginas": total_paginas, "textos": todos_textos, "membretes": membretes}


def armarPaquete(entradas: list[str | Path], config: dict, convenio: str = "",
                 destino: str | Path | None = None, cache_ruta: str | Path | None = None,
                 avance: Callable[[str], None] | None = None,
                 cancelado: Callable[[], bool] | None = None,
                 reglas: dict | None = None,
                 previas: list[tuple[str, list[tuple[str, float]]]] | None = None,
                 progreso=None, saltar=None) -> dict:
    """progreso y saltar: ver analizarPdfs (barra por archivo y "Saltar este archivo").
    previas: PDF ya leidos antes (nombre, [(texto, confianza) por pagina]), van primero y no se
    vuelven a leer (los usa el seguimiento por expedientes de salida/seguimiento_cierre.py)."""
    from salida.escaneado import CacheOcr
    from salida.lote import listarPdfs

    avance = avance or (lambda t: None)
    reglas = reglas or cargarReglas()
    pdfs = listarPdfs(entradas)
    pdfs = [p for p in pdfs if SUFIJO_CARPETA not in str(p.parent)]
    previas = list(previas or [])
    if not pdfs and not previas:
        raise ValueError("No se encontraron archivos PDF en lo elegido.")
    cache = CacheOcr(Path(cache_ruta) if cache_ruta else None)
    a = analizarPdfs(pdfs, config, cache, reglas, avance, cancelado, previas, progreso=progreso, saltar=saltar)
    if not a["nombres"]:
        motivo = "; ".join(f"{p.name}: {m}" for p, m in a["errores"].items()) or "se saltaron todos los archivos"
        raise ValueError(f"No quedó nada para armar el paquete ({motivo}).")
    docs, quitadas_total, nombres, lecturas = a["docs"], a["quitadas"], a["nombres"], a["lecturas"]
    total_paginas, todos_textos, membretes = a["paginas"], a["textos"], a["membretes"]

    convenio = (convenio or "").strip() or adivinarConvenio(
        todos_textos, [p.parent.name for p in pdfs] + [p.stem for p in pdfs] + [Path(x).stem for x, _ in previas])
    checklist = armarChecklist(docs, reglas)

    if destino:
        carpeta = Path(destino)
    else:
        base = pdfs[0].parent if len({p.parent for p in pdfs}) == 1 else Path(entradas[0])
        base = base if base.is_dir() else base.parent
        carpeta = base.parent / (base.name + SUFIJO_CARPETA)
    carpeta.mkdir(parents=True, exist_ok=True)

    avance("Escribiendo el paquete…")
    datos = {"convenio": convenio, "pdfs": nombres, "paginas": total_paginas,
             "docs": docs, "checklist": checklist, "quitadas": quitadas_total,
             "membretes": membretes, "fecha": _dt.datetime.now()}
    partes = escribirMarkdown(carpeta, datos, reglas)
    completo = escribirCompleto(carpeta / NOMBRE_COMPLETO, datos)
    indice = None
    try:
        indice = escribirExcel(carpeta / NOMBRE_INDICE, datos)
    except PermissionError:
        avance("El índice Excel está abierto: no se pudo actualizar (ciérrelo y vuelva a armar).")
    caracteres = sum(p.stat().st_size for p in partes)
    tokens = int(sum(len(p.read_text(encoding="utf-8")) for p in partes) / reglas["caracteres_por_token"])
    tokens_imagen = total_paginas * int(reglas["tokens_por_pagina_imagen"])
    resumen = {
        "Convenio": convenio or "(no detectado)",
        "PDF leídos": len(nombres),
        "Páginas": total_paginas,
        "Páginas repetidas quitadas": len(quitadas_total),
        "Documentos": len(docs),
        "Completos": sum(d.detalle == COMPLETO for d in docs),
        "Resumidos": sum(d.detalle == RESUMIDO for d in docs),
        "Copias omitidas": sum(d.detalle == COPIA for d in docs),
        "Tokens del paquete (aprox.)": tokens,
        "Tokens mandando los PDF (aprox.)": tokens_imagen,
        "Partes": len(partes),
        "Archivos omitidos": len(a["omitidos"]),
    }
    return {"carpeta": carpeta, "partes": partes, "completo": completo, "indice": indice,
            "convenio": convenio, "pdfs": nombres, "lecturas": lecturas, "datos": datos,
            "resumen": resumen, "docs": docs, "checklist": checklist, "bytes": caracteres,
            "omitidos": a["omitidos"], "errores": a["errores"]}


def claveNumero(numero: str) -> str:
    """'IMI-0C-2021-00098-O' y 'IMI-OC-2021-00098-O' (o ERTG/ERTC) son el mismo numero leido
    distinto por el OCR."""
    t = sinTildes(numero.upper()).replace("0", "O").replace("G", "C").replace("1", "I")
    return re.sub(r"[^A-Z0-9]", "", t)


def _marcarCopias(docs: list[DocPaquete], reglas: dict) -> None:
    """Copias: texto casi igual (>= similitud_documento_repetido), o mismo tipo, numero, fecha
    y paginas con texto bastante parecido (>= similitud_mismo_numero): suele ser la misma
    hoja con otro sello de recibido o leida distinto por el OCR."""
    umbral = float(reglas["similitud_documento_repetido"])
    umbral_num = float(reglas.get("similitud_mismo_numero", 0.7))
    palabras = [_palabras(" ".join(d.textos)) for d in docs]
    for j, b in enumerate(docs):
        pb = palabras[j]
        if len(pb) < 40:
            continue
        for i in range(j):
            a, pa = docs[i], palabras[i]
            if a.detalle == COPIA or len(pa) < 40:
                continue
            mismo = (a.numero and b.numero and claveNumero(a.numero) == claveNumero(b.numero)
                     and a.tipo == b.tipo and a.fecha == b.fecha and len(a.paginas) == len(b.paginas))
            if not mismo and min(len(pa), len(pb)) / max(len(pa), len(pb)) < 0.85:
                continue
            sim = len(pa & pb) / len(pa | pb)
            if sim >= umbral or (mismo and sim >= umbral_num):
                b.detalle, b.copia_de = COPIA, a.id
                b.paginas_incluidas = []
                b.notas.append(f"copia de {a.id} (texto igual en un {sim:.0%}"
                               + (", mismo número y fecha)" if mismo and sim < umbral else ")"))
                break


def armarChecklist(docs: list[DocPaquete], reglas: dict) -> list[dict]:
    filas = []
    for item in reglas["checklist"]:
        titulo = re.compile(item["titulo"])
        citado = re.compile(item["citado"])
        estan, citan = [], []
        for d in docs:
            if d.detalle == COPIA:
                continue
            cabeza = [limpiarLinea(x) for x in (d.textos[0] if d.textos else "").splitlines()]
            cabeza = [x for x in cabeza if x][:15]
            if d.tipo in item["tipos"] or any(titulo.match(x) for x in cabeza):
                estan.append(d)
            elif any(citado.search(t or "") for t in d.textos):
                citan.append(d)
        if estan:
            estado = "Está"
            donde = "; ".join(f"{d.id} ({d.pdf} pág. {d.pags})" for d in estan[:4])
            corto = ", ".join(d.id for d in estan[:6])
        elif citan:
            estado = "Solo citado"
            donde = corto = "citado en " + ", ".join(d.id for d in citan[:6])
        else:
            estado, donde, corto = "No hallado", "", ""
        filas.append({"id": item["id"], "nombre": item["nombre"], "estado": estado, "donde": donde,
                      "corto": corto})
    return filas


# ====================================================================== escritura
def _lineaIndice(d: DocPaquete, alias: dict[str, str]) -> str:
    principales = sorted((m for m in d.montos if m.con_moneda), key=lambda m: -m.valor)[:2] or \
        sorted(d.montos, key=lambda m: -m.valor)[:1]
    montos = ", ".join(textoMonto(m.valor) for m in principales)
    extra = {COMPLETO: "", RESUMIDO: "resumido", COPIA: f"copia de {d.copia_de}"}[d.detalle]
    return " | ".join([d.id, alias[d.pdf], d.pags, d.tipo, d.numero or "-", fechaCorta(d.fecha) or "-",
                       montos or "-"] + ([extra] if extra else []))


def bloqueDocumento(d: DocPaquete, alias: dict[str, str], repetidas: set[str], dudosa: float) -> str:
    """Texto de un documento para el paquete: encabezado, codigos, notas y sus paginas."""
    b = [f"## {d.id} {d.titulo()} – {alias[d.pdf]} p.{d.pags}"]
    if d.codigos:
        b.append("Códigos: " + ", ".join(d.codigos))
    for nota in d.notas:
        b.append(f"Nota: {nota}")
    omitidas = [d.paginas[k] + 1 for k in range(len(d.paginas)) if k not in d.paginas_incluidas]
    for k in d.paginas_incluidas:
        texto = textoLimpio(d.textos[k], repetidas)
        conf = d.confianzas[k]
        marca = f"[{alias[d.pdf]} p.{d.paginas[k] + 1}]"
        if texto and 0 < conf < dudosa:
            # tablas y hojas mal escaneadas: el OCR sale ilegible y gasta tokens sin servir
            lineas = texto.splitlines()
            pag = d.paginas[k] + 1
            con_monto = [m.linea for m in d.montos if m.pagina == pag]
            texto = "\n".join(lineas[:6] + [x for x in con_monto if x not in lineas[:6]][:15])
            marca += f" (OCR dudoso {conf:.0f} %: solo el comienzo y líneas con montos; pida la página si hace falta)"
        b.append(marca)
        b.append(texto or "(página sin texto legible)")
    if omitidas:
        b.append(f"[{alias[d.pdf]} p.{rangos(omitidas)} omitidas ({len(omitidas)})]")
        lineas = [f"p.{m.pagina}: {m.linea}" for m in d.montos if m.pagina in omitidas]
        if lineas:
            b.append("Líneas con montos de las páginas omitidas:")
            b += lineas[:40]
    return "\n".join(b) + "\n"


def escribirMarkdown(carpeta: Path, datos: dict, reglas: dict) -> list[Path]:
    docs: list[DocPaquete] = datos["docs"]
    alias = {n: f"P{i}" for i, n in enumerate(datos["pdfs"], start=1)}
    dudosa = float(reglas["confianza_ocr_dudosa"])
    cab = [f"# Paquete de lectura – convenio {datos['convenio'] or '(sin número)'}",
           f"Generado por el Archivador el {datos['fecha']:%d/%m/%Y %H:%M}. "
           f"{len(datos['pdfs'])} PDF, {datos['paginas']} páginas, {len(docs)} documentos.",
           "Archivos: " + "; ".join(f"{a} = {n}" for n, a in alias.items()) + ".",
           "Texto leído por OCR (puede tener errores de lectura). Cada página va marcada "
           "[P1 p.N] = archivo P1, página N del PDF: úsala como fuente. Lo «resumido» y las copias no traen todo el "
           "texto; si un dato clave falta o se ve dudoso, pide esa página (está en TEXTO_COMPLETO.md).",
           "", "## Índice (id | archivo | págs | tipo | número | fecha | montos USD | nota)"]
    cab += [_lineaIndice(d, alias) for d in docs]
    if datos["quitadas"]:
        cab += ["", "Páginas repetidas quitadas: " + "; ".join(
            f"{alias[q['pdf']]} p.{q['pagina'] + 1} = p.{q['igual_a'] + 1}" for q in datos["quitadas"])]
    cab += ["", "## Checklist preliminar (automático, verificar)"]
    cab += [f"{c['id']} {c['nombre']}: {c['estado']}" + (f" – {c['corto']}" if c["corto"] else "")
            for c in datos["checklist"]]
    linea = sorted((d for d in docs if d.fecha and d.detalle != COPIA), key=lambda d: (d.fecha, d.id))
    if linea:
        cab += ["", "## Línea de tiempo preliminar (por fecha del documento)"]
        cab += [f"{fechaCorta(d.fecha)} {d.id} {d.titulo()}" for d in linea]
    montos = [(d, m) for d in docs if d.detalle != COPIA for m in d.montos if m.con_moneda]
    if montos:
        cab += ["", "## Montos con USD/$ (id pág.: valor – línea)"]
        cab += [f"{d.id} p.{m.pagina}: {textoMonto(m.valor)} – {m.linea}" for d, m in montos[:120]]
    cab.append("")

    bloques = [bloqueDocumento(d, alias, datos["membretes"], dudosa) for d in docs if d.detalle != COPIA]

    tope = int(reglas["maximo_caracteres_por_parte"])
    texto_cab = "\n".join(cab)
    partes_txt, actual = [], texto_cab
    for b in bloques:
        if len(actual) + len(b) > tope and actual != texto_cab:
            partes_txt.append(actual)
            actual = ""
        actual += "\n" + b
    partes_txt.append(actual)
    for viejo in carpeta.glob(NOMBRE_PAQUETE + "*.md"):
        viejo.unlink(missing_ok=True)
    rutas = []
    for i, t in enumerate(partes_txt, start=1):
        if len(partes_txt) == 1:
            ruta = carpeta / f"{NOMBRE_PAQUETE}.md"
        else:
            ruta = carpeta / f"{NOMBRE_PAQUETE}_parte_{i}_de_{len(partes_txt)}.md"
            if i > 1:
                t = f"# Paquete convenio {datos['convenio']} – parte {i} de {len(partes_txt)} (continúa)\n" + t
        ruta.write_text(t, encoding="utf-8")
        rutas.append(ruta)
    return rutas


def escribirCompleto(ruta: Path, datos: dict) -> Path:
    lineas = [f"# Texto completo – convenio {datos['convenio']}", ""]
    for d in datos["docs"]:
        lineas.append(f"## {d.id} {d.titulo()} – {d.pdf} pág. {d.pags}")
        for p, t in zip(d.paginas, d.textos):
            lineas.append(f"[{d.pdf} pág. {p + 1}]")
            lineas.append(textoLimpio(t, set()) or "(sin texto)")
        lineas.append("")
    ruta.write_text("\n".join(lineas), encoding="utf-8")
    return ruta


def escribirExcel(ruta: Path, datos: dict) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    def encabezado(hoja, titulos):
        hoja.append([t for t, _ in titulos])
        for i, (_, ancho) in enumerate(titulos, start=1):
            c = hoja.cell(row=1, column=i)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="305496")
            hoja.column_dimensions[c.column_letter].width = ancho
        hoja.freeze_panes = "A2"

    wb = Workbook()
    h = wb.active
    h.title = "Documentos"
    encabezado(h, [("ID", 6), ("PDF", 34), ("Páginas", 10), ("Tipo", 26), ("Número", 26),
                   ("Fecha", 11), ("Monto mayor USD", 15), ("Códigos", 40), ("En el paquete", 14),
                   ("Notas", 50)])
    amarillo = PatternFill("solid", fgColor="FFF2CC")
    for d in datos["docs"]:
        mayor = max((m.valor for m in d.montos if m.con_moneda), default=None)
        h.append([d.id, d.pdf, d.pags, d.tipo, d.numero, fechaCorta(d.fecha), mayor,
                  ", ".join(d.codigos), {COMPLETO: "completo", RESUMIDO: "resumido",
                                         COPIA: f"copia de {d.copia_de}"}[d.detalle],
                  "; ".join(d.notas)])
        r = h.max_row
        h.cell(row=r, column=7).number_format = "#,##0.00"
        if d.tipo == "Otro" or not d.fecha:
            for c in (4, 6):
                h.cell(row=r, column=c).fill = amarillo
    h.auto_filter.ref = f"A1:J{max(h.max_row, 1)}"

    c = wb.create_sheet("Checklist")
    encabezado(c, [("ID", 6), ("Documento", 48), ("Estado (automático)", 20), ("Dónde", 70)])
    colores = {"Está": "C6EFCE", "Solo citado": "FFEB9C", "No hallado": "FFC7CE"}
    for f in datos["checklist"]:
        c.append([f["id"], f["nombre"], f["estado"], f["donde"]])
        c.cell(row=c.max_row, column=3).fill = PatternFill("solid", fgColor=colores[f["estado"]])

    m = wb.create_sheet("Montos")
    encabezado(m, [("ID", 6), ("PDF", 30), ("Página", 8), ("Monto USD", 15), ("Con USD/$", 10),
                   ("Línea", 100)])
    for d in datos["docs"]:
        if d.detalle == COPIA:
            continue
        for x in d.montos:
            m.append([d.id, d.pdf, x.pagina, x.valor, "sí" if x.con_moneda else "", x.linea])
            m.cell(row=m.max_row, column=4).number_format = "#,##0.00"

    t = wb.create_sheet("Línea de tiempo")
    encabezado(t, [("Fecha", 12), ("ID", 6), ("Documento", 60), ("PDF / páginas", 40)])
    for d in sorted((d for d in datos["docs"] if d.fecha and d.detalle != COPIA),
                    key=lambda d: (d.fecha, d.id)):
        t.append([_dt.date.fromisoformat(d.fecha) if re.fullmatch(r"\d{4}-\d\d-\d\d", d.fecha)
                  else d.fecha, d.id, d.titulo(), f"{d.pdf} pág. {d.pags}"])
        t.cell(row=t.max_row, column=1).number_format = "DD/MM/YYYY"
    for hoja in wb.worksheets:
        for fila in hoja.iter_rows(min_row=2):
            for celda in fila:
                celda.alignment = Alignment(vertical="top", wrap_text=isinstance(celda.value, str)
                                            and len(celda.value) > 40)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return ruta
