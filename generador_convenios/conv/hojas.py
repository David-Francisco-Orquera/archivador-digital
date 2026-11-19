"""Hojas del convenio: la hoja de firmas siempre en página IMPAR y la hoja anterior bien llena.

Cómo:
1. Las firmas van en una sección propia que empieza en página impar ("salto de sección, página
   impar"): pase lo que pase, Word nunca las deja en página par (si hiciera falta, deja una hoja
   en blanco antes; el ajuste de abajo hace que no haga falta).
2. Se reparte el espacio de forma pareja en todo el convenio: el alto de los renglones vacíos, el
   espacio antes y después de cada párrafo y, un poco, el interlineado. Se busca la medida más
   cercana a la original con la que "Para constancia y conformidad…" termine casi al pie de una
   hoja PAR, así la de firmas cae en la siguiente (impar) y no quedan huecos grandes.
3. Para saber dónde cae cada cosa se usa Word (se exporta a PDF y se mide). Sin Word se usa el
   cálculo propio (paginado.py) con un margen de seguridad.
"""
from __future__ import annotations

import logging
import math
import os
import shutil
import subprocess
import tempfile
from dataclasses import dataclass
from pathlib import Path

import docx
from docx.oxml.ns import qn

from .paginado import FINAL, Medida, Paginador, Parrafo, texto_de

log = logging.getLogger("convenios")

ESCALAS = [round(0.6 + 0.025 * i, 3) for i in range(45)]  # 0,60 … 1,70: más que eso ya se nota
OBJETIVO = {"exacto": (0.95, 0.82, 0.985), "calculo": (0.88, 0.72, 0.95)}  # ideal, mínimo, máximo


# ------------------------------------------------------------------ repartir el espacio
class Espaciador:
    """Cambia de forma pareja los espacios del cuerpo (hasta 'Para constancia…'). aplicar(1) deja
    las medidas originales (con el espaciado 'automático' ya escrito como número)."""

    def __init__(self, doc):
        self.doc = doc
        pg = Paginador(doc)
        body = doc.element.body
        self.objetivos = []
        for pz in pg.piezas():
            if not isinstance(pz, Parrafo) or pz.el.getparent() is not body:
                continue
            if pz.fin_seccion and not pz.final:
                continue
            self.objetivos.append(pz)
            if pz.final:
                break

    @staticmethod
    def interlineado(s: float) -> float:
        return min(1.15, max(0.97, 1 + 0.3 * (s - 1)))

    def aplicar(self, s: float) -> None:
        m = self.interlineado(s)
        for pz in self.objetivos:
            ppr = pz.el.find(qn("w:pPr"))
            if ppr is None:
                ppr = pz.el.makeelement(qn("w:pPr"), {})
                pz.el.insert(0, ppr)
            sp = ppr.find(qn("w:spacing"))
            if sp is None:
                sp = ppr.makeelement(qn("w:spacing"), {})
                _poner_en_orden(ppr, sp)
            for a in ("w:beforeAutospacing", "w:afterAutospacing", "w:beforeLines", "w:afterLines"):
                if sp.get(qn(a)) is not None:
                    del sp.attrib[qn(a)]
            sp.set(qn("w:before"), str(int(round(pz.antes0 * s * 20))))
            sp.set(qn("w:after"), str(int(round(pz.despues0 * s * 20))))
            if pz.vacio and len(pz.renglones) == 1:
                sp.set(qn("w:line"), str(max(60, int(round(pz.renglones[0] * s * 20)))))
                sp.set(qn("w:lineRule"), "exact")
            elif pz.regla == "auto":
                sp.set(qn("w:line"), str(int(round(pz.linea * m))))
                sp.set(qn("w:lineRule"), "auto")


ORDEN_PPR = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
             "sectPr", "pPrChange"]


def _poner_en_orden(ppr, el) -> None:
    """Inserta el elemento en pPr respetando el orden que exige Word."""
    nombre = el.tag.split("}")[1]
    pos = ORDEN_PPR.index(nombre)
    for i, h in enumerate(ppr):
        n = h.tag.split("}")[1] if "}" in h.tag else ""
        if n in ORDEN_PPR and ORDEN_PPR.index(n) > pos:
            ppr.insert(i, el)
            return
    ppr.append(el)


# ------------------------------------------------------------------ medir con Word (o LibreOffice)
def medir_pdf(pdf: str | Path, arriba: float, alto: float) -> Medida:
    """Dónde termina 'Para constancia…' en el PDF que sacó Word."""
    try:
        import pymupdf
    except ImportError:  # versiones viejas
        import fitz as pymupdf
    d = pymupdf.open(str(pdf))
    med = Medida(paginas=d.page_count)
    try:
        for i, p in enumerate(d):
            fondo = arriba
            for b in p.get_text("dict")["blocks"]:
                for ln in b.get("lines", []):
                    t = "".join(sp["text"] for sp in ln["spans"]).strip()
                    y0, y1 = ln["bbox"][1], ln["bbox"][3]
                    if t and y0 >= arriba - 3 and y1 <= arriba + alto + 3:
                        fondo = max(fondo, y1)
            med.llenado.append(round(max(0.0, min(1.0, (fondo - arriba) / alto)), 3))
            if FINAL in " ".join(p.get_text().split()):
                med.pagina_final = i + 1
                med.llenado_final = med.llenado[-1]
    finally:
        d.close()
    return med


class MedidorWord:
    nombre = "Word"

    def __enter__(self):
        from .word import _abrir_word
        self.word = _abrir_word()
        return self

    def pdf(self, ruta_docx: Path, ruta_pdf: Path) -> None:
        documento = self.word.Documents.Open(str(Path(ruta_docx).resolve()), False, True, False)
        try:
            documento.ExportAsFixedFormat(str(Path(ruta_pdf).resolve()), 17)
        finally:
            documento.Close(0)

    def __exit__(self, *a):
        from .word import _cerrar
        _cerrar(self.word)


def _soffice() -> str | None:
    c = shutil.which("soffice") or shutil.which("libreoffice")
    if c:
        return c
    for base in (os.environ.get("ProgramFiles", r"C:\Program Files"), os.environ.get("ProgramFiles(x86)", "")):
        if base and (Path(base) / "LibreOffice" / "program" / "soffice.exe").exists():
            return str(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    return None


class MedidorLibreOffice:
    nombre = "LibreOffice"

    def __enter__(self):
        self.exe = _soffice()
        if not self.exe:
            raise RuntimeError("no hay LibreOffice")
        self.perfil = tempfile.mkdtemp(prefix="lo_conv_")
        return self

    def pdf(self, ruta_docx: Path, ruta_pdf: Path) -> None:
        salida = Path(tempfile.mkdtemp(prefix="lo_pdf_"))
        banderas = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW: sin ventana negra
        subprocess.run([self.exe, f"-env:UserInstallation={Path(self.perfil).as_uri()}", "--headless",
                        "--convert-to", "pdf", "--outdir", str(salida), str(ruta_docx)],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180,
                       creationflags=banderas, check=False)
        hecho = salida / (Path(ruta_docx).stem + ".pdf")
        if not hecho.exists():
            raise RuntimeError("LibreOffice no sacó el PDF")
        shutil.move(str(hecho), str(ruta_pdf))
        shutil.rmtree(salida, ignore_errors=True)

    def __exit__(self, *a):
        shutil.rmtree(self.perfil, ignore_errors=True)


def medidor_disponible(preferir: str | None = None):
    """Word si se puede; si no, LibreOffice si está instalado; si no, None (solo el cálculo)."""
    orden = [MedidorWord, MedidorLibreOffice]
    if preferir == "LibreOffice" or os.environ.get("GENERADOR_MEDIDOR") == "LibreOffice":
        orden = [MedidorLibreOffice]
    if os.environ.get("GENERADOR_MEDIDOR") == "ninguno":
        orden = []
    for clase in orden:
        m = clase()
        try:
            m.__enter__()
            return m
        except Exception as e:  # noqa: BLE001
            log.info("no se pudo usar %s para medir: %s", clase.nombre, e)
    return None


# ------------------------------------------------------------------ elegir la medida
@dataclass
class Opcion:
    s: float
    pagina: int
    llenado: float
    costo: float


def _posicion(m: Medida) -> float:
    return (m.pagina_final - 1) + m.llenado_final


def _costo(s: float, llenado: float, ideal: float) -> float:
    return abs(math.log(s)) * (1.4 if s < 1 else 1.0) + 0.6 * abs(llenado - ideal)


def _elegir(tabla: list[tuple[float, float]], modo: str, desfase: float = 0.0,
            excluir: set | None = None) -> Opcion | None:
    """tabla: [(s, posición calculada)] -> la medida más cercana a 1 que deja el final casi al pie
    de una hoja par. desfase: lo que el cálculo se equivoca respecto de Word (en hojas)."""
    ideal, minimo, maximo = OBJETIVO[modo]
    mejor = None
    for k, (s, pos) in enumerate(tabla):
        if excluir and s in excluir:
            continue
        pos += desfase
        pagina, llen = int(math.floor(pos)) + 1, pos - math.floor(pos)
        if pagina % 2 or not (minimo <= llen <= maximo):
            continue
        if modo == "calculo":  # que un error de un par de renglones no cambie de hoja
            vecinos = [tabla[j][1] + desfase for j in (k - 2, k - 1, k + 1, k + 2) if 0 <= j < len(tabla)]
            if any(int(math.floor(v)) + 1 != pagina for v in vecinos):
                continue
        c = _costo(s, llen, ideal)
        if mejor is None or c < mejor.costo:
            mejor = Opcion(s, pagina, llen, c)
    return mejor


def ajustar(ruta_docx: str | Path, ruta_pdf: str | Path | None = None, medidor=None) -> dict:
    """Deja el convenio con las firmas en página impar y la hoja anterior llena. Guarda el Word.

    Devuelve {'paginas', 'impar', 'ajuste', 'pdf', 'metodo', 'escala', 'llenado'}."""
    ruta_docx = Path(ruta_docx)
    doc = docx.Document(str(ruta_docx))
    if not any(texto_de(p).strip().startswith(FINAL) for p in doc.element.body.iter(qn("w:p"))):
        doc.save(str(ruta_docx))
        return {"paginas": 0, "impar": None, "ajuste": "", "pdf": "", "metodo": ""}
    esp = Espaciador(doc)
    geo = Paginador(doc)
    tabla = []
    for s in ESCALAS:
        esp.aplicar(s)
        m = Paginador(doc).medir()
        tabla.append((s, _posicion(m)))
    propio = medidor is None
    if propio:
        medidor = medidor_disponible()
    tmp = Path(tempfile.mkdtemp(prefix="conv_hojas_"))
    elegida, metodo, medida = None, "cálculo del programa", None
    try:
        if medidor is not None:
            elegida, medida = _con_medidor(doc, esp, tabla, medidor, tmp, geo)
            if elegida is not None:
                metodo = medidor.nombre
        if elegida is None:
            op = _elegir(tabla, "calculo") or _elegir(tabla, "calculo", excluir=None) \
                or _elegir_suelto(tabla)
            elegida = op.s if op else 1.0
            esp.aplicar(elegida)
            medida = Paginador(doc).medir()
        else:
            esp.aplicar(elegida)
        doc.save(str(ruta_docx))
        pdf = ""
        if ruta_pdf and medidor is not None:
            try:
                medidor.pdf(ruta_docx, Path(ruta_pdf))
                pdf = str(ruta_pdf)
            except Exception:  # noqa: BLE001
                log.exception("no se pudo sacar el PDF de la vista previa")
    finally:
        if propio and medidor is not None:
            try:
                medidor.__exit__(None, None, None)
            except Exception:  # noqa: BLE001
                pass
        shutil.rmtree(tmp, ignore_errors=True)
    final = medida.pagina_final if medida else 0
    paginas = final + 1 if final else 0
    cambio = abs(elegida - 1) > 0.01
    ajuste = ""
    if cambio:
        ajuste = ("Se abrió" if elegida > 1 else "Se juntó") + " un poco el espacio entre párrafos (igual en todo el " \
                 "convenio) para que la hoja anterior a las firmas quede llena y las firmas caigan en página impar."
    if metodo == "cálculo del programa":
        ajuste = (ajuste + " " if ajuste else "") + "Las páginas se calcularon sin Word: al abrirlo, revise que la " \
                 "hoja de firmas quede en página impar (el Word ya la obliga a empezar en página impar)."
    return {"paginas": paginas, "impar": bool(paginas) and paginas % 2 == 1, "ajuste": ajuste, "pdf": pdf,
            "metodo": metodo, "escala": elegida, "llenado": medida.llenado_final if medida else 0.0}


def _elegir_suelto(tabla) -> Opcion | None:
    """Si nada cumple: cualquier medida que deje el final en hoja par, lo más lleno posible."""
    mejor = None
    for s, pos in tabla:
        pagina, llen = int(math.floor(pos)) + 1, pos - math.floor(pos)
        if pagina % 2 == 0 and 0.5 <= llen <= 0.97:
            c = _costo(s, llen, 0.9)
            if mejor is None or c < mejor.costo:
                mejor = Opcion(s, pagina, llen, c)
    return mejor


def _candidatos(tabla, modo: str) -> list[Opcion]:
    """La mejor medida calculada para cada hoja par posible, de la más natural a la menos."""
    por_pagina: dict[int, Opcion] = {}
    ideal, minimo, maximo = OBJETIVO[modo]
    for s, pos in tabla:
        pagina, llen = int(math.floor(pos)) + 1, pos - math.floor(pos)
        if pagina % 2 or llen < minimo - 0.15:
            continue
        c = _costo(s, min(llen, maximo), ideal) + (0.3 if llen > maximo or llen < minimo else 0)
        if pagina not in por_pagina or c < por_pagina[pagina].costo:
            por_pagina[pagina] = Opcion(s, pagina, llen, c)
    return sorted(por_pagina.values(), key=lambda o: o.costo)


def _con_medidor(doc, esp, tabla, medidor, tmp: Path, geo: Paginador, maximo_pruebas: int = 9):
    """Prueba con Word (o LibreOffice) y busca la medida exacta: el cálculo da el punto de partida y
    Word dice dónde cae de verdad."""
    arriba = _margen_arriba(doc)
    ideal, minimo, maximo = OBJETIVO["exacto"]
    pendiente = max(0.5, (tabla[-1][1] - tabla[0][1]) / (tabla[-1][0] - tabla[0][0]))  # hojas por unidad
    medidas: dict[float, Medida] = {}

    def medir(s: float) -> Medida | None:
        s = round(min(ESCALAS[-1], max(ESCALAS[0], s)), 4)
        if s in medidas:
            return medidas[s]
        if len(medidas) >= maximo_pruebas:
            return None
        esp.aplicar(s)
        ruta = tmp / f"prueba_{len(medidas)}.docx"
        doc.save(str(ruta))
        pdf = ruta.with_suffix(".pdf")
        medidor.pdf(ruta, pdf)
        m = medir_pdf(pdf, arriba, geo.alto)
        medidas[s] = m
        log.info("hojas: s=%.3f -> %s: final en página %d, %.0f%% lleno", s, medidor.nombre, m.pagina_final,
                 m.llenado_final * 100)
        return m

    try:
        for op in _candidatos(tabla, "exacto")[:2]:
            meta = op.pagina - 1 + ideal
            bajo = alto = None
            s = op.s
            for _ in range(5):
                m = medir(s)
                if m is None:
                    break
                if m.pagina_final == op.pagina and minimo <= m.llenado_final <= maximo:
                    return s, m
                pos = _posicion(m)
                if pos < meta:
                    bajo = s if bajo is None else max(bajo, s)
                else:
                    alto = s if alto is None else min(alto, s)
                if bajo is not None and alto is not None:
                    if alto - bajo < 0.004:
                        break
                    s = (bajo + alto) / 2
                elif bajo is not None:
                    s = bajo + max(0.01, (meta - pos) / pendiente)
                else:
                    s = alto - max(0.01, (pos - meta) / pendiente)
                if s < ESCALAS[0] or s > ESCALAS[-1]:
                    break
    except Exception:  # noqa: BLE001
        log.exception("%s no pudo medir", medidor.nombre)
        if not medidas:
            return None, None
    mejor = None
    for s, m in medidas.items():  # lo mejor que se midió con la hoja de firmas en impar
        if m.pagina_final and m.pagina_final % 2 == 0 and m.llenado_final >= 0.5:
            c = _costo(s, m.llenado_final, ideal) + (0 if minimo <= m.llenado_final <= maximo else 0.5)
            if mejor is None or c < mejor[0]:
                mejor = (c, s, m)
    if mejor is not None:
        return mejor[1], mejor[2]
    return None, None


def _margen_arriba(doc) -> float:
    sect = doc.element.body.find(qn("w:sectPr"))
    mg = sect.find(qn("w:pgMar")) if sect is not None else None
    try:
        return abs(float(mg.get(qn("w:top")))) / 20
    except (TypeError, ValueError, AttributeError):
        return 70.85
