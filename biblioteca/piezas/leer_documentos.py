"""Sacar el texto de Word (.docx/.doc), PDF con texto y PDF escaneado (OCR solo en las hojas que se piden).

Origen: base_convenios/bc/lectura.py (probado con convenios reales en Word, PDF y escaneados).
Lee tablas por columnas (firmas lado a lado quedan juntas), cuadros de texto sin duplicar,
encabezado de la primera sección y Word con el escaneado pegado como imagen.

Uso:
    from piezas.leer_documentos import leer
    d = leer("convenio.pdf")
    d.error            -> '' si se pudo abrir
    d.tipo             -> 'Word' / 'PDF' / 'PDF escaneado (OCR)' / ...
    d.inicio(2)        # texto de las 2 primeras hojas (OCR solo de esas, si son escaneadas)
    d.final(1)         # texto de la última hoja
    d.todo()
    d.cerrar()         # suelta el PDF (también se suelta solo al cerrar el programa)
"""
from __future__ import annotations

import shutil
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from . import cierre, ocr

EXTENSIONES = {".docx", ".docm", ".doc", ".pdf"}


@dataclass
class Documento:
    ruta: Path
    tipo: str = ""
    hojas: list = field(default_factory=list)   # str, o None si es escaneada y aún sin OCR
    total_hojas: int = 0
    ocr_hojas: list[int] = field(default_factory=list)
    error: str = ""
    _pdf: object = None

    def inicio(self, n: int) -> str:
        return "\n".join(self.hoja(i) for i in range(min(n, self.total_hojas)))

    def final(self, n: int) -> str:
        return "\n".join(self.hoja(i) for i in range(max(0, self.total_hojas - n), self.total_hojas))

    def todo(self) -> str:
        return "\n".join(self.hoja(i) for i in range(self.total_hojas))

    def hoja(self, i: int) -> str:
        if self.hojas[i] is None:
            self.hojas[i] = ocr.ocr_pagina_pdf(self._pdf, i)
            self.ocr_hojas.append(i + 1)
        return self.hojas[i]

    def cerrar(self):
        if self._pdf is not None:
            try:
                self._pdf.close()
            except Exception:  # noqa: BLE001
                pass
            self._pdf = None
            cierre.quitar_accion(self.cerrar)


# ----------------------------------------------------------------------------- Word
FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


def _texto_parrafo(p) -> str:
    from docx.oxml.ns import qn
    saltar = {id(x) for fb in p.iter(FALLBACK) for x in fb.iter()}
    partes = []
    for el in p.iter():
        if id(el) in saltar:
            continue
        if el.tag == qn("w:t") and el.text:
            partes.append(el.text)
        elif el.tag == qn("w:tab"):
            partes.append(" ")
        elif el.tag in (qn("w:br"), qn("w:cr")):
            partes.append("\n")
        elif el.tag == qn("w:p") and el is not p:
            partes.append("\n")
    return "".join(partes)


def _lineas_bloque(el, lineas: list[str]):
    from docx.oxml.ns import qn
    if el.tag == qn("w:p"):
        lineas.extend(_texto_parrafo(el).split("\n"))
    elif el.tag == qn("w:tbl"):
        filas = [[tc for tc in tr.iter(qn("w:tc")) if tc.getparent() is tr] for tr in el.iter(qn("w:tr"))
                 if tr.getparent() is el]
        ancho = max((len(f) for f in filas), default=0)
        for j in range(ancho):
            for f in filas:
                if j < len(f):
                    for hijo in f[j]:
                        _lineas_bloque(hijo, lineas)
            lineas.append("")
    elif el.tag in (qn("w:sdt"), qn("w:sdtContent"), qn("w:customXml"), qn("w:smartTag")):
        for hijo in el:
            _lineas_bloque(hijo, lineas)


def texto_docx(ruta: str | Path) -> str:
    import docx
    d = docx.Document(str(ruta))
    crudas: list[str] = []
    for el in d.element.body:
        _lineas_bloque(el, crudas)
    lineas: list[str] = []
    for linea in crudas:
        if not lineas or not linea.strip() or linea.strip() != lineas[-1].strip():
            lineas.append(linea)
    try:
        cab = [pp.text for s in d.sections[:1] for pp in s.header.paragraphs if pp.text.strip()]
        lineas = cab + lineas
    except Exception:  # noqa: BLE001
        pass
    return "\n".join(lineas)


def imagenes_docx(ruta: str | Path) -> list[bytes]:
    r = []
    with zipfile.ZipFile(ruta) as z:
        for n in sorted(z.namelist()):
            if n.startswith("word/media/") and n.lower().endswith((".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp")):
                r.append(z.read(n))
    return r


def leer(ruta: str | Path, min_texto_hoja: int = 60) -> Documento:
    """Abre el archivo; las hojas escaneadas se leen con OCR recién cuando se piden."""
    ruta = Path(ruta)
    ext = ruta.suffix.lower()
    doc = Documento(ruta=ruta)
    try:
        if ext in (".docx", ".docm"):
            doc.tipo = "Word"
            doc.hojas = [texto_docx(ruta)]
            if len(doc.hojas[0].strip()) < 200:
                imgs = imagenes_docx(ruta)
                if imgs:
                    doc.tipo = "Word (imagen, OCR)"
                    doc.hojas = [ocr.ocr_imagen(ocr.a_png(b)) for b in imgs]
                    doc.ocr_hojas = list(range(1, len(imgs) + 1))
        elif ext == ".doc":
            from .office import doc_a_docx
            nuevo = doc_a_docx(ruta)
            if not nuevo:
                doc.error = "Word antiguo (.doc): ábralo en Word y guárdelo como .docx"
                return doc
            doc.tipo = "Word (.doc)"
            doc.hojas = [texto_docx(nuevo)]
            shutil.rmtree(nuevo.parent, ignore_errors=True)
        elif ext == ".pdf":
            import pymupdf
            pdf = pymupdf.open(str(ruta))
            doc._pdf = pdf
            cierre.al_cerrar(doc.cerrar)
            hojas = [None if len((t := pag.get_text()).strip()) < min_texto_hoja else t for pag in pdf]
            doc.hojas = hojas
            escaneadas = sum(h is None for h in hojas)
            doc.tipo = "PDF escaneado (OCR)" if escaneadas > len(hojas) / 2 else "PDF"
        else:
            doc.error = "Tipo de archivo no admitido"
    except Exception as e:  # noqa: BLE001
        doc.error = f"No se pudo abrir: {e}"
    doc.total_hojas = len(doc.hojas)
    if not doc.error and doc.total_hojas == 0:
        doc.error = "El archivo está vacío"
    return doc


def buscar_archivos(rutas: list[str | Path], extensiones: set[str] = EXTENSIONES) -> list[str]:
    """Archivos y carpetas (con subcarpetas) -> lista de archivos admitidos, sin temporales de Word (~$)."""
    r = []
    for x in rutas:
        p = Path(x)
        if p.is_dir():
            for f in sorted(p.rglob("*")):
                if f.is_file() and f.suffix.lower() in extensiones and not f.name.startswith(("~$", ".")):
                    r.append(str(f))
        elif p.is_file() and p.suffix.lower() in extensiones and not p.name.startswith("~$"):
            r.append(str(p))
    return r
