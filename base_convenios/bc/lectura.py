"""Saca el texto de un convenio: Word (.docx / .doc), PDF con texto o PDF escaneado (OCR con Tesseract).

Para un convenio solo hacen falta la primera parte (número, título, comparecientes) y la última
(firmas). En los escaneados se pasa OCR solo a esas hojas, y si no alcanza, a unas cuantas más.
"""
from __future__ import annotations

import io
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

EXTENSIONES = {".docx", ".docm", ".doc", ".pdf"}
SIN_VENTANA = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW: nunca una ventana negra


@dataclass
class Documento:
    """Texto de un archivo, separado en hojas (en Word todo va en una sola "hoja")."""
    ruta: Path
    tipo: str = ""                 # Word / PDF / PDF escaneado
    hojas: list[str] = field(default_factory=list)
    total_hojas: int = 0
    ocr_hojas: list[int] = field(default_factory=list)
    error: str = ""
    _pdf: object = None

    def inicio(self, n: int) -> str:
        return "\n".join(self._hoja(i) for i in range(min(n, self.total_hojas)))

    def final(self, n: int) -> str:
        desde = max(0, self.total_hojas - n)
        return "\n".join(self._hoja(i) for i in range(desde, self.total_hojas))

    def todo(self) -> str:
        return "\n".join(self._hoja(i) for i in range(self.total_hojas))

    def _hoja(self, i: int) -> str:
        if self.hojas[i] is None:  # escaneada y todavía sin OCR
            self.hojas[i] = ocr_hoja(self._pdf, i)
            self.ocr_hojas.append(i + 1)
        return self.hojas[i]

    def cerrar(self):
        if self._pdf is not None:
            try:
                self._pdf.close()
            except Exception:  # noqa: BLE001
                pass
            self._pdf = None


# ----------------------------------------------------------------------------- Word
FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


def _texto_parrafo(p) -> str:
    """Texto de un párrafo (con sus cuadros de texto, sin la copia "Fallback" que Word guarda de ellos)."""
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
        # tablas por COLUMNAS: las firmas lado a lado (alcalde | representante) quedan cada una junta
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


def texto_docx(ruta: Path) -> str:
    """Todo el texto en orden: párrafos, tablas (firmas en tablas) y cuadros de texto."""
    import docx
    d = docx.Document(str(ruta))
    crudas: list[str] = []
    for el in d.element.body:
        _lineas_bloque(el, crudas)
    lineas: list[str] = []
    for linea in crudas:
        if not lineas or not linea.strip() or linea.strip() != lineas[-1].strip():
            lineas.append(linea)
    # encabezado (a veces el número del convenio está ahí)
    try:
        cab = [pp.text for s in d.sections[:1] for pp in s.header.paragraphs if pp.text.strip()]
        if cab:
            lineas = cab + lineas
    except Exception:  # noqa: BLE001
        pass
    return "\n".join(lineas)


def imagenes_docx(ruta: Path) -> list[bytes]:
    """Imágenes dentro del Word (por si el convenio escaneado se pegó en un Word)."""
    r = []
    with zipfile.ZipFile(ruta) as z:
        for n in sorted(z.namelist()):
            if n.startswith("word/media/") and n.lower().endswith((".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp")):
                r.append(z.read(n))
    return r


def doc_a_docx(ruta: Path) -> Path | None:
    """Los .doc antiguos se pasan a .docx con Word (si está) o LibreOffice (si está)."""
    destino = Path(tempfile.mkdtemp(prefix="bc_")) / (ruta.stem + ".docx")
    if os.name == "nt":
        word, com = None, None
        try:
            import comtypes
            import comtypes.client
            comtypes.CoInitialize()  # se llama desde el hilo que lee los archivos
            com = comtypes
            word = comtypes.client.CreateObject("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(str(ruta), False, True, False)
            doc.SaveAs2(str(destino), 16)
            doc.Close(False)
        except Exception:  # noqa: BLE001
            pass
        finally:
            try:
                if word is not None:
                    word.Quit()
            except Exception:  # noqa: BLE001
                pass
            word = None
            try:
                if com is not None:
                    com.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass
        if destino.exists():
            return destino
    lo = shutil.which("soffice") or shutil.which("libreoffice")
    if not lo and os.name == "nt":
        for c in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if Path(c).exists():
                lo = c
    if lo:
        try:
            subprocess.run([lo, "--headless", "--convert-to", "docx", "--outdir", str(destino.parent), str(ruta)],
                           capture_output=True, timeout=120, creationflags=SIN_VENTANA)
        except Exception:  # noqa: BLE001
            pass
        if destino.exists():
            return destino
    return None


# ----------------------------------------------------------------------------- OCR
def localizar_tesseract() -> str | None:
    base = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parents[2]
    candidatos = [base / "tesseract_portable" / "tesseract.exe",
                  base.parent / "tesseract_portable" / "tesseract.exe",
                  Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe"]
    for c in candidatos:
        if c.exists():
            return str(c)
    return shutil.which("tesseract")


def ocr_imagen(png: bytes, psm: int = 3) -> str:
    """OCR en español de una imagen. Llama a tesseract.exe sin abrir ninguna ventana."""
    exe = localizar_tesseract()
    if not exe:
        raise RuntimeError("No se encontró Tesseract (carpeta tesseract_portable).")
    env = dict(os.environ)
    tessdata = Path(exe).parent / "tessdata"
    if tessdata.exists():
        env["TESSDATA_PREFIX"] = str(tessdata)
    with tempfile.TemporaryDirectory(prefix="bc_ocr_") as tmp:
        img = Path(tmp) / "hoja.png"
        img.write_bytes(png)
        r = subprocess.run([exe, str(img), "stdout", "-l", "spa", "--psm", str(psm)], capture_output=True,
                           timeout=300, env=env, creationflags=SIN_VENTANA)
    return r.stdout.decode("utf-8", errors="replace")


def ocr_hoja(pdf, i: int) -> str:
    import pymupdf
    pag = pdf[i]
    pix = pag.get_pixmap(dpi=300, colorspace=pymupdf.csGRAY)
    if pix.width > 6000 or pix.height > 6000:
        pix = pag.get_pixmap(dpi=200, colorspace=pymupdf.csGRAY)
    return ocr_imagen(pix.tobytes("png"))


def _a_png(datos: bytes) -> bytes:
    from PIL import Image
    im = Image.open(io.BytesIO(datos)).convert("L")
    b = io.BytesIO()
    im.save(b, format="PNG")
    return b.getvalue()


# ----------------------------------------------------------------------------- entrada
def leer(ruta: str | Path) -> Documento:
    ruta = Path(ruta)
    ext = ruta.suffix.lower()
    doc = Documento(ruta=ruta)
    try:
        if ext in (".docx", ".docm"):
            doc.tipo = "Word"
            doc.hojas = [texto_docx(ruta)]
            if len(doc.hojas[0].strip()) < 200:  # Word con el convenio escaneado pegado como imagen
                imgs = imagenes_docx(ruta)
                if imgs:
                    doc.tipo = "Word (imagen, OCR)"
                    doc.hojas = [ocr_imagen(_a_png(b)) for b in imgs]
                    doc.ocr_hojas = list(range(1, len(imgs) + 1))
        elif ext == ".doc":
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
            hojas, escaneadas = [], 0
            for pag in pdf:
                t = pag.get_text()
                if len(t.strip()) < 60:  # sin texto: hoja escaneada, se lee con OCR solo si hace falta
                    hojas.append(None)
                    escaneadas += 1
                else:
                    hojas.append(t)
            doc.hojas = hojas
            doc.tipo = "PDF escaneado (OCR)" if escaneadas > len(hojas) / 2 else "PDF"
        else:
            doc.error = "Tipo de archivo no admitido"
    except Exception as e:  # noqa: BLE001
        doc.error = f"No se pudo abrir: {e}"
    doc.total_hojas = len(doc.hojas)
    if not doc.error and doc.total_hojas == 0:
        doc.error = "El archivo está vacío"
    return doc
