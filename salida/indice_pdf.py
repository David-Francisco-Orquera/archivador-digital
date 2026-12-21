"""Índice en PDF con enlaces: clic en un documento y se abre ese archivo (en la hoja justa).

Pedido de David (2026-12-04): que la carpeta de entrega y las partes para Quipux lleven un
índice en PDF donde, al hacer clic en un documento, se abra ese archivo.

- Los enlaces son RELATIVOS (solo el nombre del archivo): el índice tiene que quedar en la
  MISMA carpeta que los documentos. Si se mueve la carpeta entera, siguen funcionando.
- PDF -> enlace «ir a otro PDF» (GoToR) con la hoja; otros archivos -> «abrir archivo».
- Funciona en Adobe Acrobat Reader, Foxit, PDF-XChange y SumatraPDF. El visor de Edge o de
  Chrome no abre enlaces a otros archivos (limitación de esos visores).
"""
from __future__ import annotations

import html
import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

MARCA = "ARCHIVADOR_INDICE"   # en las palabras clave del PDF: así Quipux no lo mete en las partes
_URI = "https://enlace.archivador.invalid/"
_RE_URI = re.compile(re.escape(_URI) + r"(\d+)$")


@dataclass
class Enlace:
    texto: str
    archivo: str            # nombre del archivo, relativo a la carpeta del índice
    hoja: int = 0           # 0 = primera hoja (solo para PDF)


@dataclass
class Fila:
    celdas: list            # str o Enlace o list[Enlace] por columna
    nota: str = ""          # texto chico gris debajo de la 1.ª celda con enlace
    resaltar: bool = False  # fondo amarillo: revisar


@dataclass
class Tabla:
    titulo: str
    columnas: list[tuple[str, int]]     # (título, ancho en %)
    filas: list[Fila] = field(default_factory=list)
    vacia: str = ""


def esIndice(ruta: Path) -> bool:
    """True si el PDF es un índice hecho por el Archivador."""
    try:
        import pymupdf as fitz
        with fitz.open(str(ruta)) as d:
            return MARCA in ((d.metadata or {}).get("keywords") or "")
    except Exception:
        return False


# Letra TrueType (la que usa Word). Sin esto PyMuPDF mete «Nimbus Sans» en formato CFF y
# algunos visores (la vista previa de Quipux, 2026-12-21) muestran letras corridas:
# «%PDVNFOUP» en vez de «Documento». Arial está en todo Windows; las otras son para Linux.
_LETRAS = [
    (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
    ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
     "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
]


def _letraTrueType():
    """(Archive, css) con la letra TrueType hallada; (None, "") si no hay ninguna."""
    import os
    import pymupdf as fitz
    windir = os.environ.get("WINDIR")
    opciones = list(_LETRAS)
    if windir:
        opciones.insert(0, (os.path.join(windir, "Fonts", "arial.ttf"),
                            os.path.join(windir, "Fonts", "arialbd.ttf")))
    for normal, negrita in opciones:
        if Path(normal).is_file() and Path(negrita).is_file():
            arch = fitz.Archive()
            arch.add(Path(normal).read_bytes(), "letra.ttf")
            arch.add(Path(negrita).read_bytes(), "letra_negrita.ttf")
            css = ('@font-face { font-family: LetraIndice; src: url(letra.ttf); }\n'
                   '@font-face { font-family: LetraIndice; src: url(letra_negrita.ttf); '
                   'font-weight: bold; }\n* { font-family: LetraIndice; }\n')
            return arch, css
    return None, ""


_CSS = """
* { font-family: sans-serif; }
body { font-size: 9pt; color: #222; }
h1 { font-size: 15pt; color: #1F3864; margin: 0 0 2pt 0; }
h2 { font-size: 11pt; color: #1F3864; margin: 12pt 0 4pt 0; }
p.sub { font-size: 10pt; margin: 0 0 2pt 0; }
p.ayuda { font-size: 8pt; color: #555; margin: 4pt 0 8pt 0; }
table { border-collapse: collapse; width: 100%; }
th { background-color: #D9E2F3; font-size: 8.5pt; text-align: left; padding: 3pt;
     border: 0.5pt solid #8EA9DB; }
td { font-size: 8.5pt; padding: 3pt; border: 0.5pt solid #B4C6E7; vertical-align: top; }
td.rev { background-color: #FFF2CC; }
a { color: #0B5394; text-decoration: none; font-weight: bold; }
span.nota { font-size: 7pt; color: #777; }
"""


def _celda(valor, enlaces: list[Enlace]) -> str:
    if isinstance(valor, Enlace):
        valor = [valor]
    if isinstance(valor, list):
        partes = []
        for e in valor:
            enlaces.append(e)
            partes.append(f'<a href="{_URI}{len(enlaces) - 1}">{html.escape(e.texto)}</a>')
        return "<br/>".join(partes)
    return html.escape(str(valor or "")).replace("\n", "<br/>")


def _html(titulo: str, subtitulos: list[str], ayuda: str, tablas: list[Tabla],
          enlaces: list[Enlace]) -> str:
    h = [f"<h1>{html.escape(titulo)}</h1>"]
    h += [f'<p class="sub">{html.escape(s)}</p>' for s in subtitulos if s]
    if ayuda:
        h.append(f'<p class="ayuda">{html.escape(ayuda)}</p>')
    for t in tablas:
        if t.titulo:
            h.append(f"<h2>{html.escape(t.titulo)}</h2>")
        if not t.filas:
            if t.vacia:
                h.append(f'<p class="ayuda">{html.escape(t.vacia)}</p>')
            continue
        h.append("<table><tr>" + "".join(f'<th width="{w}%">{html.escape(c)}</th>'
                                          for c, w in t.columnas) + "</tr>")
        for f in t.filas:
            celdas = []
            nota_puesta = False
            for v in f.celdas:
                txt = _celda(v, enlaces)
                if f.nota and not nota_puesta and isinstance(v, (Enlace, list)):
                    txt += f'<br/><span class="nota">{html.escape(f.nota)}</span>'
                    nota_puesta = True
                clase = ' class="rev"' if f.resaltar else ""
                celdas.append(f"<td{clase}>{txt}</td>")
            h.append("<tr>" + "".join(celdas) + "</tr>")
        h.append("</table>")
    return "<html><body>" + "\n".join(h) + "</body></html>"


def crearIndicePdf(ruta: str | Path, titulo: str, subtitulos: list[str], tablas: list[Tabla],
                   ayuda: str = "", horizontal: bool = False) -> Path:
    """Escribe el índice. Devuelve la ruta. Los enlaces apuntan a archivos de la misma carpeta."""
    import pymupdf as fitz
    ruta = Path(ruta)
    enlaces: list[Enlace] = []
    archivo_letra, css_letra = _letraTrueType()
    story = fitz.Story(_html(titulo, subtitulos, ayuda, tablas, enlaces),
                       user_css=_CSS + css_letra, archive=archivo_letra)
    hoja = fitz.paper_rect("a4-l" if horizontal else "a4")
    caja = hoja + (40, 40, -40, -48)

    def rect_fn(n, filled):
        return hoja, caja, None

    doc = story.write_with_links(rect_fn)
    try:
        n = doc.page_count
        for i, pag in enumerate(doc):
            # las letras de un enlace salen en trozos: se juntan por renglón
            grupos: dict[tuple[int, int], fitz.Rect] = {}
            for ln in pag.get_links():
                m = _RE_URI.match(ln.get("uri") or "")
                if not m:
                    continue
                k = (int(m.group(1)), round(ln["from"].y0))
                grupos[k] = grupos[k] | ln["from"] if k in grupos else fitz.Rect(ln["from"])
            for ln in list(pag.get_links()):
                if _RE_URI.match(ln.get("uri") or ""):
                    pag.delete_link(ln)
            _textoSimple(pag)
            for (k, _), r in grupos.items():
                e = enlaces[k]
                r = r + (-1, -1, 1, 1)
                if e.archivo.lower().endswith(".pdf"):
                    pag.insert_link({"kind": fitz.LINK_GOTOR, "from": r, "file": e.archivo,
                                     "page": max(0, e.hoja), "to": fitz.Point(0, 0), "zoom": 0})
                else:
                    pag.insert_link({"kind": fitz.LINK_LAUNCH, "from": r, "file": e.archivo})
            pie = f"Página {i + 1} de {n}"
            largo = fitz.get_text_length(pie, fontname="helv", fontsize=8)
            pag.insert_text((hoja.width - 40 - largo, hoja.height - 24), pie, fontname="helv",
                            fontsize=8, color=(0.45, 0.45, 0.45))
        doc.set_metadata({"title": titulo, "keywords": MARCA, "creator": "Archivador digital",
                          "producer": "Archivador digital",
                          "creationDate": fitz.get_pdf_now(), "modDate": fitz.get_pdf_now()})
        try:
            doc.subset_fonts()      # solo las letras usadas: el índice queda liviano
        except Exception:
            pass
        datos = doc.tobytes(garbage=3, deflate=True)
    finally:
        doc.close()
    enlaces_por_nombre = {_clave(e.archivo): e.archivo for e in enlaces}
    # «ir a la hoja N entera» (/Fit); /XYZ 0 0 dejaría la vista al pie de la hoja. Se hace
    # sobre el PDF ya guardado: antes, PyMuPDF vuelve a escribir los enlaces a su manera.
    with fitz.open("pdf", datos) as doc:
        _arreglarToUnicode(doc)
        for pag in doc:
            for x in pag.get_links():
                tipo = doc.xref_get_key(x["xref"], "A/S")[1]
                if tipo in ("/GoToR", "/Launch"):
                    _nombreArchivo(doc, x["xref"], enlaces_por_nombre)
                if tipo == "/GoToR":
                    hoja = doc.xref_get_key(x["xref"], "A/D")[1].strip("[ ").split("/")[0].strip()
                    doc.xref_set_key(x["xref"], "A/D", f"[{int(hoja)} /Fit]")
        ruta.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(ruta), garbage=1, deflate=True)
    return ruta


# Arial usa la misma figura para el espacio y el espacio duro, y para el guion y el guion
# blando; PyMuPDF anota el raro y al copiar o buscar salía «Acta\xa0de» o «999\xadGPI».
_RE_UNO = re.compile(r"^(\s*<([0-9A-Fa-f]{4})>\s*(?:<\2>\s*)?)<00([aA]0|[aA][dD])>(\s*)$", re.M)


def arreglarCmap(texto: str) -> str:
    """Solo las letras sueltas (bfchar, o rango de una sola letra); los rangos no se tocan."""
    def cambio(m: re.Match) -> str:
        return m.group(1) + ("<0020>" if m.group(3).lower() == "a0" else "<002d>") + m.group(4)
    return _RE_UNO.sub(cambio, texto)


def _arreglarToUnicode(doc) -> None:
    for xref in range(1, doc.xref_length()):
        try:
            t = doc.xref_get_key(xref, "ToUnicode")
            if t[0] != "xref":
                continue
            x = int(t[1].split()[0])
            viejo = doc.xref_stream(x).decode("latin-1")
            nuevo = arreglarCmap(viejo)
            if nuevo != viejo:
                doc.update_stream(x, nuevo.encode("latin-1"))
        except Exception:
            continue


_CAMBIOS = str.maketrans({"\xa0": " ", "\xad": "-", "\u2013": "-", "\u2014": "-",
                          "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
                          "\u2022": "-", "\u2026": "...", "\u2010": "-", "\u2011": "-"})


def _textoSimple(pag) -> None:
    """Rehace todo el texto de la hoja con Helvetica básica (sin letra incrustada).

    La vista previa de Quipux (2026-12-21) muestra letras corridas con CUALQUIER letra
    incrustada tipo «Identity-H» (la que usa PyMuPDF), sea Nimbus o Arial: «%PDVNFOUP» en
    vez de «Documento». Helvetica básica la entiende todo visor. Arial y Helvetica miden
    igual, así que el texto queda en el mismo lugar. Borra los enlaces: ponerlos después."""
    import pymupdf as fitz
    trozos = []
    for b in pag.get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            for sp in ln["spans"]:
                if sp["text"].strip():
                    trozos.append(sp)
    pag.add_redact_annot(pag.rect)
    pag.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE,
                         graphics=fitz.PDF_REDACT_LINE_ART_NONE,
                         text=fitz.PDF_REDACT_TEXT_REMOVE)
    for sp in trozos:
        negrita = bool(sp["flags"] & 16) or "bold" in sp["font"].lower()
        c = sp["color"]
        color = ((c >> 16 & 255) / 255, (c >> 8 & 255) / 255, (c & 255) / 255)
        texto = sp["text"].translate(_CAMBIOS).encode("latin-1", "replace").decode("latin-1")
        pag.insert_text(sp["origin"], texto, fontname="hebo" if negrita else "helv",
                        fontsize=sp["size"], color=color)


def _clave(nombre: str) -> str:
    return nombre.encode("utf-8", "replace").hex()


def _nombreArchivo(doc, xref: int, por_nombre: dict) -> None:
    """Nombre del archivo del enlace bien escrito para Acrobat: /F en la codificación de
    Windows (cp1252: tildes y ñ) y /UF en UTF-16. PyMuPDF lo deja en UTF-8 crudo y Acrobat
    lee «ResoluciÃ³n» y dice que no encuentra el archivo."""
    crudo = doc.xref_get_key(xref, "A/F/UF")[1] or doc.xref_get_key(xref, "A/F/F")[1]
    nombre = crudo[1:-1] if crudo.startswith("(") else crudo
    # PyMuPDF devuelve el texto ya decodificado; se busca el original por si acaso
    nombre = por_nombre.get(_clave(nombre), nombre)
    f = nombre.encode("cp1252", "replace").hex().upper()
    uf = ("FEFF" + nombre.encode("utf-16-be").hex()).upper()
    doc.xref_set_key(xref, "A/F/F", f"<{f}>")
    doc.xref_set_key(xref, "A/F/UF", f"<{uf}>")


def fechaHoy() -> str:
    return datetime.now().strftime("%d/%m/%Y %H:%M")
