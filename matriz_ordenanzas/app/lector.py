"""Lee un informe de cumplimiento de ordenanzas (Word o PDF con texto) y lo parte en sus 7 secciones.

Resultado: Informe con `secciones[clave] = [Elemento, ...]`, donde cada elemento es un párrafo
("p", texto) o una tabla ("t", filas). Las tablas que Word corta entre páginas se vuelven a unir.
Sin ventana, para poder probarlo con pytest.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

# clave -> palabra que identifica el título de la sección (aunque cambie el número)
SECCIONES = [
    ("general", r"INFORMACION\s+GENERAL"),
    ("objeto", r"OBJETO(\s+Y\s+ALCANCE)?"),
    ("seguimiento", r"SEGUIMIENTO\s+DE\s+(LAS\s+)?OBLIGACIONES"),
    ("indicadores", r"INDICADORES(\s+Y\s+RESULTADOS)?"),
    ("dificultades", r"DIFICULTADES(\s+Y\s+ACCIONES\s+CORRECTIVAS)?"),
    ("conclusiones", r"CONCLUSIONES(\s+Y\s+RECOMENDACIONES)?"),
    ("anexos", r"ANEXOS(\s+Y\s+VALIDACION)?"),
]
TITULOS = {"general": "1. Información general", "objeto": "2. Objeto y alcance",
           "seguimiento": "3. Seguimiento de obligaciones", "indicadores": "4. Indicadores y resultados",
           "dificultades": "5. Dificultades y acciones correctivas",
           "conclusiones": "6. Conclusiones y recomendaciones", "anexos": "7. Anexos y validación"}
_TITULO = re.compile(r"^\s*(\d{1,2})\s*[\.\)\-–]?\s*(" + "|".join(p for _, p in SECCIONES) + r")\s*:?\s*$")
# Sellos de firma electrónica que se meten en el texto
_SELLO = re.compile(r"FIRMAEC|FIRMADO ELECTRONICAMENTE|VALIDAR UNICAMENTE")


def sin_tildes(t: str) -> str:
    t = unicodedata.normalize("NFD", t or "")
    return "".join(c for c in t if unicodedata.category(c) != "Mn").upper()


def unir_lineas(t: str | None) -> str:
    """Texto de una celda de PDF (cortado en renglones) -> un solo párrafo, sin perder los guiones."""
    if not t:
        return ""
    partes = [p.strip() for p in str(t).replace("\r", "\n").split("\n")]
    out = ""
    for p in partes:
        if not p:
            continue
        if not out:
            out = p
        elif out.endswith("-") and not out.endswith(" -"):
            out += p                      # IMI-PCIS-2026-\n02223-M
        elif re.match(r"^(\d+[\.\)]\s+\S|[•–]\s|NOTA\b)", p):
            out += "\n" + p               # listas numeradas: un renglón por punto
        else:
            out += " " + p
    return re.sub(r"[ \t]+", " ", out).strip()


def titulo_de(texto: str) -> str | None:
    """'3. SEGUIMIENTO DE OBLIGACIONES' -> 'seguimiento'."""
    s = sin_tildes(texto).strip()
    if len(s) > 70:
        return None
    m = _TITULO.match(s)
    if not m:
        return None
    for clave, patron in SECCIONES:
        if re.search(patron, s):
            return clave
    return None


@dataclass
class Elemento:
    tipo: str                 # "p" párrafo | "t" tabla
    texto: str = ""
    filas: list[list[str]] = field(default_factory=list)
    hoja: int = 0
    arriba_de_hoja: bool = False   # tabla que empieza arriba de la hoja (posible continuación)


@dataclass
class Informe:
    ruta: Path
    tipo: str = ""
    error: str = ""
    titulo: str = ""
    secciones: dict[str, list[Elemento]] = field(default_factory=dict)

    @property
    def nombre(self) -> str:
        return self.ruta.name

    def parrafos(self, clave: str) -> list[str]:
        return [e.texto for e in self.secciones.get(clave, []) if e.tipo == "p" and e.texto.strip()]

    def tablas(self, clave: str) -> list[list[list[str]]]:
        return [e.filas for e in self.secciones.get(clave, []) if e.tipo == "t"]


# ------------------------------------------------------------------ Word
def _elementos_docx(ruta: Path) -> list[Elemento]:
    import docx
    from docx.oxml.ns import qn
    d = docx.Document(str(ruta))
    out: list[Elemento] = []

    def texto_de(el) -> str:
        partes = []
        for p in el.iter(qn("w:p")):
            t = "".join(x.text or "" for x in p.iter(qn("w:t")))
            if t.strip():
                partes.append(t.strip())
        return "\n".join(partes)

    for el in d.element.body.iterchildren():
        if el.tag == qn("w:p"):
            t = texto_de(el)
            if t.strip():
                out.append(Elemento("p", unir_lineas(t)))
        elif el.tag == qn("w:tbl"):
            filas = []
            for tr in el.iter(qn("w:tr")):
                celdas = []
                for tc in tr.iterchildren(qn("w:tc")):
                    span = tc.find(qn("w:tcPr") + "/" + qn("w:gridSpan"))
                    celdas.append(unir_lineas(texto_de(tc)))
                    _ = span   # celdas combinadas a lo ancho cuentan como una
                if any(c for c in celdas):
                    filas.append(celdas)
            # Un título de sección dentro de una tabla (fila de una sola celda)
            resto = []
            for f in filas:
                no_vacias = [c for c in f if c]
                if len(set(no_vacias)) == 1 and titulo_de(no_vacias[0]):
                    if resto:
                        out.append(Elemento("t", filas=resto))
                        resto = []
                    out.append(Elemento("p", no_vacias[0]))
                else:
                    resto.append(f)
            if resto:
                out.append(Elemento("t", filas=resto))
    return out


# ------------------------------------------------------------------ PDF
def _elementos_pdf(ruta: Path) -> list[Elemento]:
    import pdfplumber
    out: list[Elemento] = []
    with pdfplumber.open(str(ruta)) as pdf:
        paginas = []
        for n, pag in enumerate(pdf.pages):
            tablas = pag.find_tables()
            extraidas = [_columna_izquierda(pag, t) for t in tablas]
            cajas = [caja for _, caja in extraidas]

            def fuera(obj, cajas=cajas):
                cx = (obj["x0"] + obj["x1"]) / 2
                cy = (obj["top"] + obj["bottom"]) / 2
                return not any(x0 - 1 <= cx <= x1 + 1 and y0 - 1 <= cy <= y1 + 1 for x0, y0, x1, y1 in cajas)
            lineas = [(ln["top"], ln["text"]) for ln in pag.filter(fuera).extract_text_lines()
                      if ln["text"].strip()]
            items = [(caja[1], "t", filas) for filas, caja in extraidas] + [(y, "p", tx) for y, tx in lineas]
            items.sort(key=lambda x: x[0])
            paginas.append((n, pag.height, items))
    # Encabezados y pies que se repiten en todas las hojas: fuera
    from collections import Counter
    cuenta = Counter(tx.strip() for _, _, items in paginas for _, k, tx in items if k == "p")
    repetidos = {t for t, c in cuenta.items() if len(paginas) > 1 and c >= max(2, len(paginas) // 2 + 1)}
    for n, alto, items in paginas:
        primero = True
        bloque: list[str] = []

        def soltar():
            if bloque:
                out.append(Elemento("p", unir_lineas("\n".join(bloque)), hoja=n + 1))
                bloque.clear()
        for y, k, cont in items:
            if k == "p":
                t = cont.strip()
                if t in repetidos or _SELLO.search(sin_tildes(t)):
                    continue
                if titulo_de(t):
                    soltar()
                    out.append(Elemento("p", t, hoja=n + 1))
                elif re.match(r"^(\d+[\.\)]\s|NOTA\b|Fecha\s*:)", t, re.I):
                    soltar()
                    bloque.append(t)
                else:
                    bloque.append(t)
                primero = False
            else:
                soltar()
                filas = [[unir_lineas(c) for c in fila] for fila in cont]
                filas = [[("" if _SELLO.search(sin_tildes(c)) else c) for c in f] for f in filas]
                filas = [f for f in filas if any(f)]
                out.append(Elemento("t", filas=filas, hoja=n + 1, arriba_de_hoja=primero))
                primero = False
        soltar()
    return out


def _columna_izquierda(pag, tabla) -> tuple[list[list[str]], tuple]:
    """Cuando una tabla sigue en la hoja siguiente y su primera columna quedó sin bordes, pdfplumber
    no la ve y ese texto (p. ej. el artículo) sale suelto a la izquierda. Se lo devuelve a su fila."""
    filas = tabla.extract()
    x0, y0, x1, y1 = tabla.bbox
    if x0 < 110:
        return filas, tabla.bbox
    palabras = [w for w in pag.extract_words()
                if w["x1"] <= x0 + 1 and w["x0"] > 40 and y0 - 2 <= (w["top"] + w["bottom"]) / 2 <= y1 + 2]
    if not palabras:
        return filas, tabla.bbox
    renglones = [r.bbox for r in tabla.rows] or [tabla.bbox]
    nuevas = []
    for i, fila in enumerate(filas):
        caja_r = renglones[i] if i < len(renglones) else tabla.bbox
        ry0, ry1 = caja_r[1], caja_r[3]
        dentro = sorted((w for w in palabras if ry0 - 2 <= (w["top"] + w["bottom"]) / 2 <= ry1 + 2),
                        key=lambda w: (round(w["top"]), w["x0"]))
        lineas: list[list[str]] = []
        ultimo = None
        for w in dentro:
            if ultimo is None or abs(w["top"] - ultimo) > 3:
                lineas.append([])
                ultimo = w["top"]
            lineas[-1].append(w["text"])
        nuevas.append(["\n".join(" ".join(ln) for ln in lineas)] + list(fila))
    caja = (min(w["x0"] for w in palabras) - 1, y0, x1, y1)
    return nuevas, caja


# ------------------------------------------------------------------ armar secciones
def _es_encabezado(fila: list[str]) -> bool:
    s = sin_tildes(" ".join(fila))
    return bool(re.search(r"ARTICULO|OBLIGACION|RESULTADO|FUENTE|DIFICULTAD|CAUSA|CAMPO|INFORMACION", s)) \
        and len(s) < 200


def _unir_continuacion(previa: Elemento, nueva: Elemento) -> None:
    """Pega la tabla que Word cortó en la hoja siguiente a la anterior."""
    filas = list(nueva.filas)
    if filas and previa.filas and _es_encabezado(filas[0]) and _es_encabezado(previa.filas[0]):
        filas = filas[1:]                         # encabezado repetido
    if filas and previa.filas:
        f0, ult = filas[0], previa.filas[-1]
        vacias = sum(1 for c in f0 if not c.strip())
        empieza_minuscula = bool(f0 and f0[0][:1].islower())
        if len(f0) == len(ult) and (vacias or empieza_minuscula):
            previa.filas[-1] = [(a + " " + b).strip() if b else a for a, b in zip(ult, f0)]
            filas = filas[1:]
    previa.filas.extend(filas)


def armar(ruta: str | Path) -> Informe:
    ruta = Path(ruta)
    inf = Informe(ruta=ruta)
    ext = ruta.suffix.lower()
    try:
        if ext in (".docx", ".docm"):
            inf.tipo = "Word"
            elementos = _elementos_docx(ruta)
        elif ext == ".pdf":
            inf.tipo = "PDF"
            elementos = _elementos_pdf(ruta)
        elif ext == ".doc":
            from piezas.office import doc_a_docx
            nuevo = doc_a_docx(ruta)
            if not nuevo:
                inf.error = "Word antiguo (.doc): ábralo en Word y guárdelo como .docx"
                return inf
            inf.tipo = "Word (.doc)"
            elementos = _elementos_docx(nuevo)
        else:
            inf.error = "Solo se leen informes en Word (.docx) o PDF."
            return inf
    except Exception as e:  # noqa: BLE001
        inf.error = f"No se pudo abrir: {e}"
        return inf
    if not any(e.texto.strip() or e.filas for e in elementos):
        inf.error = "No tiene texto (¿PDF escaneado?). Pida el informe en Word o en PDF firmado."
        return inf

    actual = "_inicio"
    inf.secciones = {actual: []}
    for e in elementos:
        clave = titulo_de(e.texto) if e.tipo == "p" else None
        if clave:
            actual = clave
            inf.secciones.setdefault(actual, [])
            continue
        lista = inf.secciones.setdefault(actual, [])
        if e.tipo == "t" and lista and lista[-1].tipo == "t" and (e.arriba_de_hoja or e.hoja == lista[-1].hoja):
            _unir_continuacion(lista[-1], e)
        elif e.tipo == "p" and lista and lista[-1].tipo == "p" and e.texto[:1].islower():
            lista[-1].texto += " " + e.texto          # párrafo cortado por el cambio de hoja
        else:
            lista.append(e)
    inicio = inf.parrafos("_inicio")
    inf.titulo = " ".join(inicio[:2])[:200]
    if len([k for k in inf.secciones if k != "_inicio"]) < 2:
        inf.error = "No parece un informe de cumplimiento de ordenanzas (no se hallaron sus secciones 1 a 7)."
    return inf
