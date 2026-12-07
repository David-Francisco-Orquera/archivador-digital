"""Llenar una plantilla de Word con campos {{CAMPO}} y juntar varios Word en uno para imprimir.

Origen: invitaciones/inv/nucleo.py (oficios de invitación, probado con la plantilla real de David).
Reemplaza el campo aunque Word lo haya partido en varios pedazos (runs) y conserva la letra
del pedazo donde empieza. Busca en párrafos, tablas (también anidadas), encabezados y pies.

Uso:
    from piezas import plantilla_word as pw
    pw.campos_en_plantilla("plantilla.docx")              -> {'NOMBRE', 'FECHA', ...}
    doc = pw.llenar("plantilla.docx", {"NOMBRE": "Ana", "FECHA": "21 de noviembre de 2026"})
    doc.save("salida.docx")
    todos = pw.juntar([doc1, doc2, doc3])                   # cada uno empieza en hoja nueva
    todos.save("TODOS (para imprimir).docx")
Campos: letras MAYÚSCULAS y guion bajo, p. ej. {{NOMBRE_COMPLETO}}.
"""
from __future__ import annotations

import copy
import re
from pathlib import Path

import docx
from docx.oxml import OxmlElement

PATRON = re.compile(r"\{\{\s*([A-Z_0-9]+)\s*\}\}")


def todos_los_parrafos(d):
    """Párrafos del cuerpo, de tablas (anidadas), encabezados y pies de página."""
    def de_contenedor(c):
        yield from c.paragraphs
        for t in c.tables:
            for fila in t.rows:
                for celda in fila.cells:
                    yield from de_contenedor(celda)
    yield from de_contenedor(d)
    for s in d.sections:
        for parte in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                      s.even_page_header, s.even_page_footer):
            if parte is not None and not parte.is_linked_to_previous:
                yield from de_contenedor(parte)


def campos_en_plantilla(ruta: str | Path) -> set[str]:
    d = docx.Document(str(ruta))
    return {m.group(1) for p in todos_los_parrafos(d) for m in PATRON.finditer(p.text)}


def reemplazar_en_parrafo(p, valores: dict) -> None:
    """Reemplaza cada {{CAMPO}} que esté en valores (los demás quedan como están)."""
    for _ in range(200):
        runs = p.runs
        texto = "".join(r.text for r in runs)
        m = next((c for c in PATRON.finditer(texto) if c.group(1) in valores), None)
        if not m:
            return
        ini, fin = m.span()
        pos, primero = 0, True
        for r in runs:
            a, b = pos, pos + len(r.text)
            pos = b
            if b <= ini or a >= fin:
                continue
            t = r.text
            antes = t[:max(0, ini - a)]
            despues = t[max(0, fin - a):] if fin < b else ""
            if primero:
                r.text = antes + str(valores[m.group(1)]) + despues
                primero = False
            else:
                r.text = despues


def llenar(plantilla: str | Path, valores: dict) -> docx.Document:
    d = docx.Document(str(plantilla))
    for p in todos_los_parrafos(d):
        if "{{" in p.text:
            reemplazar_en_parrafo(p, valores)
    return d


def faltantes(doc: docx.Document) -> set[str]:
    """Campos que quedaron sin llenar (para avisar antes de guardar)."""
    return {m.group(1) for p in todos_los_parrafos(doc) for m in PATRON.finditer(p.text)}


def juntar(documentos: list) -> docx.Document:
    """Un solo Word con todos, cada uno en hoja nueva (sin hojas en blanco entre medio)."""
    base = documentos[0]
    cuerpo = base.element.body
    sect = cuerpo.sectPr
    for d in documentos[1:]:
        elementos = [el for el in d.element.body if not el.tag.endswith("}sectPr")]
        for k, el in enumerate(elementos):
            nuevo = copy.deepcopy(el)
            if k == 0 and nuevo.tag.endswith("}p"):
                nuevo.get_or_add_pPr().insert(0, OxmlElement("w:pageBreakBefore"))
            if sect is not None:
                sect.addprevious(nuevo)
            else:
                cuerpo.append(nuevo)
    return base
