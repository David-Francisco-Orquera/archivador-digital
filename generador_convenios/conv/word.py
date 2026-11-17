"""Usa el Word instalado en la computadora (sin abrirlo a la vista) para:

- contar las páginas reales del convenio y dejarlo con un número IMPAR de páginas, como el modelo
  (la última hoja termina en página impar y queda espacio libre al final);
- sacar un PDF para la previsualización.

Si la computadora no tiene Word, el convenio se genera igual y se avisa que hay que revisar las
páginas a mano.
"""
from __future__ import annotations

import logging
import os
from pathlib import Path

log = logging.getLogger("convenios")

WD_STAT_PAGES = 2
WD_EXPORT_PDF = 17
WD_PAGE_BREAK = 7
# Lugares donde se puede empezar página nueva para que el total quede impar (del final hacia atrás).
# Siempre queda el bloque de firmas junto con el último párrafo, como en el modelo.
CORTES = ("Para constancia y conformidad", "CLÁUSULA DÉCIMA SEGUNDA", "REPRESENTANTE DE LA VIA",
          "EL GAD MUNICIPAL DE IBARRA", "CLÁUSULA DÉCIMA PRIMERA", "CLÁUSULA DÉCIMA ")


class SinWord(RuntimeError):
    pass


def _abrir_word():
    if os.name != "nt":
        raise SinWord("Word solo existe en Windows.")
    try:
        import comtypes
        import comtypes.client
        comtypes.CoInitialize()
        word = comtypes.client.CreateObject("Word.Application", dynamic=True)
    except Exception as e:  # noqa: BLE001
        raise SinWord(f"No se pudo abrir Word: {e}") from e
    word.Visible = False
    word.DisplayAlerts = 0
    return word


def _cerrar(word, documento=None, guardar=False):
    try:
        if documento is not None:
            documento.Close(-1 if guardar else 0)
    except Exception:  # noqa: BLE001
        log.exception("cerrar documento")
    try:
        word.Quit(0)
    except Exception:  # noqa: BLE001
        log.exception("cerrar Word")
    try:
        import comtypes
        comtypes.CoUninitialize()
    except Exception:  # noqa: BLE001
        pass


def _paginas(documento) -> int:
    documento.Repaginate()
    return int(documento.ComputeStatistics(WD_STAT_PAGES))


def _salto_antes(documento, texto: str, poner: bool) -> bool:
    rango = documento.Content
    f = rango.Find
    f.ClearFormatting()
    f.Text = texto
    f.Forward = True
    f.Wrap = 0
    f.MatchCase = True
    ultimo = None
    while f.Execute():  # el último que aparezca (las cláusulas del final)
        ultimo = (rango.Start, rango.End)
        rango.Collapse(0)
    if ultimo is None:
        return False
    r = documento.Range(ultimo[0], ultimo[1])
    r.Paragraphs.Item(1).Format.PageBreakBefore = bool(poner)
    return True


def ajustar_paginas(ruta_docx: str | Path, ruta_pdf: str | Path | None = None) -> dict:
    """Deja el convenio con número impar de páginas y, si se pide, exporta el PDF.

    Devuelve {'paginas': n, 'impar': bool, 'ajuste': texto o '', 'pdf': ruta o ''}.
    Lanza SinWord si no hay Word.
    """
    ruta_docx = str(Path(ruta_docx).resolve())
    word = _abrir_word()
    documento = None
    try:
        documento = word.Documents.Open(ruta_docx, False, False, False)
        n = _paginas(documento)
        ajuste = ""
        if n % 2 == 0:
            for texto in CORTES:
                if not _salto_antes(documento, texto, True):
                    continue
                n2 = _paginas(documento)
                if n2 % 2 == 1:
                    n, ajuste = n2, f"Se pasó \"{texto}…\" a una página nueva para terminar en página impar."
                    break
                _salto_antes(documento, texto, False)
            else:  # último recurso: una página libre al final
                fin = documento.Content
                fin.Collapse(0)
                fin.InsertBreak(WD_PAGE_BREAK)
                n = _paginas(documento)
                ajuste = "Se agregó una página en blanco al final para terminar en página impar."
        documento.Fields.Update()
        documento.Save()
        pdf = ""
        if ruta_pdf:
            pdf = str(Path(ruta_pdf).resolve())
            documento.ExportAsFixedFormat(pdf, WD_EXPORT_PDF)
        return {"paginas": n, "impar": n % 2 == 1, "ajuste": ajuste, "pdf": pdf}
    finally:
        _cerrar(word, documento)
