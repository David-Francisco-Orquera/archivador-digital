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
WD_LINEA_EXACTA = 4
WD_POS_VERTICAL = 6
WD_IR_PAGINA = 1
# Las firmas ya empiezan siempre en hoja propia ("Para constancia…" queda en la hoja anterior,
# con la cláusula décima segunda). Si el total sale par:
# 1) se junta o se abre un poco el espacio de los renglones vacíos (igual en todo el convenio);
# 2) si no alcanza, se pasa a página nueva una cláusula (de la más cercana al final hacia atrás).
# De todas las formas que dejan el total impar se elige la que no deja hojas casi vacías.
CORTES = ("CLÁUSULA DÉCIMA SEGUNDA", "CLÁUSULA DÉCIMA PRIMERA", "CLÁUSULA DÉCIMA.", "CLÁUSULA NOVENA",
          "CLÁUSULA OCTAVA", "CLÁUSULA SEPTIMA", "CLÁUSULA SÉPTIMA", "CLÁUSULA SEXTA")
JUNTAR = (10, 9, 8, 7)       # alto en puntos de los renglones vacíos (normal ≈ 12,6)
ABRIR = (15, 17, 19)
BUENO = 0.6                   # ninguna hoja con menos de 60 % ocupado: se acepta sin probar más
FINAL = "Para constancia y conformidad"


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


class Paginas:
    """Lo que se le pide a Word sobre el documento abierto."""

    def __init__(self, documento):
        self.d = documento
        self._vacios = None
        try:  # medir posiciones necesita la vista de diseño de impresión
            documento.ActiveWindow.View.Type = 3
        except Exception:  # noqa: BLE001
            pass

    def total(self) -> int:
        self.d.Repaginate()
        return int(self.d.ComputeStatistics(WD_STAT_PAGES))

    def llenado(self, n: int) -> list[float]:
        """Qué parte de cada hoja está ocupada (de la 1 a la n-1; la n es la de firmas)."""
        ps = self.d.PageSetup
        arriba = float(ps.TopMargin)
        alto = float(ps.PageHeight) - arriba - float(ps.BottomMargin)
        r = []
        for p in range(1, n):
            inicio = self.d.GoTo(WD_IR_PAGINA, 1, p + 1).Start
            y = float(self.d.Range(inicio - 1, inicio - 1).Information[WD_POS_VERTICAL])
            r.append(max(0.0, min(1.0, (y - arriba + 14) / alto)))
        return r

    def _renglones_vacios(self) -> list:
        if self._vacios is None:
            fin = self._buscar(FINAL)
            limite = fin[0] if fin else 10 ** 9
            self._vacios = []
            ps = self.d.Paragraphs
            for i in range(1, int(ps.Count) + 1):
                p = ps.Item(i)
                r = p.Range
                if int(r.Start) >= limite:
                    break
                if not str(r.Text).strip() and int(r.Tables.Count) == 0:
                    self._vacios.append((p, int(p.Format.LineSpacingRule), float(p.Format.LineSpacing)))
        return self._vacios

    def espacio(self, puntos: float | None) -> None:
        """Alto fijo para todos los renglones vacíos del cuerpo; None deja el original."""
        for p, regla, valor in self._renglones_vacios():
            f = p.Format
            if puntos is None:
                if regla in (3, 4, 5):
                    f.LineSpacingRule = regla
                    f.LineSpacing = valor
                else:
                    f.LineSpacingRule = regla
            else:
                f.LineSpacingRule = WD_LINEA_EXACTA
                f.LineSpacing = float(puntos)

    def _buscar(self, texto: str):
        rango = self.d.Content
        f = rango.Find
        f.ClearFormatting()
        f.Text = texto
        f.Forward = True
        f.Wrap = 0
        f.MatchCase = True
        ultimo = None
        while f.Execute():  # el último que aparezca (las cláusulas del final)
            ultimo = (int(rango.Start), int(rango.End))
            rango.Collapse(0)
        return ultimo

    def salto(self, texto: str, poner: bool) -> bool:
        lugar = self._buscar(texto)
        if lugar is None:
            return False
        self.d.Range(*lugar).Paragraphs.Item(1).Format.PageBreakBefore = bool(poner)
        return True

    def hoja_en_blanco(self) -> bool:
        """Último recurso: una hoja en blanco antes de la hoja de firmas."""
        lugar = self._buscar(FINAL)
        if lugar is None:
            return False
        inicio = self.d.Range(*lugar).Paragraphs.Item(1).Next(1).Range  # primer renglón de la hoja de firmas
        inicio.Collapse(1)
        inicio.InsertBreak(WD_PAGE_BREAK)
        self._vacios = None
        return True


def nota(llenado: list[float]) -> float:
    """La hoja menos ocupada (la última antes de las firmas puede ir a medias sin problema)."""
    if not llenado:
        return 1.0
    return min(llenado[:-1] + [min(1.0, llenado[-1] * 2.5)])


def impar(pg) -> tuple[int, str]:
    """Deja el total impar eligiendo la forma más pareja. Devuelve (páginas, qué se hizo)."""
    n = pg.total()
    if n % 2 == 1:
        return n, ""
    mejor = None  # (nota, aplicar, texto)

    def probar(aplicar, deshacer, texto) -> bool:
        nonlocal mejor
        try:
            aplicar()
            m = pg.total()
        except Exception:  # noqa: BLE001 - si Word no deja, se prueba la forma siguiente
            log.exception("ajuste de páginas")
            try:
                deshacer()
            except Exception:  # noqa: BLE001
                pass
            return False
        listo = False
        if m % 2 == 1:
            try:
                x = nota(pg.llenado(m))
            except Exception:  # noqa: BLE001
                log.exception("no se pudo medir las hojas")
                x = BUENO  # sin poder medir, se queda con la primera forma que sirve
            if mejor is None or x > mejor[0]:
                mejor = (x, aplicar, texto)
            listo = True
        deshacer()
        return listo

    juntar = "Se juntó un poco el espacio entre párrafos para terminar en página impar."
    abrir = "Se abrió un poco el espacio entre párrafos para terminar en página impar."
    for puntos in JUNTAR:
        if probar(lambda p=puntos: pg.espacio(p), lambda: pg.espacio(None), juntar):
            break
    if mejor is None or mejor[0] < BUENO:
        for puntos in ABRIR:
            if probar(lambda p=puntos: pg.espacio(p), lambda: pg.espacio(None), abrir):
                break
    if mejor is None or mejor[0] < BUENO:
        for texto in CORTES:
            if pg.salto(texto, False) and probar(lambda t=texto: pg.salto(t, True), lambda t=texto: pg.salto(t, False),
                                                f"Se pasó \"{texto}…\" a una página nueva para terminar en página impar."):
                if mejor[0] >= BUENO:
                    break
    if mejor is not None:
        mejor[1]()
        return pg.total(), mejor[2]
    if pg.hoja_en_blanco():
        return pg.total(), "Se dejó una hoja en blanco antes de la hoja de firmas para terminar en página impar."
    return n, ""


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
        n, ajuste = impar(Paginas(documento))
        documento.Fields.Update()
        documento.Save()
        pdf = ""
        if ruta_pdf:
            pdf = str(Path(ruta_pdf).resolve())
            documento.ExportAsFixedFormat(pdf, WD_EXPORT_PDF)
        return {"paginas": n, "impar": n % 2 == 1, "ajuste": ajuste, "pdf": pdf}
    finally:
        _cerrar(word, documento)
