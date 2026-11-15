"""Pruebas de paginas repetidas y orden automatico de paginas."""
from __future__ import annotations

import logging
import random

import openpyxl
import pymupdf as fitz
import pytest

from config.cargador import cargarConfig
from salida.lote import procesarLote
from salida.revision import ErrorRevision, LoteRevision
from segmentacion.ordenador import (calcularHuellas, cargarReglasOrden, claveQuipux,
                                    compararPaginas)
from segmentacion.segmentador import Segmentador, textoPaginas

_SILABAS = ["ca", "mi", "no", "ra", "te", "lo", "sa", "pe", "du", "vi", "ro", "ga", "ne", "fu", "li"]


def _cuerpo(semilla: int, n: int = 70) -> str:
    """Texto de relleno distinto para cada semilla (palabras inventadas)."""
    r = random.Random(semilla)
    palabras = ["".join(r.choice(_SILABAS) for _ in range(r.randint(2, 4))) for _ in range(n)]
    return " ".join(palabras) + "."


def _oficio(numero: str, k: int, n: int, semilla: int, primera: bool) -> str:
    cab = f"OFICIO Nro. {numero}\nIbarra, 20 de abril de 2021\n"
    if primera:
        cab += "Señor\nJuan García\nDe mi consideración:\n"
    return cab + _cuerpo(semilla) + f"\nPágina {k} de {n}"


A, B, C = "IMI-OC-2021-00098-O", "IMI-OC-2021-00120-O", "IMI-OC-2021-00131-O"


def _lote(tmp_path, monkeypatch, paginas: list[str], nombre="t"):
    from extraccion import metadatos
    monkeypatch.setattr(metadatos, "rutaTiposAprendidos", lambda: tmp_path / "aprendidos.json")
    c = cargarConfig()
    c["salida"]["carpeta"] = str(tmp_path / "salida")
    doc = fitz.open()
    for t in paginas:
        doc.new_page().insert_textbox(fitz.Rect(50, 50, 560, 800), t, fontsize=9)
    doc.save(tmp_path / f"{nombre}.pdf")
    doc.close()
    return procesarLote([tmp_path / f"{nombre}.pdf"], c, nombre_lote=nombre,
                        log=logging.getLogger("t_orden"))


def test_texto_paginas_y_clave_quipux():
    assert textoPaginas([2, 3, 4]) == "3-5"
    assert textoPaginas([0, 2, 1]) == "1, 3, 2"
    assert textoPaginas([0, 1, 5, 6]) == "1-2, 6-7"
    assert claveQuipux("IMI-OC-2021-01135-M") == claveQuipux("MI-OC-2021-01135-M") == "2021-1135-M"


def test_quita_pagina_repetida(tmp_path, monkeypatch):
    a1 = _oficio(A, 1, 1, 1, True)
    r = _lote(tmp_path, monkeypatch, [a1, a1, _oficio(B, 1, 1, 2, True)])
    assert [d["paginas_lista"] for d in r["documentos"]] == [[0], [2]]
    assert len(r["paginas_quitadas"]) == 1
    q = r["paginas_quitadas"][0]
    assert (q["pagina"], q["igual_a"], q["confianza"]) == (1, 0, "alta")
    assert any("se quitó la página 2" in n for n in r["documentos"][0]["notas"])
    hoja = openpyxl.load_workbook(r["carpeta"] / "indice.xlsx")["Páginas quitadas"]
    assert list(hoja.iter_rows(values_only=True))[1][1:3] == (2, 1)


def test_formulario_con_otros_numeros_no_es_repetido():
    seg, reglas = Segmentador(), cargarReglasOrden()
    base = "ACTA DE ENTREGA\n" + _cuerpo(5)
    h = calcularHuellas([base + " cedula 1002003001 monto 1500,25 fecha 12/03/2021",
                         base + " cedula 1709988776 monto 980,10 fecha 15/04/2021",
                         base + " cedula 1002003001 monto 1500,25 fecha 12/03/2021"], seg, reglas)
    assert compararPaginas(h[0], h[1], reglas)[0] in (None, "media")  # nunca se quita sola
    assert compararPaginas(h[0], h[2], reglas)[0] == "alta"


def test_pagina_suelta_vuelve_a_su_oficio_por_numero_quipux(tmp_path, monkeypatch):
    paginas = [_oficio(A, 1, 2, 1, True), _oficio(B, 1, 1, 2, True), _oficio(A, 2, 2, 3, False)]
    r = _lote(tmp_path, monkeypatch, paginas)
    assert [d["paginas_lista"] for d in r["documentos"]] == [[0, 2], [1]]
    assert r["documentos"][0]["paginas"] == "1, 3"
    assert any("tiene el número" in n for n in r["documentos"][0]["notas"])


def test_ordena_por_numeracion(tmp_path, monkeypatch):
    paginas = [_oficio(C, 1, 3, 1, True), _oficio(C, 3, 3, 3, False), _oficio(C, 2, 3, 2, False)]
    r = _lote(tmp_path, monkeypatch, paginas)
    assert [d["paginas_lista"] for d in r["documentos"]] == [[0, 2, 1]]
    pdf = fitz.open(r["carpeta"] / r["documentos"][0]["carpeta"] / r["documentos"][0]["archivo"])
    assert ["Página 1 de 3" in pdf[0].get_text(), "Página 2 de 3" in pdf[1].get_text(),
            "Página 3 de 3" in pdf[2].get_text()] == [True, True, True]
    pdf.close()


def test_firma_va_al_final_con_revision(tmp_path, monkeypatch):
    con_firma = (f"OFICIO Nro. {C}\nIbarra, 20 de abril de 2021\n" + _cuerpo(7)
                 + "\nAtentamente,\nDocumento firmado electrónicamente\nIng. Pedro Pérez")
    sin_firma = f"OFICIO Nro. {C}\nIbarra, 20 de abril de 2021\n" + _cuerpo(8)
    r = _lote(tmp_path, monkeypatch, [
        f"OFICIO Nro. {C}\nIbarra, 20 de abril de 2021\nSeñor\nJuan García\nDe mi consideración:\n"
        + _cuerpo(6), con_firma, sin_firma])
    d = r["documentos"][0]
    assert d["paginas_lista"] == [0, 2, 1]
    assert d["estado"] == "pendiente" and any("confirme el orden" in m for m in d["motivos"])


def test_revision_mover_quitar_y_restaurar(tmp_path, monkeypatch):
    a1 = _oficio(A, 1, 1, 1, True)
    r = _lote(tmp_path, monkeypatch, [a1, a1, _oficio(B, 1, 1, 2, True), _cuerpo(9)])
    lote = LoteRevision(r["carpeta"], ruta_bd=tmp_path / "c.sqlite")
    b = lote.documentos[1]
    assert b["paginas_lista"] == [2, 3]
    lote.moverDentro(b["id"], 3, -1)
    assert lote.doc(b["id"])["paginas_lista"] == [3, 2] and lote.doc(b["id"])["paginas"] == "4, 3"
    with pytest.raises(ErrorRevision):
        lote.moverDentro(b["id"], 3, -1)
    lote.quitarPagina(b["id"], 3)
    assert lote.doc(b["id"])["paginas_lista"] == [2]
    assert {q["pagina"] for q in lote.quitadasDe(b)} == {1, 3}
    a = lote.documentos[0]
    lote.restaurarPagina(a["id"], 1)
    assert lote.doc(a["id"])["paginas_lista"] == [0, 1]
    # se conserva al recargar
    otra = LoteRevision(r["carpeta"], ruta_bd=tmp_path / "c.sqlite")
    assert {q["pagina"] for q in otra.quitadasDe(otra.documentos[0])} == {3}
    otra.quitarDocumento(otra.documentos[1]["id"])
    assert len(otra.documentos) == 1
