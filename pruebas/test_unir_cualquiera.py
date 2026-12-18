"""Unir cualquier documento del lote, aunque no esté al lado o venga de otro PDF
(David 2026-12-18: «si en la lista hay uno primerito y otro al último, que me deje escogerlos»)."""
from __future__ import annotations

import logging

import pymupdf as fitz
import pytest

from config.cargador import cargarConfig
from salida.lote import procesarLote
from salida.revision import ErrorRevision, LoteRevision

OFICIO = ("OFICIO Nro. IMI-OC-2021-00098-O\nIbarra, 20 de abril de 2021\nAsunto: Documentos\n"
          "Señor\nJuan García\nDe mi consideración:\nTexto del oficio con suficiente contenido.")
MEMO = ("MEMORANDO Nro. IMI-OC-2021-00732-M\nIbarra, 14 de abril de 2021\nPARA: Director\n"
        "ASUNTO: Designación\nTexto del memorando con contenido suficiente.")
ACTA = ("ACTA Nro. 045-2022\nIbarra, 3 de mayo de 2022\nEn la ciudad de Ibarra se reúnen las partes "
        "para dejar constancia de la entrega de la obra.")
ANEXO = "Anexo: planilla de avance de obra con valores y firmas del fiscalizador."


def _pdf(ruta, textos):
    doc = fitz.open()
    for t in textos:
        doc.new_page().insert_textbox(fitz.Rect(60, 60, 550, 780), t, fontsize=11)
    doc.save(ruta)
    doc.close()


@pytest.fixture
def lote(tmp_path, monkeypatch):
    from extraccion import metadatos
    monkeypatch.setattr(metadatos, "rutaTiposAprendidos", lambda: tmp_path / "aprendidos.json")
    c = cargarConfig()
    c["salida"]["carpeta"] = str(tmp_path / "salida")
    _pdf(tmp_path / "a.pdf", (OFICIO, ANEXO, MEMO, ANEXO))
    _pdf(tmp_path / "b.pdf", (ACTA, ANEXO))
    r = procesarLote([tmp_path / "a.pdf", tmp_path / "b.pdf"], c, nombre_lote="unir",
                     log=logging.getLogger("tu"))
    return LoteRevision(r["carpeta"], ruta_bd=tmp_path / "correcciones.sqlite")


def _paginas(lote, d):
    with fitz.open(lote.rutaDocumento(d)) as pdf:
        return pdf.page_count


def test_une_otro_pdf_lejano_y_se_puede_separar(lote):
    docs = lote.documentos
    assert len(docs) == 3
    primero, ultimo = docs[0], docs[-1]
    assert primero["pdf_buscable"] != ultimo["pdf_buscable"]
    n_primero, n_ultimo = _paginas(lote, primero), _paginas(lote, ultimo)

    lote.unirCon(primero["id"], ultimo["id"])
    assert len(lote.documentos) == 2
    assert _paginas(lote, primero) == n_primero + n_ultimo
    assert len(primero["anexos"]) == 1 and "+" in primero["paginas"]
    with fitz.open(lote.rutaDocumento(primero)) as pdf:
        assert pdf[n_primero].search_for("045-2022")   # el acta va al final
    # al volver a abrir el lote, lo unido sigue ahí
    assert LoteRevision(lote.carpeta, ruta_bd=lote.ruta_bd).documentos[0].get("anexos")

    nuevos = lote.separarAnexos(primero["id"])
    assert len(lote.documentos) == 3 and "anexos" not in primero
    assert _paginas(lote, primero) == n_primero
    assert _paginas(lote, nuevos[0]) == n_ultimo and nuevos[0]["estado"] == "pendiente"
    with pytest.raises(ErrorRevision):
        lote.separarAnexos(primero["id"])


def test_une_del_mismo_pdf_aunque_no_este_seguido(lote):
    a, b = lote.documentos[0], lote.documentos[1]
    lote.unirCon(b["id"], a["id"])          # el de abajo con el de arriba
    assert len(lote.documentos) == 2 and "anexos" not in b
    assert b["paginas_lista"][-len(a["paginas_lista"]):] == a["paginas_lista"]
    with pytest.raises(ErrorRevision):
        lote.unirCon(b["id"], b["id"])


def test_quitar_documento_unido_guarda_todas_sus_paginas(lote):
    primero, ultimo = lote.documentos[0], lote.documentos[-1]
    lote.unirCon(primero["id"], ultimo["id"])
    total = len(primero["paginas_lista"]) + len(ultimo["paginas_lista"])
    lote.quitarDocumento(primero["id"])
    quitadas = [q for q in lote.quitadas if q["estado"] == "quitada"]
    assert len(quitadas) == total
    assert {q["pdf_buscable"] for q in quitadas} == {primero["pdf_buscable"], ultimo["pdf_buscable"]}
