"""Pruebas de la Fase 6: revision y correccion manual (sin interfaz)."""
from __future__ import annotations

import logging

import openpyxl
import pymupdf as fitz
import pytest

from config.cargador import cargarConfig
from salida.lote import procesarLote
from salida.revision import ErrorRevision, LoteRevision, correccionesGuardadas, validarFecha

OFICIO = ("OFICIO Nro. IMI-OC-2021-00098-O\nIbarra, 20 de abril de 2021\nAsunto: Documentos\n"
          "Señor\nJuan García\nDe mi consideración:\nTexto del oficio con suficiente contenido.")
MEMO = ("MEMORANDO Nro. IMI-OC-2021-00732-M\nIbarra, 14 de abril de 2021\nPARA: Director\n"
        "ASUNTO: Designación\nTexto del memorando con contenido suficiente.")
ANEXO = "Anexo: planilla de avance de obra con valores y firmas del fiscalizador."
SIN = "ENDOSO DE AMPLIACIÓN DE VIGENCIA\nDocumento sin encabezado reconocible, solo texto suelto."


@pytest.fixture
def lote(tmp_path, monkeypatch):
    from extraccion import metadatos
    monkeypatch.setattr(metadatos, "rutaTiposAprendidos", lambda: tmp_path / "aprendidos.json")
    c = cargarConfig()
    c["salida"]["carpeta"] = str(tmp_path / "salida")
    doc = fitz.open()
    for t in (SIN, OFICIO, ANEXO, MEMO, ANEXO):
        doc.new_page().insert_textbox(fitz.Rect(60, 60, 550, 780), t, fontsize=11)
    doc.save(tmp_path / "grande.pdf")
    doc.close()
    r = procesarLote([tmp_path / "grande.pdf"], c, nombre_lote="rev", log=logging.getLogger("t6"))
    return LoteRevision(r["carpeta"], ruta_bd=tmp_path / "correcciones.sqlite")


def _archivos(lote, sub):
    return sorted(p.name for p in (lote.carpeta / sub).iterdir())


def test_estado_inicial(lote):
    assert [d["paginas"] for d in lote.documentos] == ["1", "2-3", "4-5"]
    # tipo propuesto por el titulo (confianza baja) -> revision
    assert _archivos(lote, "revision_manual") == ["SIN_FECHA_Endoso de ampliación de vigencia_SIN_NUMERO.pdf"]


def test_corregir_renombra_mueve_y_registra(lote):
    d = lote.documentos[0]
    lote.corregir(d["id"], "Informe", "INF-2021-001", "15/03/2021")
    assert d["estado"] == "revisado" and d["archivo"] == "2021-03-15_Informe_INF-2021-001.pdf"
    assert _archivos(lote, "revision_manual") == []
    assert "2021-03-15_Informe_INF-2021-001.pdf" in _archivos(lote, "documentos")
    filas = list(openpyxl.load_workbook(lote.carpeta / "indice.xlsx")["Indice"].iter_rows(values_only=True))
    fila = [f for f in filas if f[0] == d["archivo"]][0]
    assert fila[1:4] == ("Informe", "INF-2021-001", "2021-03-15") and fila[7] == "revisado"
    regs = correccionesGuardadas(lote.ruta_bd)
    assert {(r["campo"], r["valor_nuevo"]) for r in regs} == {
        ("tipo", "Informe"), ("numero", "INF-2021-001"), ("fecha", "2021-03-15")}
    assert "Documento sin encabezado" in regs[0]["texto_encabezado"]
    # al recargar el lote se conserva todo
    otra = LoteRevision(lote.carpeta, ruta_bd=lote.ruta_bd)
    assert otra.documentos[0]["estado"] == "revisado"


def test_fecha_invalida_no_se_acepta(lote):
    with pytest.raises(ErrorRevision):
        lote.corregir(lote.documentos[0]["id"], "Oficio", "X", "30/02/2021")
    assert validarFecha("") is None and validarFecha("2021-4-5") == "2021-04-05"


def test_dividir_y_unir(lote):
    oficio = lote.documentos[1]
    _, nuevo = lote.dividir(oficio["id"], 2)  # la pagina 3 (anexo) pasa a ser otro documento
    assert [d["paginas"] for d in lote.documentos] == ["1", "2", "3", "4-5"]
    assert nuevo["estado"] == "pendiente"
    assert fitz.open(lote.rutaDocumento(oficio)).page_count == 1
    lote.unirConSiguiente(oficio["id"])
    assert [d["paginas"] for d in lote.documentos] == ["1", "2-3", "4-5"]
    pdf = fitz.open(lote.rutaDocumento(oficio))
    assert pdf.page_count == 2 and pdf[0].search_for("IMI-OC-2021-00098-O")
    pdf.close()
    total = len(_archivos(lote, "documentos")) + len(_archivos(lote, "revision_manual"))
    assert total == 3  # no quedan PDF huerfanos
    acciones = [r["accion"] for r in correccionesGuardadas(lote.ruta_bd)]
    assert acciones == ["dividir", "unir"]


def test_mover_pagina_al_documento_siguiente(lote):
    oficio = lote.documentos[1]
    lote.moverPagina(oficio["id"], 2, "siguiente")
    assert [d["paginas_lista"] for d in lote.documentos] == [[0], [1], [2, 3, 4]]
    with pytest.raises(ErrorRevision):
        lote.moverPagina(oficio["id"], 1, "siguiente")  # una sola pagina: hay que unir


def test_no_se_puede_dividir_en_la_primera_pagina(lote):
    with pytest.raises(ErrorRevision):
        lote.dividir(lote.documentos[1]["id"], 1)


def test_corregir_tipo_lo_aprende_para_la_proxima(lote):
    from extraccion.metadatos import ExtractorMetadatos
    d = lote.documentos[0]
    lote.corregir(d["id"], "Endoso de ampliación de vigencia", "", "2021-03-15")
    assert lote.tipo_aprendido == "Endoso de ampliación de vigencia"
    otro = "ASEGURADORA\nENDOSO DE AMPLIACION DE LA VIGENCIA No 3\ntexto\n"
    assert ExtractorMetadatos().detectarTipo(otro)["valor"] == "Endoso de ampliación de vigencia"
