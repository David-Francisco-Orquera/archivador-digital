"""Pruebas de la Fase 5: la ventana procesa un lote en un hilo aparte.

Se ejecutan sin mostrar la ventana (plataforma Qt 'offscreen').
"""
from __future__ import annotations

import os
import time

import pymupdf as fitz
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
QtWidgets = pytest.importorskip("PySide6.QtWidgets")

from PySide6.QtCore import Qt  # noqa: E402

TEXTO = ("MEMORANDO Nro. IMI-OC-2021-00732-M\nIbarra, 14 de abril de 2021\nPARA: Director\n"
         "ASUNTO: Designación\nTexto del memorando con contenido suficiente.")


@pytest.fixture(scope="module")
def app():
    return QtWidgets.QApplication.instance() or QtWidgets.QApplication([])


@pytest.fixture
def ventana(app, tmp_path, monkeypatch):
    from config import cargador
    from gui import ventana as modulo

    original = cargador.cargarConfig

    def config_temporal(*a, **k):
        c = original(*a, **k)
        c["salida"]["carpeta"] = str(tmp_path / "salida")
        return c

    monkeypatch.setattr(modulo, "cargarConfig", config_temporal)
    from salida import revision
    monkeypatch.setattr(revision, "rutaBaseCorrecciones", lambda: tmp_path / "correcciones.sqlite")
    v = modulo.VentanaPrincipal()
    yield v
    v.close()


def _pdf(ruta, textos):
    doc = fitz.open()
    for t in textos:
        doc.new_page().insert_textbox(fitz.Rect(60, 60, 550, 780), t, fontsize=11)
    doc.save(ruta)
    doc.close()
    return ruta


def _esperar(app, condicion, segundos=60):
    fin = time.time() + segundos
    while time.time() < fin:
        app.processEvents()
        if condicion():
            return True
        time.sleep(0.02)
    return False


def test_cola_agrega_carpetas_sin_repetir(ventana, tmp_path):
    _pdf(tmp_path / "a.pdf", [TEXTO])
    _pdf(tmp_path / "b.pdf", [TEXTO])
    ventana._agregar([str(tmp_path)])
    ventana._agregar([str(tmp_path / "a.pdf")])  # repetido: no se agrega
    assert ventana.cola.rowCount() == 2
    assert {ventana.cola.item(r, 2).text() for r in range(2)} == {"pendiente"}


def test_procesa_lote_en_hilo_y_muestra_resultados(app, ventana, tmp_path):
    entrada = tmp_path / "entrada"
    entrada.mkdir()
    _pdf(entrada / "memo.pdf", [TEXTO])
    (entrada / "roto.pdf").write_bytes(b"no es pdf")
    ventana._agregar([str(entrada)])
    ventana.nombre_lote.setText("lote_gui")
    ventana._iniciar()
    assert ventana.b_procesar.isEnabled() is False  # no se puede lanzar dos veces
    assert _esperar(app, lambda: ventana.b_procesar.isEnabled()), "el lote no termino"
    estados = {ventana.cola.item(r, 0).text(): ventana.cola.item(r, 2).text()
               for r in range(ventana.cola.rowCount())}
    assert estados == {"memo.pdf": "terminado", "roto.pdf": "error"}
    assert ventana.ultimo_lote.name == "lote_gui"
    assert (ventana.ultimo_lote / "indice.xlsx").exists()
    rev = ventana.revision
    assert rev.tabla.rowCount() == 1
    assert rev.tabla.item(0, 1).text() == "IMI-OC-2021-00732-M"
    assert "1 documento(s)" in ventana.lbl_resumen.text()
    assert ventana.barra_global.value() == 1000
    doc_id = rev.tabla.item(0, 0).data(Qt.UserRole)
    assert rev.lote.rutaDocumento(rev.lote.doc(doc_id)).exists()

    # Fase 6: corregir desde la pantalla de revision
    rev.e_numero.setText("IMI-OC-2021-00999-M")
    rev._guardar()
    d = rev.lote.doc(doc_id)
    assert d["estado"] == "revisado" and d["archivo"] == "2021-04-14_Memorando_IMI-OC-2021-00999-M.pdf"
    assert rev.tabla.item(0, 4).text() == "revisado"
    assert rev.miniaturas.count() == 1


def test_cancelar_detiene_el_lote(app, ventana, tmp_path):
    for i in range(3):
        _pdf(tmp_path / f"doc{i}.pdf", [TEXTO] * 3)
    ventana._agregar([str(tmp_path)])
    ventana._iniciar()
    ventana._cancelar()
    assert _esperar(app, lambda: ventana.b_procesar.isEnabled())
    assert "CANCELADO" in ventana.lbl_resumen.text()


def test_revisar_mientras_analiza_y_continuar_al_dia_siguiente(app, ventana, tmp_path, monkeypatch):
    """Los documentos del 1.er PDF se revisan mientras el resto se analiza; al reabrir el
    programa se vuelve al documento donde se quedó (pedido de David 2026-12-08)."""
    import salida.lote as lote_mod
    otros = [TEXTO.replace("00732", f"0080{i}") for i in range(3)]
    for i, t in enumerate(otros):
        _pdf(tmp_path / f"doc{i}.pdf", [t])
    original = lote_mod._procesarUnPdf
    seguir = {"ok": False}

    def lento(pdf, *a, **k):
        if pdf.name != "doc0.pdf":        # el 2.º PDF espera a que la persona revise el 1.º
            fin = time.time() + 30
            while not seguir["ok"] and time.time() < fin:
                time.sleep(0.02)
        return original(pdf, *a, **k)

    monkeypatch.setattr(lote_mod, "_procesarUnPdf", lento)
    ventana._agregar([str(tmp_path)])
    ventana._iniciar()
    rev = ventana.revision
    assert _esperar(app, lambda: ventana.b_ver.isEnabled()), "no se habilitó Revisar documentos"
    assert ventana.b_procesar.isEnabled() is False          # el lote sigue
    ventana._verRevision()
    assert rev.tabla.rowCount() == 1 and rev.lote.enCurso
    assert "Todavía se está analizando" in rev.lbl_avance.text()
    rev.e_numero.setText("IMI-OC-2021-01111-M")
    rev._guardar()
    escribiendo = rev.lote.documentos[0]["id"]
    rev.e_fecha.setText("2021-01-0")                          # está a medio escribir algo
    seguir["ok"] = True
    assert _esperar(app, lambda: ventana.b_procesar.isEnabled()), "el lote no termino"
    assert rev.tabla.rowCount() == 3 and not rev.lote.enCurso
    assert rev.e_fecha.text() == "2021-01-0"                  # no se le borró lo que escribía
    assert rev.lote.doc(escribiendo)["numero"] == "IMI-OC-2021-01111-M"
    import json
    datos = json.loads((ventana.ultimo_lote / "lote.json").read_text(encoding="utf-8"))
    assert [d["estado"] for d in datos["documentos"]].count("revisado") == 1

    # se queda en el 2.º documento y "cierra el programa"
    segundo = rev.tabla.item(1, 0).data(Qt.UserRole)
    rev.tabla.selectRow(1)
    from gui import ventana as modulo
    nueva = modulo.VentanaPrincipal()
    try:
        assert nueva.revision.carpetaLote() == ventana.ultimo_lote
        assert nueva.revision._doc_id == segundo
        assert "a medio revisar" in nueva.statusBar().currentMessage()
        assert nueva.revision.continuarDondeMeQuede()
        assert nueva.revision._doc_id == segundo
        nueva.revision._irSiguiente()
        assert nueva.revision._doc_id == rev.tabla.item(2, 0).data(Qt.UserRole)
    finally:
        nueva.close()
