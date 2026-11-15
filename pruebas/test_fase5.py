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
