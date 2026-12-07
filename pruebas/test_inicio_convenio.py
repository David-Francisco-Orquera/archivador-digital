"""Inicio: convenio elegido una vez, tablero de pasos y menú en el orden del cierre."""
from __future__ import annotations

import os

import pytest

from salida.estado_convenio import estadoConvenio, numeroConvenio


def _convenio(tmp_path, *, completo=False):
    c = tmp_path / "CONVENIOS" / "179-GPI-PS-2020_SALINAS"
    (c / "00_CONTROL").mkdir(parents=True)
    (c / "09_INFORME_CIERRE").mkdir()
    (c / "01_HABILITANTES").mkdir()
    (c / "01_HABILITANTES" / "oficio.pdf").write_bytes(b"%PDF-1.4")
    if completo:
        (c / "00_CONTROL" / "179-GPI-PS-2020_INVENTARIO_CARPETA.xlsx").write_bytes(b"x")
        paq = c.parent / (c.name + "_PAQUETE_CIERRE")
        paq.mkdir()
        (paq / "PAQUETE_PARA_CLAUDE.md").write_text("x")
        (paq / "179-GPI-PS-2020_00_REGISTRO-MAESTRO_borrador.xlsx").write_bytes(b"x")
        (c / "09_INFORME_CIERRE" / "179-GPI-PS-2020_INFORME_TECNICO_ECONOMICO_v05.docx").write_bytes(b"x")
        (c / "09_INFORME_CIERRE" / "179-GPI-PS-2020_INDICE_DOCUMENTOS_RESPALDO.docx").write_bytes(b"x")
        (c / "ENTREGA_179-GPI-PS-2020").mkdir()
        (c / "179-GPI-PS-2020_QUIPUX").mkdir()
    return c


def test_numero_desde_la_carpeta():
    assert numeroConvenio(r"C:/CONVENIOS/SALINAS/179-GPI-PS-2020_SALINAS") == "179-GPI-PS-2020"
    assert numeroConvenio("/x/33-PSM-2020") == "33-PSM-2020"
    assert numeroConvenio("/x/otra") == ""


def test_estado_vacio_y_siguiente(tmp_path):
    e = estadoConvenio(_convenio(tmp_path))
    assert e.numero == "179-GPI-PS-2020"
    assert e.hechos == 0
    assert e.siguiente.clave == "ordenar"
    # el orden es el del trabajo
    assert [p.etapa for p in e.pasos] == sorted([p.etapa for p in e.pasos],
                                               key=["PREPARAR", "ANALIZAR", "ENTREGAR"].index)


def test_estado_completo(tmp_path):
    e = estadoConvenio(_convenio(tmp_path, completo=True))
    hechos = {p.clave for p in e.pasos if p.hecho}
    assert {"ordenar", "paquete", "maestro", "informe", "indice", "entrega", "quipux"} <= hechos
    assert e.siguiente is None
    maestro = next(p for p in e.pasos if p.clave == "maestro")
    assert "borrador" in maestro.detalle


@pytest.fixture
def ventana(tmp_path):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from gui.ventana import VentanaPrincipal
    w = VentanaPrincipal()
    yield w
    w.close()
    w.deleteLater()
    app.processEvents()


def test_menu_por_etapas_y_navegacion(ventana):
    from PySide6.QtCore import Qt
    w = ventana
    assert w.pantallaActual() == "inicio"
    titulos = [w.menu.item(i) for i in range(w.menu.count()) if w.menu.item(i).data(Qt.UserRole) is None]
    assert [t.text() for t in titulos][:3] == ["1. PREPARAR LA CARPETA", "2. ANALIZAR E INFORME", "3. ENTREGAR"]
    assert all(not (t.flags() & Qt.ItemIsSelectable) for t in titulos)
    for clave in ("carpetas", "paquete", "entrega", "quipux", "revision", "config"):
        w.irA(clave)
        assert w.pantallaActual() == clave
        assert w.menu.currentItem().data(Qt.UserRole) == clave


def test_elegir_convenio_llena_las_pantallas(ventana, tmp_path):
    w = ventana
    c = _convenio(tmp_path, completo=True)
    w.inicio.elegir(str(c), avisar=True)
    assert "179-GPI-PS-2020" in w.lbl_convenio.text()
    assert w.carpetas.e_carpeta.text() == str(c)
    assert w.paquete.lista.item(0).text() == str(c)
    assert w.paquete.e_convenio.text() == "179-GPI-PS-2020"
    assert w.paquete.e_excel.text().endswith("REGISTRO-MAESTRO_borrador.xlsx")
    assert w.entrega._carpetas() == [str(c)]
    assert w.entrega.e_indice.text().endswith("INDICE_DOCUMENTOS_RESPALDO.docx")
    assert w.entrega.e_nombre.text().startswith("ENTREGA_179-GPI-PS-2020")
    assert w.escaneado.e_lista.text().endswith("ENTREGA_179-GPI-PS-2020")
    assert w.quipux.e_nombre.text() == "179-GPI-PS-2020"
    assert w.repetidos.carpetas.carpetas() == [str(c)]

    # otro convenio: se reemplaza lo del anterior (nada queda mezclado)
    otro = tmp_path / "CONVENIOS" / "33-PSM-2020"
    otro.mkdir()
    w.inicio.elegir(str(otro), avisar=True)
    assert w.paquete.lista.count() == 1 and w.paquete.lista.item(0).text() == str(otro)
    assert w.paquete.e_excel.text() == ""
    assert w.entrega.e_indice.text() == ""
    assert w.escaneado.e_lista.text() == ""
    assert w.inicio.estado.siguiente.clave == "ordenar"
    w.inicio._irSiguiente()
    assert w.pantallaActual() == "carpetas"
