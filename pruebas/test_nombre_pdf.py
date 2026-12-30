"""Cambiar el nombre del PDF en «Revisar entrega con vista previa» (pedido de David 2026-12-30): cambia
en la carpeta de entrega, se conserva al actualizarla y el archivo original no se toca."""
from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl
import pytest

from pruebas.test_elegir_clase import CONV, CONTRATO, MEMO, _caso, _filas, _mem
from salida.entrega import claveArchivo, crearEntrega, limpiarNombrePdf, partesDelNombre

OFICIO = "Oficio Nro. 062-GAD-2023"


def _nombres(r):
    return sorted(p.name for p in r["carpeta"].glob("*.pdf") if not p.name.startswith("00_"))


@pytest.fixture
def ventana(tmp_path):
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from gui.entrega import COLOR
    from gui.vista_entrega import VistaEntrega
    abiertas = []

    def abrir(r, m, decididos=None):
        v = VistaEntrega(r["resultados"], COLOR, r["carpeta"], convenio=CONV, memoria=m,
                         decididos=decididos)
        v.filtro.setCurrentIndex(1)
        abiertas.append(v)
        return v
    yield abrir
    for v in abiertas:
        v.close()
        v.deleteLater()
    app.processEvents()


def _escribir(v, texto):
    v.e_nombre.setText(texto)
    v.e_nombre.textEdited.emit(texto)


def test_limpiar_y_partir():
    assert limpiarNombrePdf(' Acta: cierre / firmas? (copia).pdf ') == "Acta- cierre - firmas- (copia)"
    assert limpiarNombrePdf("03 - 12 feb 2023 - Oficio 62.pdf") == "Oficio 62"
    assert limpiarNombrePdf("Factura Nro. 5") == "Factura Nro. 5"
    assert limpiarNombrePdf(" .pdf") == "" and len(limpiarNombrePdf("a" * 400)) == 110
    assert partesDelNombre("02-1 - sin fecha - Acta - final") == ("02-1 - sin fecha - ", "Acta - final")


def test_cambia_se_conserva_y_vuelve(tmp_path, ventana):
    o, idx = _caso(tmp_path)
    E = tmp_path / "E"
    r = crearEntrega(idx, [o], E, memoria=_mem(tmp_path))
    antes = _nombres(r)
    originales = {p.name: p.read_bytes() for p in o.iterdir()}
    m = _mem(tmp_path)
    v = ventana(r, m)
    x = _filas(r)["1"]
    v.irADocumento(x)
    assert v.lbl_antes_nombre.text().endswith("12 feb 2023 - ") and v.e_nombre.text() == partesDelNombre(
        x.destino.stem)[1]
    assert not v.b_aplicar.isEnabled()
    _escribir(v, "Oficio del GAD: pedido (firmado)")
    v.b_nombre.click()
    assert v.b_aplicar.isEnabled() and "Oficio del GAD- pedido (firmado)" in v.lbl_decidido.text()

    for _ in range(2):          # al aplicar y en cada actualización posterior
        r = crearEntrega(idx, [o], E, memoria=_mem(tmp_path), actualizar=True)
        x = _filas(r)["1"]
        assert x.destino.exists()
        assert partesDelNombre(x.destino.stem)[1] == "Oficio del GAD- pedido (firmado)"
        assert "12 feb 2023" in x.destino.name and len(_nombres(r)) == len(antes)
        celdas = [str(c) for h in openpyxl.load_workbook(r["informe"]) for f in h.iter_rows(values_only=True)
                  for c in f if c]
        assert any(x.destino.name in c for c in celdas)
    assert {p.name: p.read_bytes() for p in o.iterdir()} == originales

    v = ventana(r, _mem(tmp_path))
    v.irADocumento(_filas(r)["1"])
    v.b_nombre_auto.click()
    assert v.e_nombre.text() == "" and not v.b_nombre_auto.isEnabled()
    m = _mem(tmp_path)
    assert not m.hayDecisiones(CONV)
    assert _nombres(crearEntrega(idx, [o], E, memoria=m, actualizar=True)) == antes


def test_lo_escrito_no_se_pierde_al_pasar_a_otro(tmp_path, ventana):
    o, idx = _caso(tmp_path)
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path))
    m = _mem(tmp_path)
    v = ventana(r, m)
    x, y = _filas(r)["1"], _filas(r)["3"]
    v.irADocumento(x)
    _escribir(v, "Uno")
    v.irADocumento(y)
    assert v._actual() is y and v.e_nombre.text() != "Uno"
    assert m.nombrePdf(CONV, OFICIO) == "Uno" and not m.nombrePdf(CONV, CONTRATO)
    _escribir(v, "Dos")
    v._aplicar()
    assert _mem(tmp_path).nombrePdf(CONV, CONTRATO) == "Dos" and v.aplicar
    # abrirlo, o escribir lo mismo que ya tenía, no cuenta como decisión
    v = ventana(crearEntrega(idx, [o], tmp_path / "E2"), _mem(tmp_path / "otra"))
    v.irADocumento(v.todos[0])
    _escribir(v, v.e_nombre.text())
    v._guardarNombre()
    assert not v._decididos and not v.b_aplicar.isEnabled()


def test_fila_sin_pdf_lo_usa_cuando_lo_hay(tmp_path, ventana):
    """La captura de David: el Acta Nro. 1 todavía no tiene PDF; elige el archivo y le pone nombre."""
    from salida.entrega import _huella
    o, idx = _caso(tmp_path)
    texto = idx
    suelto = o / "archivo_5.pdf"
    r = crearEntrega(texto, [o], tmp_path / "E", memoria=_mem(tmp_path))
    m = _mem(tmp_path)
    v = ventana(r, m)
    x = _filas(r)["3"]
    m.decidir(CONV, CONTRATO, "no", suelto, _huella(suelto, {}), [])
    m.guardar()
    r = crearEntrega(texto, [o], tmp_path / "E", memoria=_mem(tmp_path), actualizar=True)
    x = _filas(r)["3"]
    assert x.destino is None
    v = ventana(r, m)
    v.irADocumento(x)
    assert v.e_nombre.isEnabled() and "todavía no hay PDF" in v.e_nombre.placeholderText()
    assert v._guardar(x, "usar", suelto, "usar archivo_5", seguir=False)
    _escribir(v, "Acta 1")
    v._guardarNombre()
    assert v._decididos[id(x)] == "usar archivo_5 · nombre: «Acta 1»"
    r = crearEntrega(texto, [o], tmp_path / "E", memoria=_mem(tmp_path), actualizar=True)
    assert partesDelNombre(_filas(r)["3"].destino.stem)[1] == "Acta 1"


def test_fila_con_varios_pdf_y_nombres_iguales(tmp_path, ventana):
    from salida.entrega import _huella
    o, idx = _caso(tmp_path)
    m = _mem(tmp_path)
    for accion, n in (("usar", "archivo_5.pdf"), ("parte", "oficio_062.pdf")):
        m.decidir(CONV, CONTRATO, accion, o / n, _huella(o / n, {}), [])
    m.marcarClase(CONV, OFICIO, "cita")
    m.guardar()
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path))
    partes = [x for x in r["resultados"] if x.entrada.numero == "3" and x.destino]
    assert len(partes) == 2
    v = ventana(r, m)
    v.irADocumento(partes[1])
    _escribir(v, "Hoja de firmas")
    v._guardarNombre()
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path), actualizar=True)
    fin = {x.origen.name: partesDelNombre(x.destino.stem)[1] for x in r["resultados"] if x.destino}
    assert fin[partes[1].origen.name] == "Hoja de firmas" and fin[partes[0].origen.name] != "Hoja de firmas"
    # el mismo nombre para los dos: no se pisan
    m = _mem(tmp_path)
    for p in partes:
        m.ponerNombrePdf(CONV, CONTRATO, "Igual", claveArchivo(p.origen, p.hojas))
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=m, actualizar=True)
    d = {x.destino for x in r["resultados"] if x.entrada.numero == "3" and x.destino}
    assert len(d) == 2 and all(p.exists() and "Igual" in p.name for p in d)


def test_cita_no_cambia_el_nombre_del_que_la_cita(tmp_path, ventana):
    """La fila citada enlaza al PDF que la cita: ese PDF se renombra en su propia fila."""
    o, idx = _caso(tmp_path)
    m = _mem(tmp_path)
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=m)
    cita, oficio = _filas(r)["2"], _filas(r)["1"]
    assert cita.destino == oficio.destino
    v = ventana(r, m)
    v.irADocumento(cita)
    assert not v.e_nombre.isEnabled() and v.e_nombre.text() == ""
    v.irADocumento(oficio)
    _escribir(v, "El oficio")
    v._guardarNombre()
    assert m.nombrePdf(CONV, OFICIO) == "El oficio" and not m.nombrePdf(CONV, MEMO)
