"""Barra de avance por archivo y "Saltar este archivo" (pantallas 8 y 9)."""
from __future__ import annotations

import os
import threading

import pytest

from pruebas.test_paquete_cierre import CERTIFICACION, CONVENIO, OFICIO, _pdf


@pytest.fixture
def lector_lento(monkeypatch):
    """Simula el OCR: avisa pagina por pagina y deja de leer el archivo grande si piden saltarlo."""
    import salida.paquete_cierre as pc
    from ocr.procesador import CanceladoPorUsuario
    real = pc._leerPdf
    vistos = []

    def leer(pdf, config, cache, avance, cancelado, etiqueta, progreso=None):
        vistos.append(pdf.name)
        if "grande" in pdf.name:
            for h in range(100):
                if progreso:
                    progreso(h, 100)
                if cancelado and cancelado():
                    raise CanceladoPorUsuario()
            raise AssertionError("no se salto")
        return real(pdf, config, cache, avance, cancelado, etiqueta, progreso)
    monkeypatch.setattr(pc, "_leerPdf", leer)
    return vistos


def test_saltar_en_el_paquete(tmp_path, lector_lento):
    from salida.seguimiento_cierre import agregarExpediente, cargar
    c = tmp_path / "33-PSM-2020"
    _pdf(c / "a convenio.pdf", CONVENIO)
    _pdf(c / "b grande.pdf", [OFICIO] * 3)
    _pdf(c / "c cert.pdf", [CERTIFICACION])
    saltar = threading.Event()
    avances = []

    def progreso(archivo, archivos, nombre, listas, paginas):
        avances.append((archivo, archivos, nombre, listas, paginas))
        if nombre == "b grande.pdf" and listas == 5:
            saltar.set()                       # el usuario pulsa "Saltar este archivo"
    r = agregarExpediente([c], "Otro", {}, carpeta=tmp_path / "t", progreso=progreso, saltar=saltar)
    assert [p.name for p in r["omitidos"]] == ["b grande.pdf"]
    assert r["pdfs"] == ["a convenio.pdf", "c cert.pdf"] and r["resumen"]["Archivos omitidos"] == 1
    assert lector_lento == ["a convenio.pdf", "b grande.pdf", "c cert.pdf"]     # siguio con el siguiente
    assert ("c cert.pdf" in {x[2] for x in avances}) and all(x[1] == 3 for x in avances)
    assert not saltar.is_set()
    # lo saltado no queda en la memoria: la proxima vez se vuelve a ofrecer
    assert [p["nombre"] for p in cargar(tmp_path / "t")["expedientes"][0]["pdfs"]] == ["a convenio.pdf", "c cert.pdf"]


def test_saltar_en_el_inventario(tmp_path, lector_lento):
    import openpyxl

    from salida.carpeta_convenio import escribirInventario, inventariar
    c = tmp_path / "33-PSM-2020_AMBUQUI"
    _pdf(c / "01_HABILITANTES" / "conv.pdf", CONVENIO)
    _pdf(c / "DOCUMENTOS ESCANEADOS" / "folder grande.pdf", [OFICIO])
    saltar = threading.Event()
    inv = inventariar(c, {}, progreso=lambda a, b, n, h, t: h == 3 and saltar.set(), saltar=saltar)
    assert inv.omitidos == [os.path.join("DOCUMENTOS ESCANEADOS", "folder grande.pdf")]
    wb = openpyxl.load_workbook(escribirInventario(inv))
    assert "OMITIDOS" in wb["Resumen"]["A2"].value
    assert any(x.value == "Omitido" for x in wb["Documentos"]["I"])


def test_detener_sigue_deteniendo(tmp_path, lector_lento):
    from ocr.procesador import CanceladoPorUsuario
    from salida.paquete_cierre import armarPaquete
    c = tmp_path / "conv"
    _pdf(c / "b grande.pdf", [OFICIO])
    with pytest.raises(CanceladoPorUsuario):
        armarPaquete([c], {}, cancelado=lambda: True, saltar=threading.Event())


def test_barras():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    from gui.barra_archivos import BarrasArchivos
    b = BarrasArchivos()
    b.empezar()
    b.avanzar(2, 5, "folder 2 33 psm 2020.pdf", 40, 210)
    assert b.b_total.maximum() == 5 and b.b_total.value() == 1
    assert b.b_archivo.value() == 40 and b.b_archivo.maximum() == 210 and b.b_saltar.isEnabled()
    b.b_saltar.click()
    assert b.saltar.is_set() and not b.b_saltar.isEnabled()
    b.terminar()
    assert not b.isVisible()


def test_archivo_vacio_o_danado_no_detiene_nada(tmp_path):
    """Un PDF vacio (0 bytes) o danado se anota como "no se pudo leer" y se sigue con los demas."""
    import openpyxl

    from salida.carpeta_convenio import escribirInventario, inventariar
    from salida.paquete_cierre import armarPaquete
    c = tmp_path / "33-PSM-2020_AMBUQUI"
    _pdf(c / "01_HABILITANTES" / "conv.pdf", CONVENIO)
    vacio = c / "DOCUMENTOS ESCANEADOS" / "revision_manual" / "SIN_FECHA_Convocatoria.pdf"
    vacio.parent.mkdir(parents=True)
    vacio.write_bytes(b"")
    (c / "danado.pdf").write_bytes(b"%PDF-1.4 esto no es un pdf")
    inv = inventariar(c, {})
    assert inv.pdfs == [os.path.join("01_HABILITANTES", "conv.pdf")] and not inv.omitidos
    assert inv.errores[os.path.relpath(vacio, c)] == "archivo vacío (0 bytes)"
    assert inv.errores["danado.pdf"].startswith("PDF dañado")
    wb = openpyxl.load_workbook(escribirInventario(inv))
    assert "NO SE PUDIERON LEER" in wb["Resumen"]["A2"].value
    assert sum(x.value == "No se pudo leer" for x in wb["Documentos"]["I"]) == 2
    r = armarPaquete([c], {}, destino=tmp_path / "p")
    assert r["pdfs"] == ["conv.pdf"] and len(r["errores"]) == 2 and r["resumen"]["Archivos omitidos"] == 2
    with pytest.raises(ValueError, match="vacío"):
        armarPaquete([vacio], {}, destino=tmp_path / "q")
