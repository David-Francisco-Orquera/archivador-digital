"""Convenio elegido en Inicio: lo de OTRO convenio se reconoce y lo generado no es expediente
(pedido de David 2026-12-30)."""
from __future__ import annotations

from pathlib import Path

import pymupdf as fitz

from gui.herramientas_comun import rutaAjena
from salida.carpeta_convenio import inventariar
from salida.generados import archivoGenerado, carpetaGenerada, esGenerado
from salida.lote import listarPdfs


def _pdf(ruta, textos):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for t in textos:
        d.new_page().insert_text((72, 72), t)
    d.save(str(ruta))
    d.close()


def test_ruta_de_otro_convenio():
    c = r"C:\CONVENIOS\33-PSM-2020_AMBUQUI"
    assert not rutaAjena(c + r"\09_INFORME_CIERRE\informe.docx", c, "33-PSM-2020")
    assert rutaAjena(r"C:\CONVENIOS\179-GPI-PS-2020_SALINAS\ENTREGA_179-GPI-PS-2020", c, "33-PSM-2020")
    assert not rutaAjena(r"C:\CONVENIOS\033-PSM-2020_AMBUQUI_viejo", c, "33-PSM-2020")   # mismo número
    assert not rutaAjena(r"D:\ESCANEOS\lote 3", c, "33-PSM-2020")          # sin número: no se afirma
    assert not rutaAjena("179-GPI-PS-2020", c, "33-PSM-2020")              # no es una ruta


def test_que_es_generado():
    for n in ("ENTREGA_33-PSM-2020", "33-PSM-2020_QUIPUX", "33-PSM-2020_PAQUETE_CIERRE",
              "_REPETIDOS_cuarentena", "_REEMPLAZADOS_ENTREGA_33", "_lecturas"):
        assert carpetaGenerada(n), n
    for n in ("01_HABILITANTES", "DOCUMENTOS ESCANEADOS", "05_FINANCIERO"):
        assert not carpetaGenerada(n), n
    for n in ("33-PSM-2020_INFORME_TECNICO_ECONOMICO_v08.pdf", "33-PSM-2020_INDICE_DOCUMENTOS_RESPALDO.docx",
              "00_INDICE_33-PSM-2020.pdf", "33-PSM-2020_00_REGISTRO-MAESTRO_borrador.xlsx",
              "33-PSM-2020_INVENTARIO_CARPETA.xlsx", "ENTREGA_33-PSM-2020_INFORME.xlsx"):
        assert archivoGenerado(n), n
    for n in ("2021-03-04_Informe_Nro_1_administrador.pdf", "Oficio 105-2021.pdf", "Acta_de_revision.pdf"):
        assert not archivoGenerado(n), n
    assert esGenerado(Path("c") / "09_INFORME_CIERRE" / "cualquiera.pdf")


def test_lo_generado_no_se_lee_como_expediente(tmp_path):
    c = tmp_path / "33-PSM-2020_AMBUQUI"
    _pdf(c / "01_HABILITANTES" / "oficio.pdf", ["OFICIO Nro. 105-2021"])
    _pdf(c / "01_HABILITANTES" / "memorando.pdf", ["MEMORANDO Nro. IMI-OC-2021-00254-M"])
    # copias que armó el programa
    _pdf(c / "ENTREGA_33-PSM-2020" / "01 - Oficio 105-2021.pdf", ["OFICIO Nro. 105-2021"])
    _pdf(c / "ENTREGA_33-PSM-2020" / "00_INDICE_33-PSM-2020.pdf", ["INDICE DE LA CARPETA DE ENTREGA"])
    _pdf(c / "33-PSM-2020_QUIPUX" / "parte 1.pdf", ["OFICIO Nro. 105-2021"])
    _pdf(c / "09_INFORME_CIERRE" / "33-PSM-2020_INFORME_TECNICO_ECONOMICO_v08.pdf", ["INFORME TECNICO"])
    nombres = sorted(p.name for p in listarPdfs([c]))
    assert nombres == ["memorando.pdf", "oficio.pdf"]
    # elegida a propósito, la carpeta de entrega sí se lista (menos su índice)
    assert [p.name for p in listarPdfs([c / "ENTREGA_33-PSM-2020"])] == ["01 - Oficio 105-2021.pdf"]
    inv = inventariar(c, {})
    assert not any("ENTREGA_" in x.quitar or "QUIPUX" in x.quitar for x in inv.repetidos)
    assert all("ENTREGA_" not in p and "QUIPUX" not in p for p in inv.pdfs)
    assert any("INFORME_TECNICO" in n for n, _, _ in inv.otros)   # el informe solo se lista


def test_carpeta_repetida(tmp_path):
    c = tmp_path / "33-PSM-2020_AMBUQUI"
    _pdf(c / "01_HABILITANTES" / "oficio.pdf", ["OFICIO Nro. 105-2021"])
    _pdf(c / "01_HABILITANTES" / "memorando.pdf", ["MEMORANDO Nro. IMI-OC-2021-00254-M"])
    import shutil
    shutil.copytree(c / "01_HABILITANTES", c / "DOCUMENTACION (2)")
    inv = inventariar(c, {})
    assert [x[0] for x in inv.carpetas_repetidas] == ["DOCUMENTACION (2)"]
    assert inv.carpetas_repetidas[0][1] == "01_HABILITANTES"
