"""Pruebas de revisar y ordenar la carpeta de trabajo del convenio (salida/carpeta_convenio.py)."""
from __future__ import annotations

import shutil

import openpyxl

from pruebas.test_paquete_cierre import CERTIFICACION, CONVENIO, OFICIO, PLANILLA, _pdf
from salida.carpeta_convenio import (CUARENTENA, borrarCuarentena, buscarConvenios, devolverCuarentena,
                                     escribirInventario, escribirResumenGeneral, esConvenio, estadoDoc,
                                     inventariar, moverRepetidos, numeroConvenio, sesionesCuarentena)


def _convenio(raiz):
    c = raiz / "33-PSM-2020_AMBUQUI"
    _pdf(c / "01_HABILITANTES" / "2020-08-24_Convenio_33-PSM-2020.pdf", CONVENIO)
    _pdf(c / "01_HABILITANTES" / "certificacion.pdf", [CERTIFICACION])
    shutil.copy(c / "01_HABILITANTES" / "certificacion.pdf", c / "certificacion - copia.pdf")   # identico
    _pdf(c / "05_FINANCIERO" / "planillas.pdf", PLANILLA[:2])
    # escaneado grande: trae el convenio y la certificacion otra vez, y un oficio que no estaba aparte
    _pdf(c / "DOCUMENTOS ESCANEADOS" / "folder 2.pdf", CONVENIO + [OFICIO] + [CERTIFICACION])
    # un archivo cuyo contenido ya esta en otra carpeta (otro PDF, mismo texto)
    _pdf(c / "DOCUMENTACION" / "convenio escaneado.pdf", [CONVENIO[0] + "\nRecibido 25/08/2020", CONVENIO[1]])
    (c / "00_CONTROL").mkdir()
    (c / "LINEA_DE_TIEMPO.docx").write_bytes(b"x")
    return c


def test_buscar_convenios(tmp_path):
    for n in ("33-PSM-2020_AMBUQUI", "31- PCIS-2020-1246-M_LITA", "00_GENERAL", "BuscadorIndice",
              "PARROQUIA_LA_CAROLINA/29-PSM-2020_LA_CAROLINA", "PARROQUIA_LA_CAROLINA/72-PSM-2020_LA_CAROLINA"):
        (tmp_path / "CONVENIOS" / n / "01_HABILITANTES").mkdir(parents=True)
    hallados = [c.name for c in buscarConvenios(tmp_path / "CONVENIOS")]
    assert hallados == ["31- PCIS-2020-1246-M_LITA", "33-PSM-2020_AMBUQUI", "29-PSM-2020_LA_CAROLINA",
                        "72-PSM-2020_LA_CAROLINA"]
    assert numeroConvenio("33-PSM-2020_AMBUQUI") == "33-PSM-2020"
    assert numeroConvenio("31- PCIS-2020-1246-M_LITA") == "31-PCIS-2020-1246-M"
    assert not esConvenio("00_GENERAL") and not esConvenio("PARROQUIA_SALINAS")
    assert buscarConvenios(tmp_path / "CONVENIOS" / "33-PSM-2020_AMBUQUI")[0].name == "33-PSM-2020_AMBUQUI"


def test_inventario(tmp_path):
    c = _convenio(tmp_path)
    inv = inventariar(c, {})
    assert inv.convenio == "33-PSM-2020"
    rep = {x.quitar: x for x in inv.repetidos}
    assert rep["certificacion - copia.pdf"].motivo == "archivo idéntico"
    assert rep["certificacion - copia.pdf"].conservar.startswith("01_HABILITANTES")
    assert "DOCUMENTACION/convenio escaneado.pdf".replace("/", __import__("os").sep) in rep
    assert not any("folder 2" in k for k in rep)           # el escaneado tiene un oficio que no esta aparte
    chk = {x["id"]: x["estado"] for x in inv.checklist}
    assert chk["A04"] == "Está" and chk["A06"] == "Está" and chk["A08"] == "Solo citado"
    # el convenio del escaneado es repetido del que esta en 01_HABILITANTES
    conv = [d for d in inv.docs if d.tipo == "Convenio"]
    assert conv[0].pdf.startswith("01_HABILITANTES") and estadoDoc(inv, conv[1])[0] == "Repetido"
    oficio = next(d for d in inv.docs if d.tipo == "Oficio")
    assert "se puede separar" in estadoDoc(inv, oficio)[1]

    ruta = escribirInventario(inv)
    assert ruta.parent.name == "00_CONTROL" and ruta.name == "33-PSM-2020_INVENTARIO_CARPETA.xlsx"
    wb = openpyxl.load_workbook(ruta)
    assert wb.sheetnames == ["Resumen", "Documentos", "Repetidos", "Otros archivos"]
    assert wb["Repetidos"].max_row == 3 and wb["Otros archivos"]["A2"].value == "LINEA_DE_TIEMPO.docx"
    texto = " ".join(str(x.value) for fila in wb["Resumen"].iter_rows() for x in fila if x.value)
    assert "01_HABILITANTES" in texto
    # el inventario no se lee a si mismo la proxima vez
    assert len(inventariar(c, {}).docs) == len(inv.docs)

    gen = escribirResumenGeneral([inv], tmp_path / "RESUMEN.xlsx")
    assert openpyxl.load_workbook(gen)["Convenios"]["A2"].value == "33-PSM-2020"


def test_cuarentena_devolver_y_borrar(tmp_path):
    c = _convenio(tmp_path)
    inv = inventariar(c, {})
    movidos, fallidos, _ = moverRepetidos(inv, inv.repetidos)
    assert len(movidos) == 2 and not fallidos
    assert not (c / "certificacion - copia.pdf").exists()
    assert sesionesCuarentena(c)[0][1] == 2
    assert len(inventariar(c, {}).repetidos) == 0          # la cuarentena no se revisa
    n, f = devolverCuarentena(c)
    assert n == 2 and not f and (c / "certificacion - copia.pdf").exists() and not sesionesCuarentena(c)
    moverRepetidos(inv, inv.repetidos)
    assert borrarCuarentena(c) == 2 and not (c / CUARENTENA).exists()
    assert not (c / "certificacion - copia.pdf").exists()


def test_pantalla(tmp_path, monkeypatch):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication, QMessageBox
    QApplication.instance() or QApplication([])
    import gui.carpetas_convenio as gc
    monkeypatch.setattr(gc, "guardar_json", lambda *a, **k: None)
    monkeypatch.setattr(gc, "leer_json", lambda *a, **k: {})
    c = _convenio(tmp_path / "CONVENIOS")
    _convenio(tmp_path / "CONVENIOS" / "PARROQUIA_X").rename(tmp_path / "CONVENIOS" / "PARROQUIA_X" / "29-PSM-2020_X")
    p = gc.PantallaCarpetas()
    t = gc._Trabajo(str(tmp_path / "CONVENIOS"))
    res = []
    t.terminado.connect(res.append)
    t.fallo.connect(res.append)
    t.ejecutar()
    assert isinstance(res[0], dict), res
    p._alTerminar(res[0])
    assert p.t_conv.rowCount() == 2 and p.general.name == "RESUMEN_CONVENIOS.xlsx"
    p.t_conv.selectRow(0)
    assert p._actual().carpeta == c and p.t_rep.rowCount() == 2
    assert p.t_rep.item(1, 0).checkState() == Qt.Unchecked     # «mismo contenido»: lo marca el usuario
    p._mover()
    assert "1 archivo(s) movidos" in p.lbl.text() and p.b_borrar.isEnabled()
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: QMessageBox.Yes)
    p._borrar()
    assert "borrados para siempre" in p.lbl.text() and not (c / "_REPETIDOS_cuarentena").exists()
    assert not p.ocupado()
