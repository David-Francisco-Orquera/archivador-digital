"""Pruebas de revisar y ordenar la carpeta de trabajo del convenio (salida/carpeta_convenio.py)."""
from __future__ import annotations

import os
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
    (c / "LINEA_DE_TIEMPO.docx").write_bytes(b"linea de tiempo")
    return c


COMPROBANTE_TXT = ("COMPROBANTE DE EGRESO Nro. CE-2020-1401\nIbarra, 11 de septiembre de 2020\nTransferencia SPI "
                   "al GAD Parroquial Rural de Ambuquí por USD 69.300,00 primer desembolso del convenio "
                   "33-PSM-2020, según la certificación presupuestaria, memorando de pago y orden de pago "
                   "aprobada por la Dirección Financiera del GAD Municipal de San Miguel de Ibarra.")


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
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox
    QApplication.instance() or QApplication([])
    import gui.carpetas_convenio as gc
    monkeypatch.setattr(gc, "guardar_json", lambda *a, **k: None)
    monkeypatch.setattr(gc, "leer_json", lambda *a, **k: {})
    c = _convenio(tmp_path / "CONVENIOS")
    _convenio(tmp_path / "CONVENIOS" / "PARROQUIA_X").rename(tmp_path / "CONVENIOS" / "PARROQUIA_X" / "29-PSM-2020_X")
    p = gc.PantallaCarpetas()

    def correr(trabajo):
        res = []
        trabajo.terminado.connect(res.append)
        trabajo.fallo.connect(res.append)
        trabajo.ejecutar()
        assert isinstance(res[0], dict), res
        p._alTerminar(res[0])

    correr(gc._Trabajo(str(tmp_path / "CONVENIOS")))
    assert p.t_conv.rowCount() == 2 and p.general.name == "RESUMEN_CONVENIOS.xlsx"
    p.t_conv.selectRow(0)
    assert p._actual().carpeta == c and p.t_prop.rowCount() >= 3
    # el boton de cruzar queda activo aunque el hilo aun no haya terminado de cerrarse
    p.hilo = type("H", (), {"isRunning": lambda self: True})()
    p._llenarConvenios(0)
    assert p.b_nuevos.isEnabled()
    p.hilo = None
    filas = {p.t_prop.item(i, 1).text(): i for i in range(p.t_prop.rowCount())}
    i_cont = filas[os.path.join("DOCUMENTACION", "convenio escaneado.pdf")]
    assert p.t_prop.item(i_cont, 0).checkState() == Qt.Unchecked      # «mismo contenido»: lo marca el usuario
    # marcar en grupo: desmarcar todo, marcar solo la cuarentena, y por filas seleccionadas
    marcadas = lambda: [i for i in range(p.t_prop.rowCount())  # noqa: E731
                        if p.t_prop.item(i, 0).checkState() == Qt.Checked]
    antes = marcadas()
    p.c_grupo.setCurrentText("Todo")
    p._marcarGrupo(False)
    assert marcadas() == [] and p.lbl_marcadas.text().startswith("0 de")
    p.c_grupo.setCurrentText("Cuarentena (todos los repetidos)")
    p._marcarGrupo(True)
    acc = p._actual().propuesta
    assert i_cont in marcadas() and all(acc[i].tipo == "Cuarentena" for i in marcadas())
    p.c_grupo.setCurrentText("Cuarentena: solo «mismo contenido»")
    p._marcarGrupo(False)
    assert i_cont not in marcadas()
    p.c_grupo.setCurrentText("Todo")
    p._marcarGrupo(False)
    p.t_prop.selectRow(antes[0])
    p.c_grupo.setCurrentText(gc.GRUPO_SELECCION)
    p._marcarGrupo(True)
    assert marcadas() == [antes[0]]
    p.c_grupo.setCurrentText("Todo")
    p._marcarGrupo(False)
    for i in antes:
        p.t_prop.item(i, 0).setCheckState(Qt.Checked)
    assert marcadas() == antes
    p._aplicar()
    assert "a cuarentena" in p.lbl.text() and p.b_borrar.isEnabled() and p.b_deshacer.isEnabled()
    assert (c / "01_HABILITANTES").glob("*Oficio*")
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: QMessageBox.Yes)
    p._borrar()
    assert "borrados para siempre" in p.lbl.text() and not (c / "_REPETIDOS_cuarentena").exists()
    p._deshacer()
    assert "Deshecho" in p.lbl.text() and not list((c / "01_HABILITANTES").glob("*Oficio*"))

    # cruzar documentos nuevos con el convenio elegido
    llega = tmp_path / "llega"
    _pdf(llega / "exp.pdf", [COMPROBANTE_TXT, CERTIFICACION])
    monkeypatch.setattr(QFileDialog, "getExistingDirectory", lambda *a, **k: str(llega))
    monkeypatch.setattr(QMessageBox, "exec", lambda self: 0)
    monkeypatch.setattr(QMessageBox, "clickedButton",
                        lambda self: next(b for b in self.buttons() if b.text() == "Una carpeta…"))
    p.t_conv.selectRow(0)
    trabajos = []
    monkeypatch.setattr(p, "_lanzar", trabajos.append)
    p._cruzarNuevos()
    correr(trabajos[0])
    assert "1 ya los tienes y 1 no los tienes" in p.lbl.text()
    assert not p.ocupado()


def test_propuesta_de_orden(tmp_path):
    import pymupdf as fitz
    from salida.carpeta_convenio import (COPIAR, CUARENTENA_ACCION, MOVER, SEPARAR, aplicarOrden,
                                         deshacerUltimoOrden, hayOrdenParaDeshacer, proponerOrden)
    c = _convenio(tmp_path)
    _pdf(c / "05_FINANCIERO" / "expediente email.pdf", [COMPROBANTE_TXT, CERTIFICACION])
    (c / "33-PSM-2020_00_REGISTRO-MAESTRO_v3.xlsx").write_bytes(b"maestro")
    (c / "foto obra.jpg").write_bytes(b"foto")
    (c / "INFORME_CIERRE_v2.docx").write_bytes(b"informe")
    (c / "notas varias.txt").write_bytes(b"notas")
    inv = inventariar(c, {})
    acc = proponerOrden(inv)
    por = {(a.tipo, a.origen): a for a in acc}
    # el oficio que estaba solo dentro del escaneado se separa a 01_HABILITANTES
    sep = [a for a in acc if a.tipo == SEPARAR and "folder 2" in a.origen]
    assert len(sep) == 1 and sep[0].destino.startswith("01_HABILITANTES") and "Oficio" in sep[0].destino
    assert sep[0].paginas == [2]
    # del expediente de Financiero: copia a 01 solo del comprobante (la certificacion ya estaba)
    fin = [a for a in acc if "expediente email" in a.origen]
    assert len(fin) == 1 and fin[0].tipo == SEPARAR and "Comprobante" in fin[0].destino
    # sueltos: maestro a 00_CONTROL, foto a 06_CAMPO, informe a 09; lo dudoso se deja
    assert por[(MOVER, "33-PSM-2020_00_REGISTRO-MAESTRO_v3.xlsx")].destino.startswith("00_CONTROL")
    assert por[(MOVER, "foto obra.jpg")].destino.startswith("06_CAMPO")
    assert por[(MOVER, "INFORME_CIERRE_v2.docx")].destino.startswith("09_INFORME_CIERRE")
    assert not any("notas varias" in a.origen for a in acc)
    # cuarentena: identico marcado, "mismo contenido" sin marcar
    cu = {a.origen: a.marcada for a in acc if a.tipo == CUARENTENA_ACCION}
    assert cu == {"certificacion - copia.pdf": True, os.path.join("DOCUMENTACION", "convenio escaneado.pdf"): False}

    r = aplicarOrden(inv, acc)
    assert not r["fallas"], r["fallas"]
    nuevo = c / sep[0].destino
    assert nuevo.is_file() and fitz.open(str(nuevo)).page_count == 1
    assert (c / "DOCUMENTOS ESCANEADOS" / "folder 2.pdf").is_file()            # el original no se toca
    assert (c / "06_CAMPO" / "foto obra.jpg").is_file() and not (c / "foto obra.jpg").exists()
    assert not (c / "certificacion - copia.pdf").exists()                     # a cuarentena
    assert (c / "DOCUMENTACION" / "convenio escaneado.pdf").exists()          # no estaba marcado
    assert hayOrdenParaDeshacer(c)
    n, f = deshacerUltimoOrden(c)
    assert n == len(r["hechas"]) and not f
    assert not nuevo.exists() and (c / "foto obra.jpg").exists() and not hayOrdenParaDeshacer(c)


def test_cruzar_lo_nuevo(tmp_path):
    from salida.carpeta_convenio import COPIAR, SEPARAR, YA_ESTA, aplicarOrden, proponerOrden
    c = _convenio(tmp_path)
    llega = tmp_path / "salida Archivador"
    shutil.copy(c / "01_HABILITANTES" / "certificacion.pdf", llega.mkdir() or llega / "2020-08-20_Cert.pdf")
    _pdf(llega / "expediente financiero.pdf", [COMPROBANTE_TXT, CERTIFICACION])
    inv = inventariar(c, {}, nuevos=[llega])
    acc = [a for a in proponerOrden(inv, financiero=True) if a.origen.startswith("[NUEVO]")]
    tipos = [(a.tipo, a.origen) for a in acc]
    assert (YA_ESTA, "[NUEVO] 2020-08-20_Cert.pdf") in tipos                  # identico: ya lo tienes
    ya = [a for a in acc if a.tipo == YA_ESTA and "expediente financiero" in a.origen]
    assert ya and "01_HABILITANTES" in ya[0].motivo                           # la certificacion ya estaba
    entero = [a for a in acc if a.tipo == COPIAR and a.destino.startswith("05_FINANCIERO")]
    assert len(entero) == 1
    nuevo = [a for a in acc if a.tipo == SEPARAR]
    assert len(nuevo) == 1 and "Comprobante" in nuevo[0].destino and nuevo[0].destino.startswith("01_")
    r = aplicarOrden(inv, acc)
    assert not r["fallas"] and (c / entero[0].destino).is_file() and (c / nuevo[0].destino).is_file()
    assert (llega / "expediente financiero.pdf").is_file()                     # lo que llego no se mueve


# ---------------------------------------------------------------- fase 4 (2026-12-07)
def test_word_excel_fotos_identicos_y_carpetas_vacias(tmp_path):
    from salida.carpeta_convenio import (CUARENTENA_ACCION, QUITAR_VACIA, aplicarOrden, deshacerUltimoOrden,
                                         proponerOrden)
    c = _convenio(tmp_path)
    (c / "06_CAMPO").mkdir()
    (c / "06_CAMPO" / "visita 1.jpg").write_bytes(b"foto de la visita")
    (c / "FOTOS VIEJAS").mkdir()
    (c / "FOTOS VIEJAS" / "IMG_001.jpg").write_bytes(b"foto de la visita")     # la misma foto
    (c / "VIEJA VACIA" / "sub").mkdir(parents=True)                          # carpetas vacías
    inv = inventariar(c, {})
    rep = {x.quitar: x for x in inv.repetidos}
    assert os.path.join("FOTOS VIEJAS", "IMG_001.jpg") in rep
    assert rep[os.path.join("FOTOS VIEJAS", "IMG_001.jpg")].conservar == os.path.join("06_CAMPO", "visita 1.jpg")
    assert os.path.join("VIEJA VACIA", "sub") in inv.vacias
    assert "00_CONTROL" not in inv.vacias                                      # las numeradas no se quitan
    acc = proponerOrden(inv)
    assert any(a.tipo == QUITAR_VACIA and a.origen == os.path.join("VIEJA VACIA", "sub") for a in acc)
    foto = [a for a in acc if a.tipo == CUARENTENA_ACCION and "IMG_001" in a.origen]
    assert foto and foto[0].marcada
    r = aplicarOrden(inv, acc)
    assert not r["fallas"], r["fallas"]
    assert not (c / "FOTOS VIEJAS").exists()            # quedó vacía al ir la foto a cuarentena
    assert not (c / "VIEJA VACIA" / "sub").exists()
    assert (c / "00_CONTROL").is_dir()
    deshacerUltimoOrden(c)
    assert (c / "VIEJA VACIA" / "sub").is_dir() and (c / "FOTOS VIEJAS").is_dir()


def test_aprende_donde_va_cada_cosa_y_lo_que_usted_decide(tmp_path):
    from salida.carpeta_convenio import MOVER, aplicarOrden, proponerOrden
    from salida.orden_aprendido import Aprendido
    apr = Aprendido(tmp_path / "aprendido.json")
    # convenios ya ordenados: las actas de visita están en 06_CAMPO
    apr.aprenderUbicaciones([f"06_CAMPO/acta de visita {i}.docx" for i in range(4)] + ["01_HABILITANTES/x.pdf"],
                            "1-PSM-2020")
    apr.aprenderUbicaciones([f"06_CAMPO/acta de visita {i}.docx" for i in range(4)], "1-PSM-2020")  # no infla
    assert apr.sugerirCarpeta("ACTA DE VISITA 7.docx")[:2] == ("06", 4)
    assert apr.sugerirCarpeta("acta de visita.pdf")[0] == ""                   # otro tipo de archivo
    c = _convenio(tmp_path)
    (c / "Acta de visita final.docx").write_bytes(b"acta")
    inv = inventariar(c, {})
    acc = proponerOrden(inv, aprendido=apr)
    m = [a for a in acc if a.tipo == MOVER and "Acta de visita" in a.origen]
    assert m and m[0].destino.startswith("06_CAMPO") and "aprendido" in m[0].motivo and m[0].marcada
    # usted la deja sin marcar -> la próxima vez viene sin marcar
    m[0].marcada = False
    for a in acc:
        if a is not m[0]:
            a.marcada = False
    aplicarOrden(inv, acc, aprendido=apr)
    apr2 = Aprendido(tmp_path / "aprendido.json")
    acc2 = proponerOrden(inventariar(c, {}), aprendido=apr2)
    m2 = [a for a in acc2 if a.tipo == MOVER and "Acta de visita" in a.origen]
    assert m2 and not m2[0].marcada and "antes lo dejó sin marcar" in m2[0].motivo


def test_pantalla_aplicar_en_todos(tmp_path, monkeypatch):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication, QMessageBox
    QApplication.instance() or QApplication([])
    import gui.carpetas_convenio as gc
    monkeypatch.setattr(gc, "guardar_json", lambda *a, **k: None)
    monkeypatch.setattr(gc, "leer_json", lambda *a, **k: {})
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: QMessageBox.Yes)
    a = _convenio(tmp_path / "CONVENIOS")
    b = _convenio(tmp_path / "CONVENIOS" / "otra").rename(tmp_path / "CONVENIOS" / "29-PSM-2020_X")
    p = gc.PantallaCarpetas()
    res = []
    t = gc._Trabajo(str(tmp_path / "CONVENIOS"))
    t.terminado.connect(res.append)
    t.ejecutar()
    p._alTerminar(res[0])
    assert p.b_todos.isEnabled()
    p._aplicarTodos()
    # la copia idéntica (marcada por defecto) se fue a cuarentena en LOS DOS convenios
    assert not (a / "certificacion - copia.pdf").exists()
    assert not (b / "certificacion - copia.pdf").exists()
    assert "2 convenio(s)" in p.lbl.text()
