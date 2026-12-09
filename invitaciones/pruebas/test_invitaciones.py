import os

import docx
import openpyxl
import pytest

from inv import nucleo as N

VIVAS = []
PLANTILLA = os.path.join(os.path.dirname(__file__), "..", "plantilla", "Plantilla invitacion.docx")
COMUNES = {"FECHA": "18 de noviembre de 2026", "DIA": "Domingo 22 de noviembre de 2026", "HORA": "10h00",
           "LUGAR": "Coliseo", "PERTENECE": "la Parroquia San Francisco", "FIRMA_NOMBRE": "Ing. X",
           "FIRMA_CARGO": "DIRECTORA"}


@pytest.fixture
def matriz(tmp_path):
    # mismo formato que la matriz real: título en A1, sin encabezados, columnas No|Parroquia|Calle|Representante
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["PARROQUIA SAN FRANCISCO"])
    ws.append([55, "SAN FRANCISCO ", "PASAJE SIN NOMBRE ", "GUILLERMO VINICIO PUGA LANDETA"])
    ws.append([56, "SAN FRANCISCO ", "RÍO PILATÓN ", "MONICA DEL PILAR CAICEDO "])
    ws.append([57, "SAN FRANCISCO ", "RÍO PLATA ", "MONICA DEL PILAR CAICEDO ALBUJA"])
    ws.append([58, "SAN FRANCISCO ", "RÍO  VERDE ", "MOINICA DEL PILAR CAICEDO ALBUJA "])
    ws.append([59, "SAN FRANCISCO ", "LOS JAZMINES", None])
    ws.append([60, "SAN FRANCISCO ", "CARRERA C1", "XIMENA MARLENE VALENCIA"])
    p = tmp_path / "m.xlsx"
    wb.save(p)
    return p


def test_lee_matriz_sin_encabezados(matriz):
    m = N.leer_matriz(matriz)
    assert m.titulo == "PARROQUIA SAN FRANCISCO"
    assert len(m.filas) == 6
    assert m.filas[0].calle == "PASAJE SIN NOMBRE"
    assert m.filas[0].representante == "GUILLERMO VINICIO PUGA LANDETA"


def test_lee_matriz_con_encabezados(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["REPRESENTANTE", "CALLE", "BARRIO"])
    ws.append(["ANA PEREZ", "CALLE A", "EL OLIVO"])
    wb.save(tmp_path / "e.xlsx")
    m = N.leer_matriz(tmp_path / "e.xlsx")
    assert m.filas[0].representante == "ANA PEREZ" and m.filas[0].calle == "CALLE A"
    assert m.filas[0].parroquia == "EL OLIVO"


def test_agrupa_mismo_representante_con_errores(matriz):
    invs = N.armar_invitaciones(N.leer_matriz(matriz), "Representante")
    assert len(invs) == 4
    monica = invs[1]
    assert monica.nombre == "Monica del Pilar Caicedo Albuja"
    assert monica.calles == ["RÍO PILATÓN", "RÍO PLATA", "RÍO VERDE"]
    assert monica.tratamiento == "Señora."
    assert "distinto" in monica.aviso
    assert invs[0].tratamiento == "Señor."
    assert invs[2].nombre == "" and "Sin representante" in invs[2].aviso
    sin_agrupar = N.armar_invitaciones(N.leer_matriz(matriz), "R", agrupar=False)
    assert len(sin_agrupar) == 6


def test_no_junta_personas_distintas():
    assert not N.mismo_representante("MONICA DEL PILAR CAICEDO", "MÓNICA PAMELA JARAMILLO TAMAYO")
    assert not N.mismo_representante("JUAN PEREZ", "JUAN PEREA LOPEZ")
    assert N.mismo_representante("Mónica  Caicedo", "MONICA CAICEDO")


def test_genera_word_lleno(matriz, tmp_path):
    invs = N.armar_invitaciones(N.leer_matriz(matriz), "Representante de los moradores")
    r = N.generar(invs, PLANTILLA, tmp_path / "out", COMUNES, "IMI-UPC-2026-", 133)
    assert len(r["archivos"]) == 4 and r["siguiente"] == 137
    assert r["archivos"][1].name == "134 - Monica del Pilar Caicedo Albuja.docx"
    texto = "\n".join(p.text for p in docx.Document(str(r["archivos"][1])).paragraphs)
    assert "{{" not in texto
    assert "Oficio Nro. IMI-UPC-2026-134" in texto
    assert "Ibarra, 18 de noviembre de 2026" in texto
    assert "Señora.\nMonica del Pilar Caicedo Albuja\nRepresentante de los moradores" in texto
    assert "de las siguientes calles, pertenecientes a la Parroquia San Francisco." in texto
    assert "RÍO PILATÓN, RÍO PLATA y RÍO VERDE." in texto
    assert "Domingo 22 de noviembre de 2026" in texto and "Lugar: Coliseo" in texto
    uno = "\n".join(p.text for p in docx.Document(str(r["archivos"][0])).paragraphs)
    assert "de la siguiente calle, perteneciente a la Parroquia" in uno
    # el nombre sigue en negrita como en el ejemplo
    p_nombre = [p for p in docx.Document(str(r["archivos"][1])).paragraphs if "Monica" in p.text][0]
    assert p_nombre.runs[0].bold
    # todas juntas: 4 invitaciones, cada una desde hoja nueva
    todas = docx.Document(str(r["todas"]))
    textos = "\n".join(p.text for p in todas.paragraphs)
    assert textos.count("INVITACIÓN\n") == 4
    assert len(todas.element.body.xpath(".//w:pageBreakBefore")) == 3
    ws = openpyxl.load_workbook(r["registro"]).active
    assert ws.max_row == 5 and ws["A3"].value == "IMI-UPC-2026-134"


def test_campo_partido_en_varios_runs(tmp_path):
    d = docx.Document()
    p = d.add_paragraph()
    for t in ["Hola {", "{NOM", "BRE}", "} y {{CALLES}} fin"]:
        p.add_run(t)
    d.save(tmp_path / "t.docx")
    assert N.campos_en_plantilla(tmp_path / "t.docx") == {"NOMBRE", "CALLES"}
    out = N.llenar(tmp_path / "t.docx", {"NOMBRE": "Ana", "CALLES": "A y B."})
    assert out.paragraphs[0].text == "Hola Ana y A y B. fin"


def test_fechas_y_nombres():
    import datetime as dt
    assert N.fecha_larga(dt.date(2026, 11, 22), True) == "Domingo 22 de noviembre de 2026"
    assert N.nombre_propio("MARTÍN DE LA TORRE") == "Martín de la Torre"
    assert N.unir_calles(["A"]) == "A."
    assert N.tratamiento_para("") == "Señor(a)."


def test_ventana_carga_matriz(matriz, tmp_path, monkeypatch):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.setenv("USERPROFILE", str(tmp_path))
    from PySide6.QtWidgets import QApplication
    from inv import ventana as V
    app = QApplication.instance() or QApplication([])
    w = V.Ventana()
    w.cargar_matriz(str(matriz), avisar=False)
    assert w.tabla.rowCount() == 4
    assert w.ed_pertenece.text() == "la Parroquia San Francisco"
    w.tabla.item(2, 2).setText("Pedro Sánchez")
    assert w.invitaciones[2].nombre == "Pedro Sánchez"
    w.ed_lugar.setText("Coliseo")
    monkeypatch.setattr(V.QMessageBox, "information", lambda *a, **k: None)
    monkeypatch.setattr(w, "abrir", lambda *a: None)
    w.ed_salida.setText(str(tmp_path / "salida"))
    w.generar()
    hechos = list((tmp_path / "salida").rglob("*.docx"))
    assert len(hechos) == 5  # 4 + todas juntas
    assert w.sp_numero.value() == 137
    w.close()
    VIVAS.append(w)  # que Qt las cierre al final, no el recolector de Python
    assert V.diagnostico(True) == 0


def _textos(ruta):
    return "\n".join(p.text for p in docx.Document(str(ruta)).paragraphs)


def test_codigo_igual_sin_y_a_mano(matriz, tmp_path):
    invs = N.armar_invitaciones(N.leer_matriz(matriz), "R")
    assert N.codigos(invs, "IMI-", 10, "seguida") == ["IMI-10", "IMI-11", "IMI-12", "IMI-13"]
    assert N.codigos(invs, "IMI-", 10, "igual") == ["IMI-10"] * 4
    assert N.codigos(invs, "IMI-", 10, "sin") == [""] * 4
    invs[1].oficio_manual = "OTRO-55"
    invs[2].oficio_manual = ""  # borrado a mano
    assert N.codigos(invs, "IMI-", 10, "seguida") == ["IMI-10", "OTRO-55", "", "IMI-13"]

    r = N.generar(invs, PLANTILLA, tmp_path / "a", COMUNES, "IMI-", 10, modo="seguida")
    assert "Oficio Nro. OTRO-55" in _textos(r["archivos"][1])
    assert "Oficio Nro" not in _textos(r["archivos"][2])
    assert "Oficio Nro. IMI-13" in _textos(r["archivos"][3])

    for i in invs:
        i.oficio_manual = None
    r = N.generar(invs, PLANTILLA, tmp_path / "b", COMUNES, "IMI-", 10, modo="igual")
    assert all("Oficio Nro. IMI-10" in _textos(a) for a in r["archivos"])
    assert len(set(r["archivos"])) == 4 and r["siguiente"] == 11
    r = N.generar(invs, PLANTILLA, tmp_path / "c", COMUNES, "IMI-", 10, modo="sin")
    assert all("Oficio Nro" not in _textos(a) and "{{" not in _textos(a) for a in r["archivos"])
    assert r["archivos"][0].name.startswith("01 - ") and r["siguiente"] == 10


def test_ventana_codigo_a_mano(matriz, tmp_path, monkeypatch):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.setenv("USERPROFILE", str(tmp_path))
    from PySide6.QtWidgets import QApplication
    from inv import ventana as V
    app = QApplication.instance() or QApplication([])
    w = V.Ventana()
    w.cargar_matriz(str(matriz), avisar=False)
    w.ed_prefijo.setText("IMI-UPC-2026-")
    w.sp_numero.setValue(133)
    assert w.tabla.item(1, 0).text() == "IMI-UPC-2026-134"
    w.tabla.item(1, 0).setText("IMI-UPC-2026-900")
    assert w.invitaciones[1].oficio_manual == "IMI-UPC-2026-900"
    w.cb_modo.setCurrentIndex(w.cb_modo.findData("igual"))
    assert [w.tabla.item(i, 0).text() for i in range(4)] == ["IMI-UPC-2026-133", "IMI-UPC-2026-900",
                                                             "IMI-UPC-2026-133", "IMI-UPC-2026-133"]
    w.cb_modo.setCurrentIndex(w.cb_modo.findData("sin"))
    assert w.tabla.item(0, 0).text() == "(sin código)"
    w.borrar_manuales()
    assert w.tabla.item(1, 0).text() == "(sin código)"
    w.close()
    VIVAS.append(w)  # que Qt las cierre al final, no el recolector de Python


# ---------------------------------------------------------------- v1.3: lista simple + cualquier oficio Word

@pytest.fixture
def lista(tmp_path):
    # como «LISTA DESTINATARIOS»: 2 títulos, encabezado N° | Nombre / Razón Social, fila TOTAL al final
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["LISTA DE DESTINATARIOS / INVITADOS"])
    ws.append(["Listado consolidado de destinatarios (2 columnas)"])
    ws.append(["N°", "Nombre / Razón Social"])
    for k, n in enumerate(["SR. JUAN PEREZ Y FLIA", "ING. ANA TORRES", "LCDO, PEDRO RUIZ",
                           "SRES. COOP. TAXIS UNIDOS", "Crnl. LUIS MORA", "ROSA LOPEZ DE SALAS Y FLIA."], 1):
        ws.append([k, n])
    ws.append(["TOTAL", "=COUNTA(B4:B9)"])
    p = tmp_path / "lista.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def oficio(tmp_path):
    d = docx.Document()
    d.add_paragraph("")
    p = d.add_paragraph()
    p.add_run("Señor/a:")
    p.add_run("\n")
    r = p.add_run("ING. ANA TORRES")
    r.bold = True
    p.add_run("\nPresente.-")
    d.add_paragraph("Reciba un cordial saludo de la Comisión Organizadora del Pase del Niño.")
    d.add_paragraph("Atentamente,")
    ruta = tmp_path / "oficio.docx"
    d.save(ruta)
    return ruta


def test_lista_simple_nombres_tal_cual(lista):
    m = N.leer_matriz(lista)
    assert len(m.filas) == 6  # sin la fila TOTAL
    invs = N.armar_invitaciones(m, "")
    assert [i.nombre for i in invs][:3] == ["SR. JUAN PEREZ Y FLIA", "ING. ANA TORRES", "LCDO, PEDRO RUIZ"]
    assert all(i.tratamiento == "" for i in invs)
    assert not any(i.aviso for i in invs)


def test_lista_sin_encabezados_dos_columnas(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    for k, n in enumerate(["SR. A B", "SRA. C D", "DR. E F"], 1):
        ws.append([k, n])
    wb.save(tmp_path / "l.xlsx")
    m = N.leer_matriz(tmp_path / "l.xlsx")
    assert [f.representante for f in m.filas] == ["SR. A B", "SRA. C D", "DR. E F"]


def test_oficio_comun_se_vuelve_plantilla(lista, oficio, tmp_path):
    m = N.leer_matriz(lista)
    encontrado = N.buscar_nombre_en_word(oficio, [f.representante for f in m.filas])
    assert encontrado == "ING. ANA TORRES"
    destino = tmp_path / "pl.docx"
    assert N.convertir_en_plantilla(oficio, encontrado, destino) == 1
    assert N.campos_en_plantilla(destino) == {"NOMBRE"}
    assert N.campos_en_plantilla(oficio) == set()  # el original no se toca
    invs = N.armar_invitaciones(m, "")
    r = N.generar(invs, destino, tmp_path / "out", {}, "", 1, True, None, "sin")
    assert len(r["archivos"]) == 6
    assert r["archivos"][0].name == "01 - SR. JUAN PEREZ Y FLIA.docx"
    d = docx.Document(str(r["archivos"][4]))
    assert d.paragraphs[1].text == "Señor/a:\nCrnl. LUIS MORA\nPresente.-"
    assert any(run.bold and run.text == "Crnl. LUIS MORA" for run in d.paragraphs[1].runs)
    assert "{{" not in _textos(r["todas"])
    assert r["siguiente"] == 1  # sin número de oficio no se gastan números


def test_ventana_oficio_sin_campos(lista, oficio, tmp_path, monkeypatch):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.setenv("USERPROFILE", str(tmp_path))
    from PySide6.QtWidgets import QApplication
    from inv import ventana as V
    app = QApplication.instance() or QApplication([])
    w = V.Ventana()
    w.cargar_matriz(str(lista), avisar=False)
    monkeypatch.setattr(V.QFileDialog, "getOpenFileName", lambda *a, **k: (str(oficio), ""))
    monkeypatch.setattr(V.QMessageBox, "question", lambda *a, **k: V.QMessageBox.Yes)
    monkeypatch.setattr(V.QMessageBox, "information", lambda *a, **k: None)
    monkeypatch.setattr(w, "abrir", lambda *a: None)
    w.elegir_plantilla()
    assert w.ed_plantilla.text().endswith("oficio (plantilla).docx")
    assert w.modo() == "sin"
    assert w.tabla.rowCount() == 6
    w.ed_lugar.setText("")  # este oficio no usa lugar/hora: no se piden
    numero = w.sp_numero.value()
    w.ed_salida.setText(str(tmp_path / "salida"))
    w.generar()
    assert len(list((tmp_path / "salida").rglob("*.docx"))) == 7
    assert w.sp_numero.value() == numero
    w.close()
    VIVAS.append(w)
