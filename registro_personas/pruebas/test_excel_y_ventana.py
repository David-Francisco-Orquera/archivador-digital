"""Importar Excel y prueba rápida de las pantallas."""
import os

from openpyxl import Workbook

from rp import importar_excel


def _excel(ruta, filas, titulos):
    wb = Workbook()
    ws = wb.active
    ws.append(["LISTADO DE ASISTENTES"])  # renglón de título antes de las columnas
    ws.append(titulos)
    for f in filas:
        ws.append(f)
    wb.save(ruta)
    return ruta


def test_importar_excel(nueva_base, tmp_path):
    b = nueva_base("David")
    ruta = _excel(tmp_path / "datos.xlsx", [
        [1001532355, "MORETA", "cecilia", 991234567, "Miravalle la troncal", "Alpachaca", "F"],
        ["100063702", "Narváez", "Segundo", "0997171833", "Miravalle", "", "H"],   # cédula con 0 perdido? no: inválida
        ["", "Bolaños", "Rosa", "", "MIRAVALLE", "Guayaquil de Alpachaca", ""],
        [None, None, None, None, None, None, None],
    ], ["N° Cédula", "Apellidos", "Nombres", "Teléfono", "Barrio o comunidad", "Parroquia", "Género"])
    r = importar_excel.importar_excel(b, ruta)
    assert r["estado"] == "nuevo" and r["revisadas"] == 1 and r["pendientes"] == 2, r
    p = b.persona_por_cedula("1001532355")
    assert p["nombres"] == "Cecilia Moreta" and p["celular"] == "0991234567"
    assert p["barrio"] == "MIRAVALLE" and p["parroquia"] == "Guayaquil de Alpachaca" and p["sexo"] == "Mujer"
    # los incompletos quedan pendientes con sus datos para revisar
    pend = [b.fila(i) for i in b.filas_para_revisar()]
    assert {f["nombres"] for f in pend} == {"Segundo Narváez", "Rosa Bolaños"}
    assert all(f["origen_texto"] for f in pend)
    # el mismo Excel otra vez no se duplica
    assert importar_excel.importar_excel(b, ruta)["estado"] == "repetido"


def test_excel_columna_combinada_y_csv(nueva_base, tmp_path):
    b = nueva_base("Ana")
    ruta = _excel(tmp_path / "otro.xlsx", [[1001532355, "Cecilia Moreta", "0991234567 ceci@gmail.com", "Miravalle"]],
                  ["CÉDULA", "NOMBRES Y APELLIDOS", "CELULAR Y CORREO ELECTRÓNICO", "BARRIO O COMUNIDAD Y DIRECCIÓN"])
    importar_excel.importar_excel(b, ruta)
    p = b.persona_por_cedula("1001532355")
    assert p["celular"] == "0991234567" and p["correo"] == "ceci@gmail.com"
    csv = tmp_path / "lista.csv"
    csv.write_text("cedula;nombre;celular\n1000637023;Segundo Narvaez;0997171833\n", encoding="utf-8")
    r = importar_excel.importar_excel(b, csv)
    assert r["revisadas"] == 1
    assert len(b.personas()) == 2


def test_ventana_y_revision(nueva_base, pdf_prueba, monkeypatch):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from rp import procesar
    from rp.gui.comun import aplicar_tema
    from rp.gui.ventana import Ventana
    app = QApplication.instance() or QApplication([])
    aplicar_tema(app)
    b = nueva_base("David")
    procesar.procesar_pdf(b, pdf_prueba, red=None, tesseract="")
    v = Ventana(b)
    for i in range(6):
        v.menu.setCurrentRow(i)
        app.processEvents()
    v.menu.setCurrentRow(1)
    r = v.revisar
    assert len(r.ids) == 4
    r.cedula.setText("1001532355")
    r.nombres.setText("cecilia moreta")
    r.barrio.setCurrentText("Miravalle la troncal")
    r.guardar()
    assert len(r.ids) == 3
    f = b.fila(b.personas()[0]["filas"][0])
    assert f["nombres"] == "Cecilia Moreta" and f["barrio"] == "MIRAVALLE" and f["direccion"] == "la troncal"
    # la misma cédula en otra fila se completa sola con los datos de la base
    while r.fila_actual["numero"] != 1:
        r.mover(1)
    r.cedula.setText("1001532355")
    r._cedula_cambio("")
    assert r.nombres.text() == "Cecilia Moreta"
    v.menu.setCurrentRow(4)
    assert v.supervision.t_avance.rowCount() == 1
    v.close()


def test_excel_columna_revisar_y_barrios(nueva_base, tmp_path):
    b = nueva_base("David")
    ruta = _excel(tmp_path / "gemini.xlsx", [
        ["1001532355", "Cecilia Moreta", "0991234567", "BARRIO 15 DE DICIEMBRE", "SI"],   # marcada a mano
        ["1000637023", "Segundo Narvaez", "09936", "1 de Enero", "NO"],                  # celular incompleto
        ["100125119", "Marco Morocho", "0997051833", "Conraqui", ""],                     # 9 dígitos: no se inventa el 0
        ["1003313945", "Silvana Yepez", "0992196807", "Miravalle", "NO"],
    ], ["Cédula", "Nombres y apellidos", "Celular", "Barrio", "Revisar"])
    r = importar_excel.importar_excel(b, ruta)
    assert r["revisadas"] == 1 and r["pendientes"] == 3
    pend = {b.fila(i)["nombres"]: b.fila(i) for i in b.filas_para_revisar()}
    assert pend["Cecilia Moreta"]["barrio"] == "15 DE DICIEMBRE"
    assert pend["Segundo Narváez"]["barrio"] == "01 DE ENERO" if "Segundo Narváez" in pend else \
        pend["Segundo Narvaez"]["barrio"] == "01 DE ENERO"
    assert pend["Marco Morocho"]["cedula"] == "100125119" and pend["Marco Morocho"]["barrio"] == "CONRRAQUI"


def test_csv_pegado_en_una_columna(nueva_base, tmp_path):
    """Un CSV con ';' pegado en la columna A de un Excel también se reconoce."""
    b = nueva_base("David")
    wb = Workbook()
    ws = wb.active
    for t in ["cedula;nombres;celular;barrio;parroquia;archivo;pagina;fila;estado;observacion",
              "1001532355;CECILIA MORETA;0991234567;MIRAVALLE;ALPACHACA;parte9.pdf;2;5;OK;",
              "1001532356;ROSA BOLANOS;0991234567;MIRAVALLE;ALPACHACA;parte9.pdf;2;6;REVISAR;Cedula dudosa; sin correo"]:
        ws.append([t])
    ruta = tmp_path / "pegado.xlsx"
    wb.save(ruta)
    r = importar_excel.importar_excel(b, ruta)
    assert r["revisadas"] == 1 and r["pendientes"] == 1, r
    assert b.persona_por_cedula("1001532355")["nombres"] == "Cecilia Moreta"
    pend = [b.fila(i) for i in b.filas_para_revisar()]
    assert pend[0]["observacion"].startswith("parte9.pdf hoja 2 renglón 6 · Cedula dudosa; sin correo")


def test_tablas_por_parroquia_en_una_hoja(nueva_base, tmp_path):
    """Matriz con una tabla por parroquia (títulos repetidos) y columna REPRESENTANTE."""
    b = nueva_base("David")
    wb = Workbook()
    ws = wb.active
    tit = ["NRO.", "PARROQUIA", "CALLE", "REPRESENTANTE", "CEDULA", "NRO. CELULAR"]
    for f in [["PARROQUIA SAGRARIO"], tit, [1, "SAGRARIO", "CALLE A", "ANA PEREZ", 1001532355, 991234567],
              [None], ["PARROQUIA CARANQUI"], tit, [1, "CARANQUI", "CALLE B", "LUIS MORA", 100153235, None]]:
        ws.append(f)
    ruta = tmp_path / "matriz.xlsx"
    wb.save(ruta)
    r = importar_excel.importar_excel(b, ruta)
    assert r["revisadas"] == 1 and r["pendientes"] == 1, r
    p = b.persona_por_cedula("1001532355")
    assert p["nombres"] == "Ana Perez" and p["celular"] == "0991234567" and p["parroquia"] == "El Sagrario"
