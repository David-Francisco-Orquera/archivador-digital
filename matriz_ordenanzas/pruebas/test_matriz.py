"""Pruebas con informes FICTICIOS. Correr: python -m pytest matriz_ordenanzas/pruebas -q"""
import datetime as dt
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402


@pytest.fixture(autouse=True)
def _datos(tmp_path, monkeypatch):
    monkeypatch.setenv("MATRIZ_DE_ORDENANZAS_DATOS", str(tmp_path / "trabajo"))
    from piezas import rutas
    rutas.NOMBRE = "Matriz de ordenanzas"


def _revisar_ejemplo(r):
    from app import nucleo
    assert not r.avisos
    assert [f["articulo"].valor for f in r.filas] == ["Art. 12", "Art. 18", "Art. 20"]
    f0 = r.filas[0]
    assert f0["direccion"].valor == "Dirección de Prueba Ambiental"
    assert f0["desde"].valor == dt.date(2026, 1, 1) and f0["hasta"].valor == dt.date(2026, 6, 30)
    assert f0["desde"].estado == "ok"
    assert [f["estado"].valor for f in r.filas] == ["Cumplida", "Parcial", "Pendiente"]
    assert r.filas[1]["estado"].estado == "revisar"           # "En proceso" -> Parcial, a confirmar
    # Resultados (sección 4): son de toda la ordenanza. TODOS van en TODAS las filas, aunque la fuente
    # cite un artículo («Art. 12» es la fuente de verificación, no la fila).
    todos = "1) 1 campaña de separación realizada\n2) 420 personas capacitadas\n3) 5 visitas de control"
    assert all(f["resultado"].valor == todos and f["resultado"].estado == "ok" for f in r.filas)
    assert r.filas[2]["fuente"].valor.startswith("1) Informe técnico 045-2026 (Art. 12)\n2) Listas de asistencia")
    # La dificultad es general: en todas las filas
    assert all(f["dificultad"].valor == "Poco personal para control" for f in r.filas)
    assert f0["revisado"].valor.endswith("/ 08-07-2026")
    assert f0["elaborado"].valor.startswith("Ing. Ana Ficticia Prueba")
    assert f0["anexos"].valor == "Informe técnico 045-2026"
    assert f0["fecha_recepcion"].estado == "falta"
    assert all(f["ordenanza"].valor == f0["ordenanza"].valor for f in r.filas)
    assert set(nucleo.CLAVES) <= set(f0)


def test_word(tmp_path):
    from app import ejemplo, lector, nucleo
    r = nucleo.extraer(lector.armar(ejemplo.crear_docx(tmp_path / "a.docx")), "Técnico X")
    _revisar_ejemplo(r)
    assert r.filas[0]["memorando"].estado == "falta"
    assert r.filas[2]["tecnico"].valor == "Técnico X"


def test_pdf(tmp_path):
    from app import ejemplo, lector, nucleo
    r = nucleo.extraer(lector.armar(ejemplo.crear_pdf(tmp_path / "IMI-DGA-2026-0123-M informe.pdf")))
    _revisar_ejemplo(r)
    assert r.filas[0]["memorando"].valor == "" and r.filas[0]["memorando"].estado == "falta"   # se escribe a mano


def test_periodo_y_estado():
    from app import nucleo
    d, h, s = nucleo.periodo("Enero a octubre de 2026")
    assert (d, h, s) == (dt.date(2026, 1, 1), dt.date(2026, 10, 31), False)
    assert nucleo.periodo("enero–octubre de 2026")[:2] == (dt.date(2026, 1, 1), dt.date(2026, 10, 31))
    assert nucleo.periodo("01/01/2026 al 30/06/2026") == (dt.date(2026, 1, 1), dt.date(2026, 6, 30), True)
    assert nucleo.periodo("Primer semestre 2026")[:2] == (dt.date(2026, 1, 1), dt.date(2026, 6, 30))
    assert nucleo.periodo("sin fecha") == (None, None, False)
    assert nucleo.estado("No aplica a DSEI*") == ("No aplica", False)
    assert nucleo.estado("Cumplido") == ("Cumplida", True)
    assert nucleo.estado("No cumplida") == ("Pendiente", False)
    assert nucleo.estado("Parcial") == ("Parcial", True)
    assert nucleo.estado("algo raro") == ("", False)


def test_unir_tabla_cortada_entre_hojas():
    from app import lector
    a = lector.Elemento("t", filas=[["RESULTADO", "FUENTE"], ["Ninguna", "Informe"]])
    b = lector.Elemento("t", filas=[["identificada en el período.", ""], ["Otro", "Fuente 2"]], arriba_de_hoja=True)
    lector._unir_continuacion(a, b)
    assert a.filas == [["RESULTADO", "FUENTE"], ["Ninguna identificada en el período.", "Informe"],
                       ["Otro", "Fuente 2"]]


def test_resultados_de_tabla_en_varias_partes_salen_todos():
    """Informe con 5 resultados cuya tabla quedó en dos partes (otra hoja): salen los 5, no solo los 3 primeros."""
    from app import lector, nucleo
    a = [["RESULTADO", "FUENTE DE VERIFICACIÓN"], ["R1", "F1"], ["R2", "F2"], ["R3", "F3"]]
    b = [["RESULTADO", "FUENTE DE VERIFICACIÓN"], ["R4", ""], ["R5", "F5"]]
    mapa, filas = nucleo._tabla_con_encabezado([a, b], nucleo._REG_IND, 2)
    assert [f[mapa["resultado"]] for f in filas] == ["R1", "R2", "R3", "R4", "R5"]


def test_matriz_guardar_reemplazar_y_agrandar(tmp_path):
    import openpyxl
    from app import ejemplo, lector, matriz, nucleo
    r = nucleo.extraer(lector.armar(ejemplo.crear_docx(tmp_path / "a.docx")))
    m = matriz.crear(tmp_path / "m.xlsx")
    assert matriz.info(m).libres == 50
    escritas, copia = matriz.escribir(m, [r.filas])
    assert escritas == [10, 11, 12] and copia.exists()
    viejas = matriz.filas_del_informe(m, matriz.clave_resultado(r.filas[0]))
    assert viejas == [10, 11, 12]
    escritas, _ = matriz.escribir(m, [r.filas], reemplazar=viejas)
    assert escritas == [10, 11, 12] and matriz.info(m).usadas == 3
    escritas, _ = matriz.escribir(m, [r.filas] * 20)           # 60 filas: no caben en 47
    i = matriz.info(m)
    assert i.usadas == 63 and i.fin > 59
    ws = openpyxl.load_workbook(m)["MATRIZ"]
    assert f"$L${i.fin}" in ws["D6"].value
    assert str(ws.cell(i.fin + 2, 2).value).startswith("Fecha")
    assert ws.cell(10, 15).value == "Cumplida"
    assert ws.cell(10, 6).value == dt.datetime(2026, 1, 1)
    assert ws.cell(10, 3).fill.fgColor.rgb.endswith("F8CBAD")   # fecha de recepción: falta (rojo)


def test_diagnostico(monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0


def test_ventana_llena_y_guarda(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ejemplo, matriz, nucleo, ventana
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    m = matriz.crear(tmp_path / "m.xlsx")
    w.usar_matriz(m)
    w.ver_llenado.setChecked(False)
    w._cargados(nucleo.procesar(None, [str(ejemplo.crear_docx(tmp_path / "a.docx"))]))
    assert w.tabla.rowCount() == 3
    ci = nucleo.CLAVES.index("fecha_recepcion")
    w._cambiar(0, ci, "05/07/2026")
    assert all(f["fecha_recepcion"].valor == dt.date(2026, 7, 5) for f in w.resultados[0].filas)
    w.tabla.setCurrentCell(1, nucleo.CLAVES.index("estado"))
    w.mostrar_celda(1, nucleo.CLAVES.index("estado"))
    w.marcar_revisado()
    assert w.resultados[0].filas[1]["estado"].estado == "ok"
    monkeypatch.setattr(w, "pregunta", lambda texto, *a, **k: "Guardar igual" in texto)
    w.guardar()
    assert matriz.info(m).usadas == 3
    w.guardados.clear()
    w.close()
    app.processEvents()


def test_memorando_y_fecha_a_mano_y_pistas():
    from app import lector, nucleo
    inf = lector.Informe(ruta=Path("informe.pdf"))
    inf.secciones = {
        "general": [lector.Elemento("t", filas=[["DIRECCIÓN RESPONSABLE", "Dirección de Prueba"],
                                                ["DEPENDENCIAS CORRESPONSABLES",
                                                 "Según matriz del Memorando IMI-PCIS-2026-02223-M: otra"]])],
        "conclusiones": [lector.Elemento("p", "Ver oficio IMI-DGA-2026-0001-OF")],
        "anexos": [lector.Elemento("p", "Fecha: 24 de noviembre de 2026")]}
    r = nucleo.extraer(inf)
    m = r.filas[0]["memorando"]
    assert m.valor == "" and m.estado == "falta" and "a mano" in m.nota      # nunca se busca en el informe
    f = r.filas[0]["fecha_recepcion"]
    assert f.estado == "falta" and "24/11/2026" in f.nota
    assert "sección 3" in r.filas[0]["articulo"].nota


def test_lista_de_estado_en_la_tabla(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication, QComboBox
    from app import ejemplo, nucleo, ventana
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    w.ver_llenado.setChecked(False)
    w._cargados(nucleo.procesar(None, [str(ejemplo.crear_docx(tmp_path / "a.docx"))]))
    ci = nucleo.CLAVES.index("estado")
    delegado = w.tabla.itemDelegateForColumn(ci)
    assert isinstance(delegado, ventana.ListaEstado)
    combo = delegado.createEditor(w.tabla.viewport(), None, w.tabla.model().index(2, ci))
    assert isinstance(combo, QComboBox) and [combo.itemText(i) for i in range(combo.count())] == nucleo.ESTADOS
    combo.setCurrentText("No aplica")
    delegado.setModelData(combo, w.tabla.model(), w.tabla.model().index(2, ci))
    app.processEvents()
    assert w.resultados[0].filas[2]["estado"].valor == "No aplica"
    assert w.resultados[0].filas[2]["estado"].estado == "corregido"
    w.close()
    app.processEvents()


def test_vista_de_toda_la_matriz(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ejemplo, matriz, nucleo, ventana
    app = QApplication.instance() or QApplication([])
    m = matriz.crear(tmp_path / "m.xlsx")
    r = nucleo.extraer(lector_de(ejemplo.crear_docx(tmp_path / "a.docx")))
    matriz.escribir(m, [r.filas])                               # ya tenía 3 filas (10-12)
    assert matriz.filas_destino(m, 2) == [13, 14]
    w = ventana.Ventana()
    w.usar_matriz(m)
    w.ver_llenado.setChecked(False)
    w._cargados(nucleo.procesar(None, [str(ejemplo.crear_pdf(tmp_path / "b.pdf"))]))
    w.pestanas.setCurrentIndex(1)
    t = w.tabla_toda
    assert t.rowCount() == 6
    assert t.verticalHeaderItem(0).text() == "fila 10" and "nueva" in t.verticalHeaderItem(3).text()
    assert "3 filas que ya tenía" in w.lbl_toda.text() and "filas 13 a 15" in w.lbl_toda.text()
    assert "Obligaciones: 6" in w.lbl_toda.text()
    w.close()
    app.processEvents()


def lector_de(ruta):
    from app import lector
    return lector.armar(ruta)


def test_revisar_matriz_llenada_a_mano(tmp_path, monkeypatch):
    import openpyxl
    from app import matriz, revision
    m = matriz.crear(tmp_path / "m.xlsx")
    wb = openpyxl.load_workbook(m)
    ws = wb["MATRIZ"]
    comunes = ["IMI-DGA-2026-0100-M", dt.datetime(2026, 7, 10), "Dirección de Prueba", "Ing. Prueba",
               dt.datetime(2026, 1, 1), dt.datetime(2026, 6, 30), "Ordenanza ficticia", "", "", "Objeto de prueba"]
    filas = {
        10: comunes + ["Art. 1", "Hacer campañas", "Se hizo 1 campaña en mayo con 400 personas", "Cumplida", "Ninguna"],
        11: comunes[:2] + ["Dirección Prueba (otra forma)"] + comunes[3:] +
            ["Art. 2", "Controlar", "Visitas en curso a 5 locales", "En proceso", "Actas"],
        12: comunes[:5] + ["30/05/2026"] + comunes[6:] + ["Art. 1", "Otra", "", "Pendiente", ""],
        13: ["memo raro", "", "Dirección de Prueba", "Ing. Prueba", dt.datetime(2026, 6, 1), dt.datetime(2026, 1, 1),
             "Ordenanza ficticia", "", "", "Objeto", "Art. 9", "Algo", "Ok", "Cumplida", "Doc 1"],
    }
    for r, vals in filas.items():
        for i, v in enumerate(vals):
            ws.cell(r, i + 2).value = v
    wb.save(m)
    h = revision.revisar(matriz.leer_filas(m), hoy=dt.date(2026, 12, 1))
    assert h[10]["evidencia"][0] == "revisar"                     # cumplida sin evidencia
    assert h[11]["estado"][0] == "falta"                          # "En proceso" no es de la lista
    assert "otras filas del mismo informe" in h[11]["direccion"][1]
    assert h[12]["hasta"][0] == "revisar"                         # fecha escrita como texto
    assert "repetido" in h[12]["articulo"][1] and "repetido" in h[10]["articulo"][1]
    assert h[12]["dificultad"][0] == "revisar"                    # pendiente sin dificultad
    assert h[13]["fecha_recepcion"][0] == "falta"
    assert h[13]["hasta"][0] == "falta"                           # termina antes de empezar
    assert h[13]["memorando"][0] == "revisar"
    assert h[13]["acciones"][0] == "revisar"                      # "Ok" es muy corto
    copia = revision.guardar_copia(m, h, tmp_path / "rev.xlsx")
    ws2 = openpyxl.load_workbook(copia)["MATRIZ"]
    assert ws2.cell(10, 16).comment is not None and ws2.cell(10, 16).fill.fgColor.rgb.endswith("FFF2CC")
    assert openpyxl.load_workbook(m)["MATRIZ"].cell(10, 16).comment is None   # el original no se toca
    # en la pantalla
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    w.usar_matriz(m)
    w.revisar_matriz()
    assert w.pestanas.currentIndex() == 1 and w.tabla_toda.rowCount() == 4
    assert "⚠" in w.tabla_toda.verticalHeaderItem(0).text() and "rojas" in w.lbl_toda.text()
    w.close()
    app.processEvents()


def test_comparar_matriz_con_sus_informes(tmp_path):
    import openpyxl
    from app import ejemplo, lector, matriz, nucleo, revision
    r = nucleo.extraer(lector.armar(ejemplo.crear_docx(tmp_path / "a.docx")))
    m = matriz.crear(tmp_path / "m.xlsx")
    matriz.escribir(m, [r.filas])                     # filas 10-12, iguales al informe
    h, res = revision.comparar(matriz.leer_filas(m), [r])
    assert h == {} and "coincide" in res[0]
    wb = openpyxl.load_workbook(m)
    ws = wb["MATRIZ"]
    ws.cell(11, 15).value = "Cumplida"                # el informe dice "En proceso" (Parcial)
    ws.cell(12, 13).value = "Algo totalmente distinto escrito a mano"
    for c in range(2, 29):
        ws.cell(10, c).value = None                   # el Art. 12 se borró de la matriz
    wb.save(m)
    h, res = revision.comparar(matriz.leer_filas(m), [r])
    assert "En proceso" in h[11]["estado"][1]
    assert "Publicar el catastro" in h[12]["obligacion"][1]
    assert any("Art. 12" in x and "no está en la matriz" in x for x in res)
    otro = nucleo.extraer(lector.armar(ejemplo.crear_pdf(tmp_path / "b.pdf")))
    otro.filas[0]["ordenanza"].valor = "Ordenanza de tránsito ficticia"
    for f in otro.filas:
        f["ordenanza"] = otro.filas[0]["ordenanza"]
    _, res2 = revision.comparar(matriz.leer_filas(m), [otro])
    assert "no encontré sus filas" in res2[0]


def test_archivos_que_no_son_informes_van_como_anexos(tmp_path, monkeypatch):
    import docx
    from app import ejemplo, nucleo
    inf = ejemplo.crear_docx(tmp_path / "IMI-DGA-2026-0123-M informe residuos.docx")
    d = docx.Document()
    d.add_paragraph("REGISTRO DE ASISTENCIA - Campaña de residuos, mayo 2026")
    d.save(str(tmp_path / "asistencia residuos.docx"))
    (tmp_path / "foto campaña.jpg").write_bytes(b"no es una imagen de verdad")
    rs = nucleo.procesar(None, [str(inf), str(tmp_path / "asistencia residuos.docx"), str(tmp_path / "foto campaña.jpg")])
    avisos = nucleo.asignar_anexos(rs)
    assert len(avisos) == 2
    assert rs[1].anexo_de == inf.name and rs[2].anexo_de == inf.name
    anexos = rs[0].filas[2]["anexos"]
    assert "Adjunto: asistencia residuos.docx (REGISTRO DE ASISTENCIA" in anexos.valor
    assert "Adjunto: foto campaña.jpg" in anexos.valor and anexos.valor.startswith("Informe técnico 045-2026")
    assert anexos.estado == "revisar" and "no es un informe" in anexos.nota
    assert nucleo.asignar_anexos(rs) == []                       # no se repite
    # en la pantalla: la lista lo muestra como anexo
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    w.ver_llenado.setChecked(False)
    w._cargados(nucleo.procesar(None, [str(inf), str(tmp_path / "asistencia residuos.docx")]))
    assert "anexo de" in w.lista.item(1).text() and w.lista.currentRow() == 0
    w.close()
    app.processEvents()


def test_toda_la_matriz_dice_de_que_informe_viene_cada_fila(tmp_path, monkeypatch):
    from app import ejemplo, lector, matriz, nucleo
    r = nucleo.extraer(lector.armar(ejemplo.crear_docx(tmp_path / "a.docx")))
    m = matriz.crear(tmp_path / "m.xlsx")
    matriz.escribir(m, [r.filas])
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    w.usar_matriz(m)
    w.ver_llenado.setChecked(False)
    w._cargados(nucleo.procesar(None, [str(ejemplo.crear_pdf(tmp_path / "otro.pdf")),
                                       str(ejemplo.crear_docx(tmp_path / "a.docx"))]))
    w.revisar_matriz()
    assert w.origen[11] == (0, 1) or w.origen[11][0] in (0, 1)
    ci = nucleo.CLAVES.index("obligacion")
    w.tabla_toda.setCurrentCell(1, ci)
    w._nota_toda(1, ci)
    assert "fila 11 viene de" in w.lbl_nota_toda.text().lower()
    assert "Art. 18" in w.lbl_nota_toda.text()
    assert w.lista.currentRow() == w.origen[11][0]
    assert w.vista.extraSelections()                  # resaltado en el informe
    w.close()
    app.processEvents()


def test_repetidos_al_cargar(tmp_path, monkeypatch):
    import shutil
    from app import ejemplo, matriz, nucleo
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    app = QApplication.instance() or QApplication([])
    a = ejemplo.crear_docx(tmp_path / "a.docx")
    shutil.copy(a, tmp_path / "a (copia).docx")
    m = matriz.crear(tmp_path / "m.xlsx")
    w = ventana.Ventana()
    w.usar_matriz(m)
    w.ver_llenado.setChecked(False)
    # el mismo informe dos veces (copia del archivo y el PDF con los mismos datos)
    w._cargados(nucleo.procesar(None, [str(a), str(tmp_path / "a (copia).docx"),
                                       str(ejemplo.crear_pdf(tmp_path / "a.pdf"))]))
    assert "repetido" in w.lista.item(1).text() and "repetido" in w.lista.item(2).text()
    assert w.pendientes() == [0]
    monkeypatch.setattr(w, "pregunta", lambda texto, *a, **k: "Guardar igual" in texto)
    w.guardar()
    assert matriz.info(m).usadas == 3
    # otra vez el mismo informe, otro día: avisa al cargar que YA ESTÁ en la matriz
    w._cargados(nucleo.procesar(None, [str(ejemplo.crear_docx(tmp_path / "b.docx"))]))
    assert "YA ESTÁ en la matriz (filas 10 a 12)" in w.lista.item(3).text()
    preguntas = []
    monkeypatch.setattr(w, "pregunta", lambda texto, *a, **k: preguntas.append(texto) or "Guardar igual" in texto
                        or "reemplazar" in texto)
    w.guardar()
    assert any("ya está en la matriz" in p for p in preguntas)
    assert matriz.info(m).usadas == 3                        # reemplazó, no duplicó
    w.close()
    app.processEvents()


def test_general_y_de_cada_articulo():
    """Lo que cita un artículo va a su fila; 'Ninguno', 'no tiene competencia' y lo que no es de un solo
    artículo va en todas las filas del informe."""
    from app import nucleo
    filas = []
    for art, obl, acc in [("Arts. 25 y 29", "Control operativo mensual", "Informes operativos de la empresa"),
                          ("Arts. 37 y 39", "Verificar expedientes de pago", "Revisiones documentales de agosto, "
                                                                            "septiembre y octubre"),
                          ("Arts. 31, 34 y 38", "Aplicar la compensación", "Techo de USD 912.738,75")]:
        f = {k: nucleo.Celda() for k in nucleo.CLAVES}
        f["articulo"], f["obligacion"], f["acciones"] = nucleo.Celda(art), nucleo.Celda(obl), nucleo.Celda(acc)
        filas.append(f)
    assert nucleo.articulos_en("Arts. 31, 34 y 38; art. 60, literal b)") == {"31", "34", "38", "60"}
    assert nucleo.articulos_en("Art.-552. Para actividades") == {"552"}
    assert nucleo.destino({"resultado": "327 unidades", "fuente": "Art. 38 de la ordenanza"}, filas,
                          "resultado")[:2] == ([2], "articulo")
    assert nucleo.destino({"resultado": "Revisiones administrativas de agosto, septiembre y octubre reportadas",
                           "fuente": "Expedientes de pago"}, filas, "resultado")[:2] == ([1], "texto")
    assert nucleo.destino({"dificultad": "Ninguno", "causa": "Art. 38"}, filas, "dificultad")[:2] == \
        ([0, 1, 2], "general")
    assert nucleo.destino({"dificultad": "Escaso personal técnico"}, filas, "dificultad")[:2] == \
        ([0, 1, 2], "general")


def test_estados_que_no_son_las_cuatro_opciones():
    from app import nucleo
    assert nucleo.estado("Vigente") == ("Parcial", False)
    assert nucleo.estado("Vigente desactualizada") == ("Parcial", False)
    assert nucleo.estado("El GAD Ibarra no tiene competencia") == ("No aplica", False)
    assert nucleo.estado("Ordenanza derogada") == ("No aplica", False)
    assert nucleo.estado("Parcial/Pendiente mes de noviembre y diciembre.") == ("Parcial", False)


def test_tabla_que_sigue_en_otra_hoja_sin_la_primera_columna(tmp_path):
    """En PDF, si la tabla sigue en la hoja siguiente y su 1.a columna quedó sin bordes, el artículo sale
    suelto a la izquierda: se devuelve a su fila. Y el texto de guía del formato no se copia."""
    import pymupdf
    from app import lector, nucleo
    doc = pymupdf.open()
    p1 = doc.new_page(width=595, height=842)
    y = 60
    for t in ("INFORME DE CUMPLIMIENTO DE ORDENANZAS MUNICIPALES", "1. INFORMACIÓN GENERAL"):
        p1.insert_text((60, y), t, fontsize=10); y += 20
    for a, b in (("CAMPO", "INFORMACIÓN"), ("DIRECCIÓN RESPONSABLE", "GESTION DE PRUEBA"),
                 ("ORDENANZA (TÍTULO OFICIAL)", "Ordenanza ficticia")):
        for i, v in enumerate((a, b)):
            r = pymupdf.Rect(60 + i * 230, y, 60 + (i + 1) * 230, y + 30)
            p1.draw_rect(r, color=(0, 0, 0), width=0.7)
            p1.insert_textbox(r + (3, 3, -3, -3), v, fontsize=8)
        y += 30
    y += 15
    for t in ("2. OBJETO Y ALCANCE", "Describir brevemente las competencias de la Dirección.",
              "3. SEGUIMIENTO DE OBLIGACIONES"):
        p1.insert_text((60, y), t, fontsize=10); y += 20
    ancho = 95
    for fila in (("ARTÍCULO", "OBLIGACIÓN", "ACCIONES", "ESTADO", "EVIDENCIA"),
                 ("Art. 7", "Controlar", "Inspecciones", "Vigente", "Memorandos")):
        for i, v in enumerate(fila):
            r = pymupdf.Rect(60 + i * ancho, y, 60 + (i + 1) * ancho, y + 40)
            p1.draw_rect(r, color=(0, 0, 0), width=0.7)
            p1.insert_textbox(r + (3, 3, -3, -3), v, fontsize=8)
        y += 40
    p2 = doc.new_page(width=595, height=842)
    y = 80
    p2.insert_text((63, y + 12), "Art. 9. Ruido", fontsize=8)          # primera columna sin bordes
    for i, v in enumerate(("Medir el ruido", "Informes técnicos", "Vigente", "Memorandos"), start=1):
        r = pymupdf.Rect(60 + i * ancho, y, 60 + (i + 1) * ancho, y + 40)
        p2.draw_rect(r, color=(0, 0, 0), width=0.7)
        p2.insert_textbox(r + (3, 3, -3, -3), v, fontsize=8)
    y += 60
    for t in ("4. INDICADORES Y RESULTADOS", "6. CONCLUSIONES Y RECOMENDACIONES", "Sin novedad."):
        p2.insert_text((60, y), t, fontsize=10); y += 20
    ruta = tmp_path / "cortado.pdf"
    doc.save(str(ruta)); doc.close()
    r = nucleo.extraer(lector.armar(ruta))
    assert [f["articulo"].valor for f in r.filas] == ["Art. 7", "Art. 9. Ruido"]
    assert r.filas[1]["obligacion"].valor == "Medir el ruido"
    assert r.filas[0]["objeto"].estado == "falta" and r.filas[0]["objeto"].valor == ""
    assert r.filas[0]["estado"].valor == "Parcial" and "Vigente" in r.filas[0]["observaciones"].valor


def test_al_abrir_la_matriz_aparecen_sus_informes_y_lo_distinto_en_lila(tmp_path, monkeypatch):
    import time
    import openpyxl
    from app import ejemplo, lector, matriz, nucleo, revision
    carpeta = tmp_path / "trabajo de la compañera"
    carpeta.mkdir()
    inf = ejemplo.crear_docx(carpeta / "informe residuos.docx")
    r = nucleo.extraer(lector.armar(inf))
    m = matriz.crear(carpeta / "matriz.xlsx")
    matriz.escribir(m, [r.filas], archivos=[inf])
    assert matriz.informes_anotados(m)[0]["filas"] == [10, 11, 12]
    # Alguien corrige a mano el estado de la fila 11 en Excel
    wb = openpyxl.load_workbook(m)
    wb["MATRIZ"].cell(11, nucleo.CLAVES.index("estado") + 1).value = "Cumplida"
    for x in (10, 11):                                   # resultados divididos (como hacía una versión vieja)
        wb["MATRIZ"].cell(x, nucleo.CLAVES.index("resultado") + 1).value = "solo uno"
    assert wb["INFORMES_CARGADOS"].sheet_state == "hidden"
    wb.save(m)
    # El informe se movió de carpeta: se encuentra igual por su nombre
    (carpeta / "informes").mkdir()
    inf.rename(carpeta / "informes" / inf.name)
    encontrados, faltan, anotados = matriz.buscar_informes(m)
    assert anotados and not faltan and encontrados[0].name == inf.name

    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    app = QApplication.instance() or QApplication([])
    monkeypatch.setattr(ventana.Ventana, "CARGAR_AL_ABRIR", True)
    w = ventana.Ventana()
    w.ver_llenado.setChecked(False)
    w.usar_matriz(m)
    fin = time.time() + 30
    while (w.ocupado() or not w.resultados) and time.time() < fin:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    assert len(w.resultados) == 1 and 0 in w.guardados
    assert "en la matriz, filas 10 a 12" in w.lista.item(0).text()
    nivel, texto = w.revision[11]["estado"]
    assert nivel == "difiere" and "pusieron: «Cumplida»" in texto and "(= Parcial)" in texto
    assert revision.contar_difieren(w.revision) == 3          # estado + 2 resultados divididos
    assert "lila" in w.estado.text()
    assert w.pendientes() == []                  # no se vuelven a guardar
    # Pestaña 1: muestra lo que está en la matriz (no lo leído del informe), con lila lo distinto
    w.lista.setCurrentRow(0)
    w.actual = -1
    w.mostrar_informe(0)
    assert w._vista_matriz is not None and "está en su matriz" in w.lbl_modo.text()
    ce = nucleo.CLAVES.index("estado")
    assert w.tabla.item(1, ce).text() == "Cumplida" and w._celda(1, ce).estado == "difiere"
    # Editar una fila que ya está en la matriz (pestaña 1): se guarda directo en el Excel
    ca = nucleo.CLAVES.index("acciones")
    w._cambiar(0, ca, "Se hicieron 2 campañas en mayo")
    assert openpyxl.load_workbook(m)["MATRIZ"].cell(10, ca + 1).value == "Se hicieron 2 campañas en mayo"
    assert w._celda(0, ca).estado == "corregido"
    w._cambiar(0, nucleo.CLAVES.index("fecha_recepcion"), "05/12/2026")      # general: todas las filas
    ws_ = openpyxl.load_workbook(m)["MATRIZ"]
    assert all(ws_.cell(x, 3).value == dt.datetime(2026, 12, 5) for x in (10, 11, 12))
    w.pestanas.setCurrentIndex(1)
    w.pintar_toda()
    # Escribir un valor propio (memorando: se pone a mano y va en todas las filas del informe)
    filas_t = [k for k, x in enumerate(w.mapa_toda) if x[0] == 10]
    w.tabla_toda.setCurrentCell(filas_t[0], nucleo.CLAVES.index("memorando"))
    w.txt_propio.setText("IMI-GA-2026-02855-M")
    w.poner_propio()
    ws_ = openpyxl.load_workbook(m)["MATRIZ"]
    assert [ws_.cell(x, 2).value for x in (10, 11, 12)] == ["IMI-GA-2026-02855-M"] * 3
    # Toda la columna de una vez (p. ej. Resultados que una versión vieja dividió por artículo)
    cr = nucleo.CLAVES.index("resultado")
    filas_t = [k for k, x in enumerate(w.mapa_toda) if x[0] == 11]
    w.tabla_toda.setCurrentCell(filas_t[0], cr)
    monkeypatch.setattr(w, "pregunta", lambda *a, **k: True)
    w.usar_sugerencia_columna()
    ws_ = openpyxl.load_workbook(m)["MATRIZ"]
    assert all("420 personas capacitadas" in ws_.cell(x, cr + 1).value for x in (10, 11, 12))
    # Sugerencias una por una: ir a la de la fila 11 y usar lo del informe
    while w._actual_toda() != (11, "estado"):
        w.ir_sugerencia(1)
    assert w.btn_usar.isEnabled()
    w.usar_sugerencia()
    assert openpyxl.load_workbook(m)["MATRIZ"].cell(11, nucleo.CLAVES.index("estado") + 1).value == "Parcial"
    assert "estado" not in w.revision.get(11, {})
    # «Dejar como está»: no se cambia y no vuelve a aparecer al revisar otra vez
    marcadas = w._marcadas()
    if marcadas:
        w.ir_sugerencia(1)
        quieta = w._actual_toda()
        w.dejar_sugerencia()
        w.revisar_matriz(silencioso=True)
        assert quieta not in w._marcadas()
    w.close()
    app.processEvents()


def test_corregido_a_mano_dice_lo_que_decia_el_informe(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    import openpyxl
    from app import ejemplo, matriz, nucleo, ventana
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    m = matriz.crear(tmp_path / "m.xlsx")
    w.usar_matriz(m)
    w.ver_llenado.setChecked(False)
    w._cargados(nucleo.procesar(None, [str(ejemplo.crear_docx(tmp_path / "a.docx"))]))
    ci = nucleo.CLAVES.index("acciones")
    w._cambiar(0, ci, "Se hicieron 2 campañas")
    c = w.resultados[0].filas[0]["acciones"]
    assert c.estado == "corregido" and "El informe decía: «Se hizo 1 campaña en mayo.»" in c.nota
    monkeypatch.setattr(w, "pregunta", lambda texto, *a, **k: "Guardar igual" in texto)
    w.guardar()
    celda = openpyxl.load_workbook(m)["MATRIZ"].cell(10, ci + 1)
    assert celda.fill.fgColor.rgb.endswith(matriz.LILA) and "decía" in celda.comment.text
    w.guardados.clear()
    w.close()
    app.processEvents()
