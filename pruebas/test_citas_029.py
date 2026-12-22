"""Caso David 2026-12-21 (convenio 029-GPI-PS-2023, «Revisar entrega con vista previa»):
documentos que solo se CITAN en la cláusula primera del convenio salían «Extraído» con hojas del
convenio, y el contrato 041-GPI-PS-2021 con fecha de 2020."""
from __future__ import annotations

from datetime import date

import pymupdf as fitz

from salida import extraer_documento as ed
from salida.entrega import CITA_INDIRECTA, EXTRAIDO, crearEntrega
from pruebas.test_entrega import _docx as _docx_base, _expediente


def _docx(ruta, filas):
    """Índice del convenio real de estas pruebas (029-GPI-PS-2023)."""
    return _docx_base(ruta, filas, convenio="029-GPI-PS-2023")

PIE = "Convenio N° 029-GPI-PS-2023 - (itb)"
GRANDE = "1755 GOBIERNO PROVINCIAL DE IMBABURA 19-GPI-PS-2023 OCR_ocr.pdf"

CONVENIO_1 = ["GAD PROVINCIAL DE IMBABURA", "PREFECTURA DE IMBABURA",
              "CONVENIO DE COGESTIÓN N° 029-GPI-PS-2023",
              "ENTRE EL GOBIERNO PROVINCIAL DE IMBABURA Y EL GAD PARROQUIAL DE SALINAS",
              "Comparecen a la celebración del presente convenio, por una parte el Gobierno",
              "Provincial de Imbabura, representado por su Prefecto, y por otra parte el",
              "Gobierno Autónomo Descentralizado Parroquial Rural de Salinas.",
              "CLÁUSULA PRIMERA.- ANTECEDENTES:",
              "a. Mediante Acta de asamblea parroquial la comunidad priorizó el proyecto",
              "de adoquinado de la vía de ingreso al barrio San Luis, segunda etapa.",
              "b. El GAD Parroquial de Salinas presentó los estudios del proyecto.",
              "c. Con oficio Nro. 2022-097-S-GAD-SALINAS, de 15 de junio de 2022, el GAD",
              "parroquial pidió sumar a esta segunda etapa la diferencia de la primera.",
              "d. Se suscribió el contrato 041-GPI-PS-2021 el 20 de junio de 2020 para la",
              "primera etapa del proyecto, cuyo saldo es de USD 3.254,69.",
              "1", PIE]
CONVENIO_3 = ["estudios del (nuevo) proyecto Presupuesto Participativo 2022: ADOQUINADO DE LA",
              "VÍA DE INGRESO AL BARRIO SAN LUIS, PARROQUIA SALINAS, CANTÓN IBARRA,",
              "SEGUNDA ETAPA y remita el informe de viabilidad para continuar con el trámite.",
              "Señala que este criterio ya fue emitido en memorando Nro. GPI-NA-DGF-2022-0170-M,",
              "de 22 de junio de 2022, dirigido al Subdirector de Participación Ciudadana.",
              "o. Mediante memorando Nro. GPI-NA-DGPL-2022-0545-M, de 01 de agosto de 2022,",
              "dirigido al Ing. Dilon Leyton Ruano, Director General de Vialidad e",
              "Infraestructura, el Econ. Juan Alberto Gudiño Cevallos, Director General de",
              "Planificación, en referencia al oficio N° 2022-097-S-GAD-SALINAS, de 15 de",
              "junio de 2022, arriba citado, (uso del saldo sobrante) y",
              "oficio Nro. GPI-NA-DGF-2022-0043-O, de 20 de julio de 2022, (criterio sobre uso",
              "de saldo sobrante), solicita autorizar a un técnico de la Unidad de Gestión",
              "que considere este valor de USD 4.996,88 del contrato 041-GPI-PS-2021.",
              "p. Mediante memorando Nro. GPI-NA-DGVI-SED-2022-0727-M, de 11 de agosto de",
              "2022, la Ing. Jéssica Paola Méndez Estévez informa que el proyecto es viable.",
              "3", PIE]
CONVENIO_4 = ["GAD PROVINCIAL DE IMBABURA", "PREFECTURA DE IMBABURA",
              "CLÁUSULA SEGUNDA.- OBJETO:",
              "El objeto del presente convenio es la cogestión para la ejecución del proyecto",
              "de adoquinado de la vía de ingreso al barrio San Luis, segunda etapa.",
              "CLÁUSULA TERCERA.- MONTO: USD 51.562,00",
              "4", PIE]
OFICIO_0017 = ["GAD PROVINCIAL DE IMBABURA", "Oficio Nro. GPI-NA-DGF-JP-2022-0017-O",
               "Ibarra, 10 de mayo de 2022", "Asunto: Saldo del contrato 041-GPI-PS-2021",
               "Señor Presidente del GAD Parroquial de Salinas",
               "En atención a su pedido, informo que el saldo del contrato 041-GPI-PS-2021,",
               "primera etapa del convenio 179-GPI-PS-2020, es de USD 3.254,69.",
               "Particular que comunico para los fines pertinentes.", "Atentamente,",
               "Documento firmado electrónicamente"]
MEMO_0806 = ["GAD PROVINCIAL DE IMBABURA", "Memorando Nro. GPI-NA-DGVI-SED-2022-0806-M",
             "Ibarra, 24 de agosto de 2022", "PARA: Sr. Director General de Planificación",
             "ASUNTO: Presupuesto referencial del proyecto",
             "Por medio del presente remito el presupuesto referencial por USD 45.104,53 y el",
             "saldo de USD 3.254,69 para la segunda etapa del proyecto de adoquinado.",
             "Atentamente,", "Documento firmado electrónicamente"]


def test_linea_de_cita_no_es_titulo():
    lineas = CONVENIO_3
    i = next(k for k, x in enumerate(lineas) if x.startswith("oficio Nro."))
    assert ed.esLineaDeCita(lineas, i)              # minúscula y «, de 20 de julio de 2022»
    assert ed.tipoPropio("\n".join(lineas))[0] != "oficio"
    assert not ed.esLineaDeCita(OFICIO_0017, 1)     # su propio título
    assert ed.pieDeOtro("\n".join(CONVENIO_3))[0] == "convenio"
    assert ed.pieDeOtro("\n".join(OFICIO_0017)) is None
    texto = "\n".join(CONVENIO_3)
    b = ed.preparar("Oficio Nro. GPI-NA-DGF-2022-0043-O", date(2022, 7, 20))
    ok, que = ed.verificar(b, [texto])
    assert ok is False and "029-GPI-PS-2023" in que
    b = ed.preparar("Contrato 041-GPI-PS-2021", None)
    assert ed.verificar(b, [texto])[0] is False
    b = ed.preparar("Oficio Nro. GPI-NA-DGF-JP-2022-0017-O", None)
    assert ed.verificar(b, ["\n".join(OFICIO_0017)])[0] is True
    doc, clausula = ed.dondeSeCita(["\n".join(CONVENIO_1), texto], 1, ["GPI-NA-DGF-2022-0043-O"])
    assert doc.startswith("Convenio N° 029-GPI-PS-2023") and clausula == "cláusula primera"


def test_acta_de_sesion_arriba_de_la_resolucion():
    """La hoja «ACTA NRO. 011-2023 / SESION EXTRAORDINARIA» + «RESOLUCIÓN NRO. GAD-MI-071-2023-SG»
    es la resolución: el acta 011 solo se cita (salía repetida en dos filas)."""
    hoja = "\n".join(["GOBIERNO AUTÓNOMO DESCENTRALIZADO", "ADMINISTRACIÓN 2019 - 2023",
                      "ACTA NRO. 011-2023", "SESION EXTRAORDINARIA – 21 DE ABRIL DEL 2023",
                      "RESOLUCIÓN NRO. GAD-MI-071-2023-SG",
                      "EL ILUSTRE CONCEJO MUNICIPAL DEL GOBIERNO AUTÓNOMO DESCENTRALIZADO",
                      "DEL CANTÓN SAN MIGUEL DE IBARRA", "CONSIDERANDO:",
                      "Que, el artículo 238 de la Constitución de la República establece que los"])
    assert ed.tipoPropio(hoja)[0] == "resolucion"
    assert ed.verificar(ed.preparar("Resolución Nro. GAD-MI-071-2023-SG", None), [hoja])[0] is True
    assert ed.verificar(ed.preparar("Acta Nro. 011", None), [hoja])[0] is False


def test_entrega_029_citas_y_propios(tmp_path):
    o = tmp_path / "o"
    _expediente(o / GRANDE, [CONVENIO_1, ["CLÁUSULA PRIMERA (continuación)",
                                          "Texto de antecedentes del convenio sin números.",
                                          "2", PIE],
                             CONVENIO_3, CONVENIO_4, OFICIO_0017, MEMO_0806])
    idx = tmp_path / "i.docx"
    _docx(idx, [["1", "Acta de asamblea parroquial (USD 45.104,53)", "", GRANDE, ""],
                ["2", "Oficio Nro. 2022-097-S-GAD-SALINAS (pidió sumar a esta segunda etapa la "
                      "diferencia de la primera)", "15/06/2022", GRANDE, ""],
                ["3", "Oficio Nro. GPI-NA-DGF-2022-0043-O", "20/07/2022",
                 "Cita indirecta: citada en el convenio", ""],
                ["4", "Oficio Nro. GPI-NA-DGF-JP-2022-0017-O (informó un saldo de USD 3.254,69 "
                      "del contrato 041-GPI-PS-2021)", "", GRANDE, ""],
                ["5", "Contrato 041-GPI-PS-2021 (USD 3.254,69)", "", GRANDE + ", pp. 3-4", ""],
                ["8", "Memorando GPI-NA-DGVI-SED-2022-0806-M (USD 45.104,53)", "", GRANDE, ""]])
    res = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E")["resultados"]}
    tabla = {n: (r.estado, r.observacion) for n, r in res.items()}

    r3 = res["3"]
    assert r3.estado == CITA_INDIRECTA, tabla["3"]
    assert "Convenio N° 029-GPI-PS-2023" in r3.observacion and "cláusula primera" in r3.observacion

    r5 = res["5"]
    assert r5.estado == CITA_INDIRECTA, tabla["5"]
    assert "2020" not in (r5.destino.name if r5.destino else ""), r5.destino
    # sin hojas del convenio sacadas como «Contrato 041»
    assert not any("Contrato 041" in p.name for p in (tmp_path / "E").glob("*.pdf"))
    # todos los lugares donde se cita (el convenio y el oficio 0017)
    assert "También citado en" in r5.observacion, r5.observacion

    assert res["2"].estado == CITA_INDIRECTA, tabla["2"]
    assert res["1"].estado == CITA_INDIRECTA and "cláusula primera" in res["1"].observacion, tabla["1"]

    for n, numero in (("4", "GPI-NA-DGF-JP-2022-0017-O"), ("8", "GPI-NA-DGVI-SED-2022-0806-M")):
        r = res[n]
        assert r.estado == EXTRAIDO, tabla[n]
        with fitz.open(r.destino) as d:
            primeras = "\n".join(d[0].get_text().splitlines()[:4])
        assert numero in primeras, (n, primeras)


def test_fecha_por_revisar_si_el_anio_no_es_el_del_numero(tmp_path):
    """El contrato 041-GPI-PS-2021 no puede llevar la fecha de 2020 que se leyó en el texto."""
    o = tmp_path / "o"
    contrato = ["GAD PROVINCIAL DE IMBABURA", "CONTRATO Nro. 041-GPI-PS-2021",
                "Ibarra, 20 de junio de 2020", "CLÁUSULA PRIMERA.- COMPARECIENTES",
                "Comparecen a la celebración del presente contrato el Gobierno Provincial y",
                "el contratista, quienes se obligan a ejecutar la obra.",
                "Para constancia firman las partes."]
    _expediente(o / "contrato 041.pdf", [contrato])
    idx = tmp_path / "i.docx"
    _docx(idx, [["5", "Contrato 041-GPI-PS-2021", "", "contrato 041.pdf", ""]])
    r = crearEntrega(idx, [o], tmp_path / "E")["resultados"][0]
    assert r.destino is not None and "2020" not in r.destino.name, r.destino
    assert "Fecha por revisar" in r.observacion and r.estado.endswith("revisar"), (r.estado, r.observacion)


MEMBRETE = ["GAD PROVINCIAL", "DE IMBABURA", "PREFECTURA", "DE IMBABURA"]


def test_segunda_prueba_de_david_filas_3_5_48(tmp_path):
    """David 2026-12-21 (2): fila 3 salía con el Documento técnico 004 (que solo cita el oficio en
    «ff. Mediante oficio…»), fila 5 con las hojas 18-19 del convenio («PRESUPUESTO, la suma del
    saldo sobrante del CONTRATO N° 041-GPI-PS-2021…») y fila 48 con el memorando 01403-M, que
    solo cita el 01116-M en sus antecedentes."""
    o = tmp_path / "o"
    tecnico = [MEMBRETE + [
        "ee. Mediante memorando Nro. GPI-NA-DGVI-SED-2023-0092-M, de 13 de febrero de 2023,",
        "dirigido al Ing. Jhinson Marcelo Briceño Escobar, Subdirector de Estudios y Diseños,",
        "se adjunta el estudio completo con la respectiva actualización de precios 2023.",
        "ff. Mediante oficio Nro. GPI-NA-DGF-2022-0043-O, de 20 de julio de 2022, dirigido al",
        "Abg. Pablo Jurado Moreno, Prefecto Provincial de Imbabura, el Director General de",
        "Planificación solicita autorización para que se revise la documentación habilitante."],
        MEMBRETE + ["2. OBJETIVOS DEL DOCUMENTO TÉCNICO", "Texto del documento técnico con datos.",
                    "3. PRESUPUESTO REFERENCIAL USD 99.062,67", "Elaborado por: Ing. Méndez"]]
    _expediente(o / "Documento técnico 004-SPC-GPI-2023.pdf", tecnico)
    convenio = [["CONVENIO DE COGESTIÓN N° 029-GPI-PS-2023", "ENTRE EL GOBIERNO PROVINCIAL",
                 "Y EL GAD PARROQUIAL DE SALINAS", "CLÁUSULA PRIMERA.- ANTECEDENTES:",
                 "a. Texto de los antecedentes del convenio con varias palabras."]]
    convenio += [MEMBRETE + [f"Texto de la hoja {k} del convenio con antecedentes y datos.",
                             "Más texto del convenio para que la hoja tenga contenido."]
                 for k in range(2, 18)]
    convenio += [MEMBRETE + [
        "PRESUPUESTO, la suma del saldo sobrante del CONTRATO N° 041-GPI-PS-2021 del proyecto:",
        "CONSTRUCCIÓN DEL ADOQUINADO DE LA VÍA DE INGRESO AL BARRIO SAN LUIS, PARROQUIA",
        "SALINAS, PRIMERA ETAPA, por el valor de USD. 3.254,69, CUP 112.193.",
        "n. Mediante memorando Nro. GPI-NA-DGVI-2022-736-M, de 02 de noviembre de 2022,",
        "dirigido al Econ. Juan Alberto Gudiño Cevallos, Director General de Planificación."]]
    _expediente(o / "01_CNV-029-GPI-PS-2023 Y HABILITANTES.pdf", convenio)
    memo = ["Gobierno Autónomo Descentralizado Municipal San Miguel de Ibarra", "ALCALDÍA IBARRA",
            "Memorando Nro. IMI-PS-2026-01403-M", "Ibarra, 14 de julio de 2026",
            "PARA: Ing. Christian Fernando Vivero Erazo", "Director de Obras Públicas",
            "ASUNTO: INFORME DE VIABILIDAD DEL ACTA DE CIERRE DEL CONVENIO",
            "NRO. 029-GPI-PS-2023", "1. ANTECEDENTES:",
            "1.1. Mediante Memorando Nro. IMI-OP-2026-01116-M, de fecha 17 de junio de 2026,",
            "suscrito por el Ing. Christian Fernando Vivero Erazo, se remitió el Acta de Cierre.",
            "Atentamente,", "Documento firmado electrónicamente"]
    _expediente(o / "Memorando IMI-PS-2026-01403-M.pdf", [memo])
    idx = tmp_path / "i.docx"
    _docx(idx, [["3", "Oficio Nro. GPI-NA-DGF-2022-0043-O", "20/07/2022",
                 "Cita indirecta: citada en el convenio", ""],
                ["15", "Documento técnico 004-SPC-GPI-2023", "21/03/2023",
                 "Documento técnico 004-SPC-GPI-2023.pdf", ""],
                ["5", "Contrato 041-GPI-PS-2021 (USD 3.254,69)", "",
                 "01_CNV-029-GPI-PS-2023 Y HABILITANTES.pdf, pp. 3-17", ""],
                ["49", "Memorando IMI-PS-2026-01403-M", "14/07/2026",
                 "Memorando IMI-PS-2026-01403-M.pdf", ""],
                ["48", "Memorando IMI-OP-2026-01116-M (remitió el acta a Procuraduría Síndica, que "
                       "con Memorando IMI-PS-2026-01403-M la consideró viable)", "17/06/2026", "Memorando IMI-OP-2026-01116-M.pdf", ""]])
    res = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E")["resultados"]}
    tabla = {n: (r.estado, r.observacion) for n, r in res.items()}
    for n in ("3", "5", "48"):
        assert res[n].estado == CITA_INDIRECTA, (n, tabla[n])
        assert "mismo documento de la fila" not in res[n].observacion, (n, tabla[n])
    assert "Documento técnico" in res["3"].observacion
    assert "01403" in res["48"].observacion
    assert res["49"].estado.startswith("Copiado"), tabla["49"]


def test_acta_011_que_es_la_resolucion_no_sale_dos_veces(tmp_path):
    """David 2026-12-21 (2): «Acta Nro. 011.pdf» es la misma Resolución GAD-MI-071-2023-SG de la
    fila 19 (el OCR lee «ACTA NRO. 011-2023 SESION EXTRAORDINARIA» en un solo renglón)."""
    o = tmp_path / "o"
    hoja = ["0000017", "GOBIERNO AUTONOMO DESCENTRALIZADO", "ADMINISTRACION 2019 - 2023",
            "ACTA NRO. 011-2023 SESION EXTRAORDINARIA - 21 DE ABRIL DEL 2023",
            "RESOLUCIÓN NRO. GAD-MI-071-2023-SG",
            "EL ILUSTRE CONCEJO MUNICIPAL DEL GOBIERNO AUTÓNOMO DESCENTRALIZADO",
            "DEL CANTÓN SAN MIGUEL DE IBARRA", "CONSIDERANDO:",
            "Que, el artículo 238 de la Constitución de la República establece la autonomía.",
            "RESUELVE: autorizar la suscripción del convenio.", "Lo certifico."]
    _expediente(o / "Acta Nro. 011.pdf", [hoja])
    _expediente(o / "18_Resolucion_GAD-MI-071-2023-SG.pdf", [hoja])
    idx = tmp_path / "i.docx"
    _docx(idx, [["19", "Resolución Nro. GAD-MI-071-2023-SG", "21/04/2023",
                 "18_Resolucion_GAD-MI-071-2023-SG.pdf", ""],
                ["20", "Acta Nro. 011", "21/04/2023", "Acta Nro. 011.pdf", ""]])
    res = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E")["resultados"]}
    assert res["19"].estado.startswith("Copiado"), (res["19"].estado, res["19"].observacion)
    r = res["20"]
    assert r.estado == CITA_INDIRECTA, (r.estado, r.observacion)
    assert "GAD-MI-071-2023-SG" in r.observacion or "Resoluci" in r.observacion, r.observacion
