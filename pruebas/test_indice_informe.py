"""Pruebas del índice de documentos de respaldo armado desde el informe final
(salida/indice_informe.py, pantalla 4)."""
from __future__ import annotations

from datetime import date
from pathlib import Path

import docx
import pymupdf as fitz
from docx.oxml import parse_xml

from salida.entrega import leerIndice
from salida.indice_informe import (DATOS_GENERALES, crearIndice, detectarDocumentos, leerInforme,
                                   textoPaginas)

_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def _numeracion(doc) -> tuple[str, str]:
    """Agrega una lista decimal (títulos) y una de literales; devuelve sus numId."""
    num = doc.part.numbering_part.element
    num.append(parse_xml(f'<w:abstractNum {_W} w:abstractNumId="90"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
                         '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'))
    num.append(parse_xml(f'<w:abstractNum {_W} w:abstractNumId="91"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
                         '<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'))
    num.append(parse_xml(f'<w:num {_W} w:numId="90"><w:abstractNumId w:val="90"/></w:num>'))
    num.append(parse_xml(f'<w:num {_W} w:numId="91"><w:abstractNumId w:val="91"/></w:num>'))
    return "90", "91"


def _numerar(p, num_id):
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:numPr {_W}><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>'))


def _informe(ruta):
    d = docx.Document()
    titulos, literales = _numeracion(d)
    d.add_paragraph("INFORME TÉCNICO ECONÓMICO DE LIQUIDACIÓN Y CIERRE DEL CONVENIO", style="Heading 1")
    d.add_paragraph("CONVENIO NRO. 77-PSM-2020", style="Heading 1")

    def titulo(t):
        _numerar(d.add_paragraph(t, style="Heading 2"), titulos)

    titulo("DATOS GENERALES:")
    t = d.add_table(rows=4, cols=2)
    for i, (k, v) in enumerate([("Nro. de Convenio:", "77-PSM-2020"),
                                ("Beneficiario / ejecutor:", "GAD Parroquial Rural de Prueba (RUC 1060000000001)"),
                                ("Fecha de suscripción del Convenio:", "24/08/2020"),
                                ("Fin del plazo vigente:", "31/12/2022")]):
        t.cell(i, 0).text, t.cell(i, 1).text = k, v
    titulo("ANTECEDENTES:")
    d.add_paragraph("2.1.\tCon Memorando Nro. PCIS-2020-01161-M del 19 de agosto de 2020, se solicitó la "
                    "certificación presupuestaria para el convenio.")
    d.add_paragraph("2.2.\tLa Dirección Financiera emitió la Certificación Presupuestaria Nro. 000531 "
                    "(transacción 001491) del 20 de agosto de 2020, por USD 231.000,00.")
    d.add_paragraph("2.3.\tEl 24 de agosto de 2020 se suscribió el Convenio Nro. 77-PSM-2020. Con Oficio "
                    "Nro. 062-2021 del 12 de febrero de 2021, el GAD Parroquial informó que se adjudicaron "
                    "tres procesos de obra: MCO-GADAMB-2021-002, -003 y -004.")
    d.add_paragraph("2.4.\tEl 23 de abril de 2021, a pedido del GAD Parroquial (Oficio Nro. 196-2021), se "
                    "suscribió el Convenio Modificatorio 1.")
    d.add_paragraph("2.5.\tCon Oficio Nro. 130 GAD PRUEBA 2023 del 20 de septiembre de 2023 el GAD "
                    "Parroquial solicitó una prórroga.")
    d.add_paragraph("2.6.\tEl 8 de octubre de 2026 se realizó la primera visita técnica. El GAD Parroquial "
                    "entregó además el Comprobante de Retención Nro. 001-001-000000352 del 31/12/2021.")
    titulo("ANÁLISIS ECONÓMICO")
    d.add_paragraph("3.1. REPORTE DE TRANSFERENCIAS", style="Heading 2")
    t = d.add_table(rows=2, cols=3)
    for i, v in enumerate(["DESEMBOLSO", "COMPROBANTE", "MONTO (USD)"]):
        t.cell(0, i).text = v
    for i, v in enumerate(["Primer desembolso (30 %)", "CE-2020-1401 / SPI 886732", "69.300,00"]):
        t.cell(1, i).text = v
    titulo("ACLARACIONES EXPEDIENTE DE CIERRE DEL CONVENIO")
    _numerar(d.add_paragraph("Primera aclaración sin documentos.", style="List Paragraph"), literales)
    _numerar(d.add_paragraph("El Oficio Nro. 130 (20/09/2023) cita otro plazo.", style="List Paragraph"),
             literales)
    d.add_paragraph("Particular que comunico para los fines pertinentes.")
    d.add_paragraph("Elaborado por: Ing. Prueba")
    d.add_paragraph("Fecha de elaboración: 10/11/2026")
    d.save(str(ruta))
    return ruta


def _pdf(ruta, paginas: list[str]):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for texto in paginas:
        pg = d.new_page()
        pg.insert_textbox(fitz.Rect(60, 60, 540, 780), texto, fontsize=11)
    d.save(str(ruta))
    d.close()


def test_numerales_y_datos(tmp_path):
    ps, datos = leerInforme(_informe(tmp_path / "inf.docx"))
    assert datos["convenio"] == "77-PSM-2020"
    assert datos["beneficiario"] == "GAD Parroquial Rural de Prueba"
    assert datos["suscripcion"] == date(2020, 8, 24) and datos["fin_plazo"] == date(2022, 12, 31)
    numerales = [p.numeral for p in ps]
    assert DATOS_GENERALES in numerales and "2.1" in numerales and "3.1" in numerales
    assert "4.b" in numerales            # literal b) de la seccion 4 (ACLARACIONES)
    assert all("Elaborado" not in p.texto for p in ps)
    assert datos["elaborado"][0].startswith("Elaborado por")


def test_documentos_citados(tmp_path):
    ps, datos = leerInforme(_informe(tmp_path / "inf.docx"))
    docs = {d.descripcion().split(" (")[0]: d for d in detectarDocumentos(ps, datos)}
    m = docs["Memorando PCIS-2020-01161-M"]
    assert m.fecha == date(2020, 8, 19) and m.numerales == ["2.1"]
    c = docs["Certificación presupuestaria Nro. 000531"]
    assert c.fecha == date(2020, 8, 20) and "231.000,00" in c.montos
    assert docs["Convenio Nro. 77-PSM-2020"].fecha == date(2020, 8, 24)
    # un proceso no es un documento: «se adjudicaron tres procesos…» lo respalda el Oficio
    assert not any(k.startswith("Proceso") for k in docs)
    assert "Oficio Nro. 062-2021" in docs
    # "(Oficio Nro. 196-2021)" no se lleva la fecha del modificatorio
    assert docs["Oficio Nro. 196-2021"].fecha is None
    assert docs["Convenio Modificatorio 1"].fecha == date(2021, 4, 23)
    # "Oficio Nro. 130" y "Oficio Nro. 130 GAD PRUEBA 2023" son el mismo
    o = docs["Oficio Nro. 130 GAD PRUEBA 2023"]
    assert "Oficio Nro. 130" not in docs and o.numerales == ["2.5", "4.b"]
    assert docs["Comprobante de egreso CE-2020-1401"].numerales == ["3.1"]
    assert "Reporte SPI Nro. 886732" in docs
    assert docs["Comprobante de retención Nro. 001-001-000000352"].origen_sugerido == "gad"
    assert "Acta de la visita técnica del 08/10/2026" in docs


def test_crear_indice_y_ubicar(tmp_path):
    inf = _informe(tmp_path / "inf_v07.docx")
    conv = tmp_path / "CONVENIO"
    # expediente de Financiero: el memorando en las hojas 3-4 de un PDF de 7
    _pdf(conv / "05_FINANCIERO" / "1401_EXPEDIENTE.pdf", [
        "COMPROBANTE DE EGRESO\nCE-2020-1401\nFecha: 10/09/2020", "anexo del comprobante",
        "MEMORANDO Nro. PCIS-2020-01161-M\nIbarra, 19 de agosto de 2020\nPARA: Directora Financiera",
        "segunda hoja del memorando", "OFICIO Nro. 062-2021\nAmbuqui, 12 de febrero de 2021",
        "texto del oficio", "fin"])
    r = crearIndice(inf, [conv])
    assert r["docx"].name == "77-PSM-2020_INDICE_DOCUMENTOS_RESPALDO.docx"
    assert r["xlsx"].exists() and r["documentos"] >= 10
    filas = {f["documento"].split(" (")[0]: f for f in r["filas"]}
    memo = filas["Memorando PCIS-2020-01161-M"]
    assert memo["archivo"].startswith("1401_EXPEDIENTE.pdf, pp. 3")
    assert memo["origen"] == "Digital (Dir. Financiera)"
    assert filas["Convenio Modificatorio 1"]["archivo"] == "No ubicado en las carpetas revisadas"
    # la Carpeta de entrega lo lee: misma tabla, ARCHIVO con hojas
    entradas, convenio = leerIndice(r["docx"])
    assert convenio == "77-PSM-2020"
    e = next(x for x in entradas if x.documento.startswith("Memorando PCIS-2020-01161-M"))
    assert e.pedidos[0].nombre == "1401_EXPEDIENTE.pdf" and "pp. 3" in e.pedidos[0].nota
    assert e.fecha == date(2020, 8, 19)
    # David 2026-12-30: se ACTUALIZA el que ya existe (no _2); el anterior queda guardado aparte
    r2 = crearIndice(inf, [conv])
    assert r2["docx"] == r["docx"] and r2["actualizado"]
    assert not (tmp_path / "77-PSM-2020_INDICE_DOCUMENTOS_RESPALDO_2.docx").exists()
    assert r2["retirado"] and any(Path(r2["retirado"]).iterdir()) or r2["retirado"] == "Papelera"
    # pidiendo uno nuevo a propósito, sí sale aparte
    r3 = crearIndice(inf, [conv], nuevo=True)
    assert r3["docx"].name == "77-PSM-2020_INDICE_DOCUMENTOS_RESPALDO_2.docx"


def test_actualizar_indice_conserva_lo_hecho_a_mano(tmp_path):
    inf = _informe(tmp_path / "inf_v07.docx")
    conv = tmp_path / "CONVENIO"
    _pdf(conv / "05_FINANCIERO" / "1401_EXPEDIENTE.pdf", [
        "MEMORANDO Nro. PCIS-2020-01161-M\nIbarra, 19 de agosto de 2020\nPARA: Directora Financiera", "fin"])
    r = crearIndice(inf, [conv])
    d = docx.Document(str(r["docx"]))
    filas_tabla = [(t, f) for t in d.tables for f in t.rows[1:]]
    modif = next(f for _, f in filas_tabla if f.cells[1].text.startswith("Convenio Modificatorio 1"))
    modif.cells[4].text = "MODIFICATORIO_FIRMADO.pdf"          # usted puso el archivo
    quitada = next(f for _, f in filas_tabla if f is not modif)
    texto_quitada = quitada.cells[1].text
    quitada._tr.getparent().remove(quitada._tr)                # usted quitó una fila
    t0 = filas_tabla[0][0]
    nueva = t0.add_row()                                       # usted agregó una fila
    for i, v in enumerate(["99", "Certificado bancario de la cuenta del GAD", "05/05/2021", "—",
                           "CERTIFICADO_BANCO.pdf", "Digital"]):
        nueva.cells[i].text = v
    d.save(str(r["docx"]))

    r2 = crearIndice(inf, [conv], actualizar=r["docx"])
    assert r2["docx"] == r["docx"] and r2["a_mano"] == {"cambiados": 1, "agregados": 1, "quitados": 1}
    por_doc = {f["documento"]: f for f in r2["filas"]}
    assert next(f for k, f in por_doc.items() if k.startswith("Convenio Modificatorio 1"))["archivo"] == \
        "MODIFICATORIO_FIRMADO.pdf"
    assert por_doc["Certificado bancario de la cuenta del GAD"]["archivo"] == "CERTIFICADO_BANCO.pdf"
    assert texto_quitada not in por_doc
    # la Carpeta de entrega lee lo suyo
    entradas, _ = leerIndice(r2["docx"])
    assert any(e.pedidos[0].nombre == "CERTIFICADO_BANCO.pdf" for e in entradas)
    # y al actualizar otra vez (sin tocar nada) se mantiene
    r3 = crearIndice(inf, [conv])
    assert {f["documento"] for f in r3["filas"]} == set(por_doc)
    por_doc3 = {f["documento"]: f for f in r3["filas"]}
    assert por_doc3["Certificado bancario de la cuenta del GAD"]["archivo"] == "CERTIFICADO_BANCO.pdf"
    # un cambio nuevo sobre la fila que usted agregó también se conserva
    d = docx.Document(str(r3["docx"]))
    fila = next(f for t in d.tables for f in t.rows[1:] if f.cells[1].text.startswith("Certificado bancario"))
    fila.cells[4].text = "CERTIFICADO_BANCO_v2.pdf"
    d.save(str(r3["docx"]))
    r4 = crearIndice(inf, [conv])
    por_doc4 = {f["documento"]: f for f in r4["filas"]}
    assert por_doc4["Certificado bancario de la cuenta del GAD"]["archivo"] == "CERTIFICADO_BANCO_v2.pdf"
    assert texto_quitada not in por_doc4


def test_texto_paginas():
    assert textoPaginas([2, 3, 4, 9]) == "pp. 3-5 y 10"
    assert textoPaginas([0]) == "p. 1"
    assert textoPaginas(None, 7) == "7 pp."


def test_informe_sin_numeracion_automatica(tmp_path):
    d = docx.Document()
    d.add_paragraph("INFORME TÉCNICO ECONÓMICO DE LIQUIDACIÓN Y CIERRE", style="Heading 1")
    d.add_paragraph("CONVENIO NRO. 12-PSM-2021", style="Heading 1")
    d.add_paragraph("1. DATOS GENERALES:", style="Heading 2")
    d.add_paragraph("2. ANTECEDENTES:", style="Heading 2")
    d.add_paragraph("2.1. Con Memorando Nro. PCIS-2021-00001-M del 2 de enero de 2021 se pidió algo.")
    d.add_paragraph("3. COMPROMISO DE LAS PARTES:", style="Heading 2")
    d.add_paragraph("Según la cláusula tercera, con Oficio Nro. 005-2021 del 3 de enero de 2021.")
    d.save(str(tmp_path / "s.docx"))
    ps, datos = leerInforme(tmp_path / "s.docx")
    assert datos["convenio"] == "12-PSM-2021"
    assert [p.numeral for p in ps] == ["2.1", "3"]


def test_el_informe_no_se_cita_a_si_mismo(tmp_path):
    """Ninguna versión del informe (ni índices) sirve de respaldo: nunca se enlaza a él."""
    from salida.entrega import esInformeOIndice
    inf = _informe(tmp_path / "77-PSM-2020_INFORME_v07.docx")
    conv = tmp_path / "CONVENIO"
    memo = ["MEMORANDO Nro. PCIS-2020-01161-M\nIbarra, 19 de agosto de 2020\nPARA: Directora Financiera"]
    # el informe impreso a PDF (con otro nombre) cita el memorando: no cuenta
    _pdf(conv / "77 informe firmado.pdf", ["INFORME TÉCNICO ECONÓMICO DE LIQUIDACIÓN Y CIERRE DEL CONVENIO\n"
                                           "Con Memorando Nro. PCIS-2020-01161-M del 19 de agosto de 2020"])
    _pdf(conv / "09_INFORME_CIERRE" / "borrador.pdf", memo)
    _pdf(conv / "77-PSM-2020_INFORME_v07.pdf", memo)
    _pdf(conv / "05_FINANCIERO" / "memo.pdf", memo)
    for n in ("77 informe firmado.pdf", "09_INFORME_CIERRE/borrador.pdf"):
        assert esInformeOIndice(conv / n)
    assert esInformeOIndice(conv / "77-PSM-2020_INFORME_v07.pdf", inf)
    assert not esInformeOIndice(conv / "05_FINANCIERO" / "memo.pdf", inf)
    r = crearIndice(inf, [conv])
    memo_f = next(f for f in r["filas"] if f["documento"].startswith("Memorando PCIS-2020-01161-M"))
    assert memo_f["archivo"].startswith("memo.pdf")
    todos = " ".join(f["archivo"] for f in r["filas"])
    assert "informe" not in todos.lower() and "borrador" not in todos


def test_un_documento_un_archivo():
    """Varias copias halladas: en el índice va UNA (la segura; entre seguras, el archivo
    suelto). Unas hojas dudosas de un PDF grande (un plano) no ganan a un archivo suelto."""
    from salida.indice_informe import DocCitado, Ubicador, celdaArchivo
    d = DocCitado(tipo="Oficio", codigo="0055-O", nombre="", clave="oficio_55_0")
    d.ubicaciones = [
        {"archivo": "estudio_definitivo.pdf", "ruta": None, "paginas": [95, 96, 97], "total": 120,
         "seguro": False, "nota": ""},
        {"archivo": "AUTORIZACION INICIO DE CONTRATO.pdf", "ruta": None, "paginas": None, "total": 2,
         "seguro": True, "nota": ""},
        {"archivo": "acta.pdf", "ruta": None, "paginas": [7], "total": 20, "seguro": True, "nota": ""},
    ]
    Ubicador._elegirUna(d)
    assert celdaArchivo(d) == "AUTORIZACION INICIO DE CONTRATO.pdf (2 pp.)"
    assert [u["archivo"] for u in d.otras_copias] == ["acta.pdf", "estudio_definitivo.pdf"]


def test_proceso_junto_al_contrato_no_es_fila_aparte():
    """Caso David 2026-12-07: tabla «PROCESO / CONTRATO» → «MCO-GADAMB-2021-003 / Contrato
    002-MCO-GADAM-2021». El proceso es el código del contrato, no otro documento."""
    from salida.indice_informe import Parrafo
    p = Parrafo("4.1", "MCO-GADAMB-2021-003 / Contrato 002-MCO-GADAM-2021 | Peñaherrera, Chaupi "
                       "Guarangui | Ing. José Julián Aguirre Quilca | 50.709,30", 4,
                "CONDICIONES GENERALES DE EJECUCIÓN", es_tabla=True)
    nombres = [d.descripcion() for d in detectarDocumentos([p], {"convenio": "33-PSM-2020"})]
    assert any("Contrato 002-MCO-GADAM-2021" in n for n in nombres), nombres
    assert not any(n.startswith("Proceso") for n in nombres), nombres


def test_memorando_abreviado_es_el_mismo_documento():
    """Caso David 2026-12-14 (029-GPI-PS-2023): «Memorando 0339-M» en Conclusiones (11) es el
    «Memorando PCI-DFIS-SFIS-2026-0339-M» de 2.16: una sola fila con los dos numerales."""
    from salida.indice_informe import Parrafo
    ps = [Parrafo("2.16", "Mediante Memorando Nro. PCI-DFIS-SFIS-2026-0339-M de 22 de abril de 2026 "
                          "se aprobó la liquidación y con Memorando Nro. PCI-DGVI-SEI-2026-0310-M "
                          "de 22 de abril de 2026 se remitió la planilla.", 1, "CONDICIONES"),
          Parrafo("11", "Con los Memorandos 0339-M y 0310-M se aprobó la liquidación de la obra.",
                  2, "CONCLUSIONES")]
    docs = detectarDocumentos(ps, {"convenio": "029-GPI-PS-2023"})
    memos = [d for d in docs if d.tipo.startswith("Memorando")]
    assert len(memos) == 2, [d.descripcion() for d in docs]
    for d in memos:
        assert "2.16" in d.numerales and "11" in d.numerales, (d.descripcion(), d.numerales)
    # y al revés: el abreviado aparece primero
    docs = detectarDocumentos(list(reversed(ps)), {"convenio": "029-GPI-PS-2023"})
    memos = [d for d in docs if d.tipo.startswith("Memorando")]
    assert len(memos) == 2 and all("PCI-" in d.codigo for d in memos), [d.descripcion() for d in docs]


def test_cita_indirecta_no_se_pide():
    """Caso David 2026-12-14 (029-GPI-PS-2023, 2.14): «(Resoluciones PCI-DGVI-2025-035 y -054,
    citadas en el informe del administrador)»: cita indirecta, el respaldo es ese informe."""
    from salida.indice_informe import Parrafo, _fuenteDe, celdaArchivo, origenDe
    ps = [Parrafo("2.14", "El plazo del contrato se suspendió del 15/09/2025 al 14/11/2025 "
                          "(Resolución Nro. PCI-DGVI-2025-035, citada en el informe del administrador "
                          "del contrato), con lo cual el nuevo vencimiento pasó al 12/01/2026.", 1, "A"),
          Parrafo("2.15", "Mediante Informe Nro. IMI-PS-2026-00654-M el administrador del contrato "
                          "presentó su informe final.", 2, "A")]
    docs = detectarDocumentos(ps, {"convenio": "029-GPI-PS-2023"})
    res = next(d for d in docs if d.tipo == "Resolución")
    assert res.cita_en.startswith("el informe del administrador"), res.cita_en
    assert origenDe(res) == "indirecta"
    assert celdaArchivo(res).startswith("Cita indirecta: se cita en el informe del administrador")


def test_ubicador_cita_indirecta_automatica(tmp_path):
    """No está el oficio, pero otro documento del expediente lo cita: el índice lo pone como cita
    indirecta («se cita en «mail_gpi.pdf» …») y no como «no se encontró» (David 2026-12-14)."""
    import fitz
    from salida.indice_informe import DocCitado, Ubicador, celdaArchivo, origenDe
    c = tmp_path / "conv"
    c.mkdir()
    pdf = fitz.open()
    pg = pdf.new_page()
    for i, l in enumerate(["Oficio Nro. GPI-NA-DGVI-2026-0101-O", "Ibarra, 5 de mayo de 2026",
                           "En atención al Oficio Nro. IMI-OP-2026-00086-O, de fecha 29 de abril",
                           "de 2026, remito la documentación solicitada.", "Atentamente,"]):
        pg.insert_text((60, 60 + 16 * i), l, fontsize=10)
    pdf.save(c / "mail_gpi.pdf")
    d = DocCitado(tipo="Oficio", codigo="IMI-OP-2026-00086-O", nombre="", clave="x")
    Ubicador([c]).ubicar(d)
    assert not d.ubicaciones and "mail_gpi.pdf" in d.cita_en, (d.ubicaciones, d.cita_en)
    assert origenDe(d) == "indirecta" and celdaArchivo(d).startswith("Cita indirecta: se cita en")


def test_visita_no_requerida_no_arma_acta():
    """Caso David 2026-12-16: «Visitas técnicas: No requeridas … acta de recepción provisional
    (firmada el 15/04/2026)» armaba un «Acta de la visita técnica del 15/04/2026» que no existe."""
    import datetime as dt
    from salida.indice_informe import fechasDeVisita
    fila = ("Visitas técnicas: | No requeridas: análisis documental. La existencia de la obra consta en "
            "el acta de recepción provisional (firmada el 15/04/2026) y en el acta de cierre.")
    assert fechasDeVisita(fila) == []
    # la fecha de otro documento en la misma frase tampoco es de una visita
    assert fechasDeVisita("En la visita técnica se revisó el acta de recepción provisional del 15/04/2026.") == []
    # las visitas reales siguen saliendo
    assert fechasDeVisita("Visitas técnicas: | 08/10/2026; 15/10/2026") == [dt.date(2026, 10, 8), dt.date(2026, 10, 15)]
    assert fechasDeVisita("El 8 de octubre de 2026 se realizó la primera visita técnica.") == [dt.date(2026, 10, 8)]


def test_normativa_citada_no_es_fila():
    """Caso 33-PSM-2020 (2026-12-17): «al amparo de la Resolución Administrativa Nro.
    274-GAD-I-ALC-2025» es una norma, no un documento del expediente: no se busca ni va en la
    tabla (David: «yo no soy para estar buscando las leyes»). Un documento del trámite sí."""
    from salida.indice_informe import Parrafo
    ps = [Parrafo("2", "El técnico velará por el cumplimiento de las obligaciones, al amparo de la "
                       "Resolución Administrativa Nro. 274-GAD-I-ALC-2025.", 1, "ANTECEDENTES"),
          Parrafo("2.6", "Mediante Resolución Nro. GAD-MI-135-2020-SG del 24 de agosto de 2020 el "
                         "Concejo autorizó la firma, de conformidad con el Convenio Nro. 33-PSM-2020.",
                  1, "ANTECEDENTES")]
    docs = detectarDocumentos(ps, {"convenio": "33-PSM-2020"})
    por = {d.codigo: d for d in docs}
    assert por["274-GAD-I-ALC-2025"].normativa
    assert not por["GAD-MI-135-2020-SG"].normativa
    assert not por["33-PSM-2020"].normativa


def test_fecha_de_la_fila_de_tabla():
    """Tabla 7.1 del 33: «COMPROBANTE: CE-2020-1401 / SPI 886732 | FECHA DE TRANSFERENCIA:
    11/09/2020»: el reporte SPI toma la fecha de su fila (antes salía sin fecha)."""
    from salida.indice_informe import Parrafo
    p = Parrafo("7.1", "DESEMBOLSO: Primer desembolso (30 %) | COMPROBANTE: CE-2020-1401 / SPI 886732 "
                       "| FECHA DE TRANSFERENCIA: 11/09/2020 | MONTO (USD): 69.300,00", 7, "LIQUIDACIÓN",
                es_tabla=True)
    docs = detectarDocumentos([p], {"convenio": "33-PSM-2020"})
    spi = next(d for d in docs if d.tipo == "Reporte SPI")
    assert spi.fecha and spi.fecha.isoformat() == "2020-09-11", spi.fechas


def _docs029(*parrafos):
    from salida.indice_informe import Parrafo
    ps = [Parrafo(n, t, 1, "A", es_tabla=tab) for n, t, tab in parrafos]
    return detectarDocumentos(ps, {"convenio": "029-GPI-PS-2023"})


def test_documentos_clave_sin_numero_029():
    """Borrador 12 del 029 (2026-12-17): adendas, informe técnico motivado, acta de recepción
    provisional, oficio sin número y cartas no salían en el índice."""
    docs = _docs029(
        ("Datos generales", "Ampliaciones de plazo: Primera adenda ampliatoria de plazo y presupuesto "
                            "(25/06/2024): 365 días. Segunda adenda ampliatoria de plazo (06/06/2025): hasta "
                            "el 31/12/2025.", True),
        ("2.8", "2.8. Con oficio del 05/07/2023 el GPI pidió al Alcalde transferir USD 51.562,00.", False),
        ("2.13", "2.13. Con Informe Técnico Motivado (25/05/2025) y Oficio PCI-DGVI-SEI-2025-0062-O "
                 "(27/05/2025) la administradora pidió ampliar el plazo.", False),
        ("2.15", "2.15. El contratista avisó la terminación el 12/01/2026 (carta PCI-CIU-2026-0034).", False),
        ("2.16", "2.16. El acta de recepción provisional lleva fecha del 26/02/2026 (recepción física del "
                 "23/02/2026) y se firmó electrónicamente el 15/04/2026.", False))
    f = {d.descripcion().split(" (")[0]: d.fecha.isoformat() if d.fecha else "" for d in docs}
    assert f.get("Primera adenda") == "2024-06-25", f
    assert f.get("Segunda adenda") == "2025-06-06", f
    assert f.get("Oficio sin número del 05/07/2023") == "2023-07-05", f
    assert f.get("Informe Técnico Motivado") == "2025-05-25", f
    assert f.get("Carta PCI-CIU-2026-0034") == "2026-01-12", f
    assert f.get("Acta de recepción provisional") == "2026-02-26", f


def test_lo_que_no_consta_no_es_fila():
    """«no consta una tercera adenda», «…ni el acta de recepción definitiva»: no existen."""
    docs = _docs029(
        ("Datos generales", "La obra culminó el 06/02/2026; no consta una tercera adenda ni un convenio "
                            "nuevo.", True),
        ("11", "No adjunta la liquidación, el informe motivado de cierre ni el acta de recepción "
               "definitiva.", False),
        ("11", "Que se entregue la respuesta al Memorando PCI-DGVI-SEI-2025-0277-M y el acta de "
               "recepción definitiva; b) que Financiero gestione el reintegro.", False))
    nombres = [d.descripcion() for d in docs]
    assert not any("adenda" in n.lower() or "definitiva" in n.lower() for n in nombres), nombres
    assert any("0277-M" in n for n in nombres), nombres


def test_abreviado_de_otro_tipo_y_fecha_compartida():
    """«informe de fiscalización PCI-DGVI-SEI-2025-0055-O» y luego «Informe de fiscalización
    0055-O» = una fila; «Memorandos A y B (22/04/2026)»: A también es del 22/04/2026."""
    docs = _docs029(
        ("2.16", "El informe de fiscalización PCI-DGVI-SEI-2025-0055-O (20/04/2026) y los Memorandos "
                 "PCI-DFIS-SFIS-2026-0339-M y PCI-DGVI-SEI-2026-0310-M (22/04/2026) aprobaron la planilla 6.",
         False),
        ("7.2", "CONCEPTO: Planilla 1 | FUENTE: Informe de fiscalización 0055-O | TOTAL (USD): 35.605,16", True),
        ("11", "Informe de fiscalización 0055-O y memorandos 0339-M y 0310-M.", False))
    fis = [d for d in docs if "0055" in d.codigo]
    assert len(fis) == 1 and fis[0].tipo == "Informe de fiscalización", [d.descripcion() for d in docs]
    assert set(fis[0].numerales) == {"2.16", "7.2", "11"}
    memo = next(d for d in docs if d.codigo.endswith("0339-M"))
    assert memo.fecha and memo.fecha.isoformat() == "2026-04-22", memo.fechas


def test_tabla_citado_en_es_cita_indirecta_y_normas_029():
    docs = _docs029(
        ("10", "DOCUMENTO: Oficio del Prefecto del 28/03/2024 | CITADO EN: Primera adenda, antecedentes", True),
        ("2.4", "2.4. Con Memorando GPI-NA-DGVI-2022-797-M (24/11/2022) el GPI designó a la administradora, "
                "con base en la Resolución 020-GPI-PS-2016.", False),
        ("2.21", "2.21. La Resolución Nro. PCI-P-045-2024 del 14/08/2024, normativa interna del GPI para la "
                 "liquidación de convenios, derogó la Resolución 020-GPI-PS-2016.", False))
    of = next(d for d in docs if d.nombre.startswith("Oficio del Prefecto"))
    assert of.cita_en == "Primera adenda, antecedentes" and of.fecha.isoformat() == "2024-03-28"
    normas = {d.codigo for d in docs if d.normativa}
    assert normas == {"020-GPI-PS-2016", "PCI-P-045-2024"}, normas
