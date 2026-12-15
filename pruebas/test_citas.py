"""Citas indirectas por lo que dice el documento y su fecha, y hojas que SON el documento por su
encabezado (David 2026-12-15, convenio 029: estudios definitivos y reporte del BCE)."""
from datetime import date

from salida.extraer_documento import citaEnTexto, encabezadoDice, palabrasCita

ACTA = ("ACTA DE CIERRE Y FIEL CUMPLIMIENTO\nCONVENIO Nro. 029-GPI-PS-2023\nANTECEDENTES:\n"
        "Que, mediante oficio se solicitó el cierre del convenio entre las partes y se revisaron "
        "todos los documentos del expediente.\n"
        "Que, con fecha 14 de agosto de 2024 se aprobaron los estudios definitivos de la vía, "
        "con una longitud de 2.492,40 m y un ancho de 7,00 m.\n")
CLAUSULA = ("CONVENIO Nro. 029-GPI-PS-2023\nCLÁUSULA TERCERA.- COMPROMISOS\nEl GPI se compromete "
            "a elaborar los estudios definitivos del proyecto, que serán aprobados por las partes.")
BCE = ("BANCO CENTRAL DEL ECUADOR\nREPORTE DE MOVIMIENTOS\nCuenta 47220004\n"
       "16/08/2023 DÉBITO TRANSFERENCIA CONVENIO No. 19-GPI-PS-2023  50.000,00")


def test_cita_por_frase_y_fecha():
    p = palabrasCita("Estudios definitivos aprobados", ["029-GPI-PS-2023"])
    f = citaEnTexto(p, date(2024, 8, 14), ACTA)
    assert f and "aprobaron los estudios definitivos" in f
    assert citaEnTexto(p, date(2024, 8, 15), ACTA) is None       # otra fecha: no
    assert citaEnTexto(p, None, ACTA)                             # sin fecha: frase + «se aprobaron»
    assert citaEnTexto(p, None, CLAUSULA) is None                 # una obligación no es la cita
    assert not encabezadoDice(p, date(2024, 8, 14), ACTA)         # el acta CITA, no ES


def test_hoja_que_es_el_reporte_del_bce():
    p = palabrasCita("Reporte del BCE (acreditación)", ["029-GPI-PS-2023"])
    assert encabezadoDice(p, date(2023, 8, 16), BCE)
    assert not encabezadoDice(p, date(2023, 8, 17), BCE)
    assert not encabezadoDice(p, date(2023, 8, 16), ACTA)


def test_entrega_cita_indirecta_y_bce(tmp_path):
    import fitz

    from pruebas.test_entrega import _docx
    from salida.entrega import CITA_INDIRECTA, EXTRAIDO_REVISAR, crearEntrega

    def pdf(ruta, hojas):
        ruta.parent.mkdir(parents=True, exist_ok=True)
        d = fitz.open()
        for t in hojas:
            d.new_page().insert_textbox(fitz.Rect(50, 50, 560, 800), t, fontsize=9)
        d.save(ruta)
        d.close()

    origen = tmp_path / "convenio"
    pdf(origen / "acta_cierre_convenio_nro_029-gpi-ps-2023-signed.pdf", [ACTA])
    pdf(origen / "convenio_029.pdf", [CLAUSULA])
    pdf(origen / "Financiero" / "Financiero.pdf",
        ["COMPROBANTE DE EGRESO CE 2023/1755\nPago según convenio", BCE,
         "ANEXO\nOtros documentos del expediente financiero"])
    idx = tmp_path / "indice.docx"
    _docx(idx, [
        ["1", "Acta de cierre y fiel cumplimiento", "", "acta_cierre_convenio_nro_029-gpi-ps-2023-signed.pdf", ""],
        ["2", "Estudios definitivos aprobados", "14/08/2024", "estudios_definitivos.pdf", ""],
        ["3", "Reporte del BCE (acreditación)", "16/08/2023", "reporte_bce.pdf", ""],
    ])
    r = crearEntrega(idx, [origen], tmp_path / "ENTREGA")
    por = {x.entrada.numero: x for x in r["resultados"]}
    est = por["2"]
    assert est.estado == CITA_INDIRECTA and est.origen.name.startswith("acta_cierre")
    assert "aprobaron los estudios definitivos" in est.observacion
    bce = por["3"]
    assert bce.estado == EXTRAIDO_REVISAR and bce.origen.name == "Financiero.pdf"
    with fitz.open(bce.destino) as d:
        assert d.page_count == 1 and "BANCO CENTRAL" in d[0].get_text()
