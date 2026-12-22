"""Un convenio, contrato o acta que falta NO es «cita indirecta» aunque otro documento lo nombre
(revisión 2026-12-22, error 2). Antes: el convenio ausente salía «Cita indirecta: no hace falta
conseguirlo» porque el contrato lo menciona."""
from __future__ import annotations

import docx
import pymupdf as fitz

from salida.entrega import CITA_INDIRECTA, crearEntrega
from salida.indice_informe import crearIndice, esPrincipal


def _pdf(ruta, paginas):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for t in paginas:
        d.new_page().insert_textbox(fitz.Rect(60, 60, 540, 780), t, fontsize=11)
    d.save(str(ruta))
    d.close()


def _convenio_sin_su_pdf(tmp_path):
    conv = tmp_path / "89-PSM-2022_LA_CAROLINA"
    _pdf(conv / "05_FINANCIERO" / "EXPEDIENTE.pdf", [
        "CONTRATO DE EJECUCION DE OBRA Nro. 001-MCO-GADPRLC-2023\nEn el marco del Convenio Nro. "
        "89-PSM-2022 suscrito el 10 de mayo de 2022\nIbarra, 15 de marzo de 2023\nPrimera.- Objeto",
        "Segunda.- Precio: USD 45.000,00",
        "Oficio Nro. 062-GADPRLC-2023\nLa Carolina, 12 de febrero de 2023\nEn atencion al Memorando "
        "Nro. PCIS-2022-01161-M del 19 de agosto de 2022 y al Convenio Nro. 89-PSM-2022 informo."])
    inf = docx.Document()
    inf.add_paragraph("CONVENIO NRO. 89-PSM-2022")
    t = inf.add_table(rows=1, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "Nro. de Convenio:", "89-PSM-2022"
    inf.add_paragraph("2.1.\tEl 10 de mayo de 2022 se suscribió el Convenio Nro. 89-PSM-2022.")
    inf.add_paragraph("2.2.\tCon Memorando Nro. PCIS-2022-01161-M del 19 de agosto de 2022 se pidió el pago.")
    inf.add_paragraph("2.3.\tCon Oficio Nro. 062-GADPRLC-2023 del 12 de febrero de 2023 se informó.")
    inf.add_paragraph("2.4.\tEl 15 de marzo de 2023 se suscribió el Contrato Nro. 001-MCO-GADPRLC-2023.")
    ruta = conv / "INFORME_TECNICO.docx"
    inf.save(str(ruta))
    return conv, ruta


def test_es_principal():
    for n in ("Convenio Nro. 89-PSM-2022", "Convenio Modificatorio 1", "Primera adenda",
              "Contrato 001-MCO-GADPRLC-2023", "Acta de recepción definitiva", "Acta de Fiel Cumplimiento",
              "Acta de entrega recepción"):
        assert esPrincipal(n), n
    for n in ("Memorando PCIS-2022-01161-M", "Oficio Nro. 062-2021", "Factura Nro. 001-001-000000123"):
        assert not esPrincipal(n), n


def test_indice_no_pone_cita_indirecta_al_convenio(tmp_path):
    conv, inf = _convenio_sin_su_pdf(tmp_path)
    r = crearIndice(inf, [conv])
    filas = {f["documento"].split(" (")[0]: f for f in r["filas"]}
    c = next(v for k, v in filas.items() if k.startswith("Convenio") and "89-PSM-2022" in k)
    assert "Cita indirecta" not in c["archivo"] and c["origen"] != "Cita indirecta"
    assert "solo se menciona" in c["revisar"]
    # un memorando que solo está citado sigue siendo cita indirecta (regla de David 2026-12-14)
    assert filas["Memorando PCIS-2022-01161-M"]["origen"] == "Cita indirecta"


def test_entrega_marca_falta_al_convenio(tmp_path):
    conv, inf = _convenio_sin_su_pdf(tmp_path)
    r = crearIndice(inf, [conv])
    e = crearEntrega(r["docx"], [conv], tmp_path / "ENTREGA", informe_final=inf)
    est = {x.entrada.documento.split(" (")[0]: x for x in e["resultados"]}
    c = next(v for k, v in est.items() if k.startswith("Convenio") and "89-PSM-2022" in k)
    assert c.estado != CITA_INDIRECTA and c.destino is None
    assert "principal" in c.observacion
    assert est["Memorando PCIS-2022-01161-M"].estado == CITA_INDIRECTA
    assert "ÍNDICE COMPLETO" not in e["resumen"]["Estado del índice"]


def test_otro_convenio_o_contrato_viejo_no_es_principal():
    # caso 029: el contrato 041 de 2021 es de otro convenio; se cita solo para explicar un saldo
    assert not esPrincipal("Contrato 041-GPI-PS-2021 (USD 3.254,69)", "029-GPI-PS-2023")
    assert not esPrincipal("Convenio 33-PSM-2020", "89-PSM-2022")
    assert esPrincipal("Convenio Nro. 89-PSM-2022", "89-PSM-2022")
    assert esPrincipal("Contrato 001-MCO-GADPRLC-2023", "89-PSM-2022")
    assert esPrincipal("Convenio Modificatorio 1", "89-PSM-2022")
