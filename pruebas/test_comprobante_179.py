"""Caso David 2026-12-22, convenio 179-GPI-PS-2020: la fila 32 «Comprobante de egreso CE 2021/0116»
salía «No encontrado» aunque la hoja 1 de «116 GOBIERNO PROVINCIAL DE IMBABURA 179-GPI-PS-2020
OCR.pdf» (174 hojas) es ese comprobante («C EGRESO/2021/0116», «Comprobante: CE»). Y al pulsar
«Usar este» sobre ese PDF se copiaba entero, no solo el comprobante."""
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz

from pruebas.test_entrega import _docx, _expediente
from salida.entrega import EXTRAIDO, crearEntrega
from salida.memoria_entrega import USAR, MemoriaEntrega

GRANDE = "116 GOBIERNO PROVINCIAL DE IMBABURA 179-GPI-PS-2020 OCR.pdf"
CE = ["GOBIERNO AUTONOMO SAN MIGUEL DE IBARRA", "GARCIA MORENO No.6-31 Y BOLIVAR", "IBARRA - Ecuador",
      "C EGRESO/2021/0116", "Comprobante: CE", "Fecha: 28/01/2021", "BCE MUN. IBARRA Cta 47220004",
      "Periodo: 01/2021", "Proveedor: GOBIERNO PROVINCIAL DE IMBABURA",
      "Cuenta Bancaria: BANCO DEL PACIFICO | CC | 5358485",
      "Detalle del Comprobante: CONVENIO NO.179-GPI-PS-2020 CONVENIO DE COOPERACION",
      "INTERINSTITUCIONAL Y TRANSFERENCIA DE RECURSOS", "Valor: 15.395,44"]
CE2 = ["Cuenta contable Debe Haber", "7801020 Transferencias 15.395,44", "Total 15.395,44",
       "Elaborado por: Tesoreria", "Aprobado por: Director Financiero"]
OTROS = [[f"Memorando Nro. PCIS-2021-00{i}-M", f"Ibarra, {i - 9} de febrero de 2021", "PARA: Director",
          "ASUNTO: trámite", "Texto del memorando con palabras del expediente.", "Atentamente,"]
         for i in range(10, 35)]


def _caso(tmp_path, archivo):
    o = tmp_path / "o"
    _expediente(o / GRANDE, [CE, CE2] + OTROS)
    idx = tmp_path / "i.docx"
    _docx(idx, [["32", "Comprobante de egreso CE 2021/0116 (USD 15.395,44)", "28/01/2021", archivo, ""]])
    return o, idx


def test_comprobante_c_egreso_anio_numero_se_halla_y_solo_sus_hojas(tmp_path):
    o, idx = _caso(tmp_path, "Expediente de Financiero")
    r = crearEntrega(idx, [o], tmp_path / "E")["resultados"][0]
    assert r.estado == EXTRAIDO, (r.estado, r.observacion)
    with fitz.open(r.destino) as d:
        assert d.page_count == 2 and "EGRESO/2021/0116" in d[0].get_text()


def test_usar_este_sobre_pdf_grande_saca_solo_el_documento(tmp_path):
    o, idx = _caso(tmp_path, "comprobante_116.pdf")
    mem = MemoriaEntrega(tmp_path / "datos" / "memoria_entrega.json")
    from salida.entrega import _huella
    mem.decidir("999-GPI-PS-2020", "Comprobante de egreso CE 2021/0116 (USD 15.395,44)", USAR,
                o / GRANDE, _huella(o / GRANDE, {}))
    r = crearEntrega(idx, [o], tmp_path / "E", memoria=mem)["resultados"][0]
    assert r.origen.name == GRANDE, (r.estado, r.observacion)
    with fitz.open(r.destino) as d:
        assert d.page_count == 2, r.observacion
    assert "solo las hojas" in r.observacion


RES_261 = ["GOBIERNO AUTONOMO DESCENTRALIZADO", "ADMINISTRACION 2019 - 2023", "ACTA NRO. 39-2020",
           "SESION ORDINARIA - 23 DE DICIEMBRE DE 2020", "RESOLUCION NRO. GAD-MI-261-2020-SG",
           "EL ILUSTRE CONCEJO MUNICIPAL DEL GOBIERNO AUTÓNOMO DESCENTRALIZADO",
           "DEL CANTÓN SAN MIGUEL DE IBARRA", "CONSIDERANDO:",
           "Que, el artículo 238 de la Constitución de la República establece la autonomía.",
           "RESUELVE: autorizar la suscripción del convenio.", "Lo certifico."]


def test_acta_39_que_es_la_resolucion_261_no_se_repite(tmp_path):
    """David 2026-12-23: la fila 24 «Acta Nro. 39-2020» (FÍSICO) salía con
    «2020-12-23_Acta_39-2020.pdf», que es la misma Resolución GAD-MI-261-2020-SG de la fila 23."""
    from pruebas.test_entrega import _docx_origen
    from salida.entrega import CITA_INDIRECTA
    o = tmp_path / "o"
    _expediente(o / "2020-12-23_Acta_39-2020.pdf", [RES_261])
    _expediente(o / "Resolución Nro. GAD-MI-261-2020-SG.pdf", [RES_261])
    idx = tmp_path / "i.docx"
    _docx_origen(idx, [["23", "Resolución Nro. GAD-MI-261-2020-SG", "23/12/2020", "Digital",
                        "Resolución Nro. GAD-MI-261-2020-SG.pdf"],
                       ["24", "Acta Nro. 39-2020", "23/12/2020", "Físico", "Acta Nro. 39-2020"]])
    res = {x.entrada.numero: x for x in crearEntrega(idx, [o], tmp_path / "E")["resultados"]}
    assert res["23"].estado.startswith("Copiado"), (res["23"].estado, res["23"].observacion)
    r = res["24"]
    assert r.estado == CITA_INDIRECTA, (r.estado, r.observacion)
    assert "GAD-MI-261-2020-SG" in r.observacion, r.observacion


def test_check_list_de_convenios_no_es_el_convenio(tmp_path):
    """David 2026-12-23: la fila 27 «Convenio 029-GPI-PS-2023» sacó las hojas 9-10 del PDF de 174,
    que son el check list «CONTROL DE DOCUMENTOS CONVENIOS» (no traen el número del convenio)."""
    from salida import extraer_documento as ed
    check = ["CONTROL DE DOCUMENTOS", "CONVENIOS", "DIRECCION: DIRECCION DE PARTICIPACION CIUDADANA",
             "BENEFICIARIO: GAD PROVINCIAL IMBABURA", "ADMINISTRADOR: RAMIRO PAEZ", "PERIODO: 2020",
             "FECHA DE RECEPCION: 20/1/2021", "DETALLE SI N/A OBSERVACIONES",
             "Requerimiento realizado por el beneficiario del convenio X", "Certificación Presupuestaria X",
             "Convenio X", "Resolución del Concejo Municipal de aprobación X", "Acuerdo de Pago X", "RUC X"]
    b = ed.preparar("Convenio 029-GPI-PS-2023 (USD 3.254,69; USD 51.562,00)", None,
                    excluir=["179-GPI-PS-2020"])
    assert ed.verificar(b, ["\n".join(check)])[0] is False
    conv = ["GAD PROVINCIAL DE IMBABURA", "CONVENIO DE COGESTIÓN N° 029-GPI-PS-2023",
            "ENTRE EL GOBIERNO PROVINCIAL DE IMBABURA Y EL GAD PARROQUIAL DE SALINAS",
            "Comparecen a la celebración del presente convenio las partes.",
            "CLÁUSULA PRIMERA.- ANTECEDENTES: texto del convenio con datos y montos."]
    assert ed.verificar(b, ["\n".join(conv)])[0] is True
