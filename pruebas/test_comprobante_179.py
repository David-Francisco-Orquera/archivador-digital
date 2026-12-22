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
