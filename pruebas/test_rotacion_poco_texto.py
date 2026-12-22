"""Error 12 (revisión 2026-12-22): una hoja de lado con poco texto (un sello de recibido, una
firma) no se enderezaba, porque el OSD de Tesseract dice «Too few characters» y se dejaba igual."""
import numpy as np
import pymupdf as fitz
import pytest

from ocr import preprocesado as pp


def _motor():
    try:
        import pytesseract
        from config.cargador import cargarConfig
        from ocr.motor_ocr import MotorOCR
        m = MotorOCR(cargarConfig())
        pytesseract.get_tesseract_version()
        return m
    except Exception:
        pytest.skip("Falta Tesseract en este equipo")


def _hoja(lineas, tam=20):
    d = fitz.open()
    p = d.new_page(width=595, height=842)
    y = 90
    for t in lineas:
        p.insert_text((60, y), t, fontsize=tam, fontname="helv")
        y += tam * 1.8
    return pp.a_gris(pp.rasterizarPagina(p, 300))


POCO_TEXTO = ["Recibido: 15/03/2021", "Hora: 10h30"]          # OSD dice «Too few characters»
ALGO_MAS = ["Recibido: 15/03/2021", "Firma: Ing. Carlos Andrade"]   # OSD sí decide


def test_osd_no_decide_con_poco_texto():
    _motor()
    girada = pp.aplicarRotacion(_hoja(POCO_TEXTO), 270)
    assert pp.rotacionOSD(girada) is None      # el caso del error: OSD no sirve aquí


@pytest.mark.parametrize("giro, arreglo", [(270, 90), (90, 270)])
def test_hoja_de_lado_con_poco_texto_se_endereza(giro, arreglo):
    m = _motor()
    girada = pp.aplicarRotacion(_hoja(POCO_TEXTO), giro)
    rot = pp.elegirRotacion(girada, m, {})
    assert rot == arreglo
    derecha = pp.aplicarRotacion(girada, rot)
    assert "Recibido" in m.ocrPagina(derecha).texto


@pytest.mark.parametrize("giro, arreglo", [(90, 270), (270, 90)])
def test_hoja_de_lado_no_se_anula_porque_tesseract_la_lee(giro, arreglo):
    """OSD acierta, pero antes se anulaba el giro porque Tesseract lee igual de bien la hoja de
    lado (misma confianza): la hoja quedaba de lado en el PDF."""
    m = _motor()
    girada = pp.aplicarRotacion(_hoja(ALGO_MAS), giro)
    assert pp.rotacionOSD(girada) == arreglo
    assert pp.elegirRotacion(girada, m, {}) == arreglo


def test_hoja_derecha_y_en_blanco_no_se_giran():
    m = _motor()
    assert pp.elegirRotacion(_hoja(POCO_TEXTO), m, {}) == 0
    blanca = np.full((3508, 2480), 255, dtype=np.uint8)
    assert pp.elegirRotacion(blanca, m, {}) == 0
