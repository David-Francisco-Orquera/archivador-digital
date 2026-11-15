"""Pruebas de la Fase 1 (pytest).

Ejecutar desde la raiz del proyecto:
    python -m pytest pruebas -q
"""
from __future__ import annotations

from pathlib import Path

import cv2
import numpy as np
import pymupdf as fitz
import pytest
from PIL import Image, ImageDraw, ImageFont

from ocr import preprocesado
from salida.pdf_capa_texto import nombreUnico, sanearNombre

RAIZ = Path(__file__).resolve().parent.parent
TESSERACT_EXE = RAIZ / "tesseract_portable" / "tesseract.exe"
requiere_tesseract = pytest.mark.skipif(not TESSERACT_EXE.exists(),
                                        reason="Falta tesseract_portable/tesseract.exe")

LINEAS_OFICIO = [
    "OFICIO NRO. GADMI-DPL-2020-0123-O",
    "Ibarra, 15 de marzo de 2020",
    "PARA: Jefe de Departamento",
    "ASUNTO: Informe de seguimiento del proyecto",
] + ["Por medio de la presente remito el informe de seguimiento del mes."] * 18


def _pagina_texto(alto=2200, ancho=1700) -> np.ndarray:
    """Imagen de una pagina con texto real (como un escaneo limpio a 200 dpi)."""
    lienzo = Image.new("L", (ancho, alto), 255)
    dibujo = ImageDraw.Draw(lienzo)
    fuente = ImageFont.truetype("arial.ttf", 36)
    for i, linea in enumerate(LINEAS_OFICIO):
        dibujo.text((120, 150 + i * 70), linea, font=fuente, fill=0)
    return np.array(lienzo)


def _girar(imagen: np.ndarray, grados: float) -> np.ndarray:
    alto, ancho = imagen.shape[:2]
    m = cv2.getRotationMatrix2D((ancho / 2, alto / 2), grados, 1.0)
    return cv2.warpAffine(imagen, m, (ancho, alto), borderValue=255)


# ------------------------- Nombres de archivo -------------------------

def test_sanea_caracteres_invalidos_windows():
    assert sanearNombre('oficio: 01/2020 "especial".') == "oficio_ 01_2020 _especial_"
    assert sanearNombre("") == "sin_nombre"
    assert sanearNombre("CON") == "_CON"
    assert sanearNombre("nul.pdf") == "_nul.pdf"
    assert len(sanearNombre("x" * 500)) == 100


def test_nombre_unico_no_sobrescribe(tmp_path: Path):
    ruta = nombreUnico(tmp_path, "oficio", ".pdf")
    assert ruta.name == "oficio.pdf"
    ruta.write_bytes(b"")
    ruta2 = nombreUnico(tmp_path, "oficio", ".pdf")
    assert ruta2.name == "oficio_(2).pdf"


def test_nombre_unico_controla_longitud_de_ruta(tmp_path: Path):
    profunda = tmp_path / ("c" * max(1, 190 - len(str(tmp_path))))
    ruta = nombreUnico(profunda, "x" * 300, ".pdf", max_ruta=240)
    assert len(str(ruta)) <= 240
    assert ruta.name.startswith("xxxxxxxxxx")


# ------------------------- Preprocesado -------------------------

@pytest.mark.parametrize("grados", [3.0, -2.0, 0.7, -6.5])
def test_deskew_endereza_en_el_sentido_correcto(grados):
    inclinada = _girar(_pagina_texto(), grados)
    angulo = preprocesado.medirInclinacion(inclinada)
    assert abs(angulo + grados) < 0.3  # mide el giro contrario
    corregida = preprocesado.corregirDeskew(inclinada, angulo)
    assert abs(preprocesado.medirInclinacion(corregida)) < 0.3


def test_deskew_pagina_recta_no_se_toca():
    assert preprocesado.medirInclinacion(_pagina_texto()) == 0.0


def test_deskew_pagina_en_blanco():
    assert preprocesado.medirInclinacion(np.full((800, 600), 255, np.uint8)) == 0.0


def test_deskew_funciona_en_color():
    gris = _girar(_pagina_texto(), 2.0)
    color = np.dstack([gris] * 3)
    corregida = preprocesado.corregirDeskew(color, -2.0)
    assert corregida.shape == color.shape
    assert corregida[0, 0].tolist() == [255, 255, 255]


def test_binarizacion_mantiene_estructura():
    imagen = _pagina_texto()
    binaria = preprocesado.binarizacionAdaptativa(imagen)
    oscuros_antes = int((imagen < 128).sum())
    oscuros_despues = int((binaria < 128).sum())
    assert 0.5 * oscuros_antes < oscuros_despues < 1.8 * oscuros_antes


def test_rasterizar_gris_y_color():
    doc = fitz.open()
    pagina = doc.new_page(width=100, height=50)
    pagina.insert_text((10, 30), "Hola", fontsize=12)
    gris = preprocesado.rasterizarPagina(pagina, 300)
    assert gris.ndim == 2 and gris.dtype == np.uint8
    # 100 pt x 50 pt a 300 dpi son ~417 x 208 pixeles
    assert abs(gris.shape[0] - 50 * 300 / 72) <= 2
    assert abs(gris.shape[1] - 100 * 300 / 72) <= 2
    color = preprocesado.rasterizarPagina(pagina, 300, color=True)
    assert color.shape == gris.shape + (3,)


# ------------------------- Integracion con Tesseract -------------------------

@requiere_tesseract
def test_ocr_integracion_texto_castellano():
    from config.cargador import cargarConfig
    from ocr.motor_ocr import MotorOCR

    motor = MotorOCR(cargarConfig())
    resultado = motor.ocrMejorConfirmado(_pagina_texto())
    assert "GADMI-DPL-2020-0123" in resultado.texto
    assert "Ibarra, 15 de marzo de 2020" in resultado.texto
    assert resultado.confianza_media >= 80.0
    assert resultado.palabras and {"left", "top", "width", "height"} <= set(resultado.palabras[0])


@requiere_tesseract
@pytest.mark.parametrize("giro", [cv2.ROTATE_90_CLOCKWISE, cv2.ROTATE_90_COUNTERCLOCKWISE,
                                  cv2.ROTATE_180])
def test_osd_endereza_paginas_giradas(giro):
    from config.cargador import cargarConfig
    from ocr.motor_ocr import MotorOCR

    MotorOCR(cargarConfig())  # configura la ruta de tesseract portable
    girada = cv2.rotate(_pagina_texto(), giro)
    enderezada, rot = preprocesado.corregirRotacionOSD(girada)
    assert rot in (90, 180, 270)
    assert enderezada.shape == _pagina_texto().shape
    texto = MotorOCR(cargarConfig()).ocrPagina(enderezada).texto
    assert "Ibarra" in texto


@requiere_tesseract
def test_pdf_de_salida_buscable_y_a_escala(tmp_path: Path):
    """La imagen debe ocupar exactamente la pagina y Ctrl+F debe encontrar
    las palabras en su posicion (antes la imagen salia 4 veces mas grande)."""
    from config.cargador import cargarConfig
    from ocr.procesador import procesarDocumento
    import logging

    # PDF "escaneado": solo imagen, sin texto
    escaneo = tmp_path / "escaneo.pdf"
    doc = fitz.open()
    pagina = doc.new_page(width=612, height=792)
    buf = __import__("io").BytesIO()
    Image.fromarray(_girar(_pagina_texto(), 1.5)).save(buf, format="PNG")
    pagina.insert_image(pagina.rect, stream=buf.getvalue())
    doc.save(escaneo)
    doc.close()
    original = escaneo.read_bytes()

    destino = tmp_path / "salida.pdf"
    resultados = procesarDocumento(escaneo, destino, cargarConfig(), logging.getLogger("prueba"))
    assert escaneo.read_bytes() == original  # el original no se toca
    assert resultados[0].fuente == "ocr"
    assert abs(resultados[0].inclinacion_corregida + 1.5) < 0.3

    salida = fitz.open(destino)
    p = salida[0]
    rects = p.get_image_rects(p.get_images()[0][0])
    assert abs(rects[0].width - p.rect.width) < 1 and abs(rects[0].height - p.rect.height) < 1
    encontrados = p.search_for("Ibarra")
    assert encontrados, "Ctrl+F no encuentra el texto"
    # 'Ibarra' esta en la segunda linea, a la izquierda de la pagina
    r = encontrados[0]
    assert r.x0 < p.rect.width * 0.3 and r.y0 < p.rect.height * 0.2
    salida.close()


@requiere_tesseract
def test_pagina_con_texto_digital_se_copia_intacta(tmp_path: Path):
    from config.cargador import cargarConfig
    from ocr.procesador import procesarDocumento
    import logging

    origen = tmp_path / "digital.pdf"
    doc = fitz.open()
    pagina = doc.new_page()
    pagina.insert_text((72, 72), "OFICIO NRO. GADMI-DPL-2020-0123-O Ibarra, 15 de marzo de 2020")
    doc.save(origen)
    doc.close()
    resultados = procesarDocumento(origen, tmp_path / "s.pdf", cargarConfig(),
                                   logging.getLogger("prueba"))
    assert resultados[0].fuente == "texto_digital"
    assert "GADMI-DPL-2020-0123-O" in resultados[0].texto
