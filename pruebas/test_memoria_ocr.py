"""OCR una sola vez: memoria única por huella + texto invisible dentro del PDF original."""
from __future__ import annotations

import io
import json
import os
import shutil

import numpy as np
import pymupdf as fitz
import pytest
from PIL import Image

from ocr import memoria_ocr
from salida import escaneado

TEXTO = "MEMORANDO Nro. IMI-OC-2021-00254-M\nIbarra, 28 de abril de 2021\nAsunto: pago de planillas"


@pytest.fixture(autouse=True)
def _activar(monkeypatch):
    monkeypatch.delenv("ARCHIVADOR_PRUEBAS_SIN_OCR_EN_ORIGINAL", raising=False)


def _png() -> bytes:
    a = np.full((400, 300), 255, np.uint8)
    a[50:120, 30:270] = 0
    a[200:230, 30:200] = 0
    b = io.BytesIO()
    Image.fromarray(a).save(b, format="PNG")
    return b.getvalue()


def _escaneado(ruta, hojas=2, con_texto=()):
    doc = fitz.open()
    png = _png()
    for i in range(hojas):
        p = doc.new_page(width=300, height=400)
        p.insert_image(p.rect, stream=png)
        if i in con_texto:
            p.insert_text((20, 300), "Texto digital que ya tenia esta hoja del documento", fontsize=8)
    doc.save(str(ruta))
    doc.close()
    os.utime(ruta, (1_600_000_000, 1_600_000_000))
    return ruta


def _texto(ruta, i):
    with fitz.open(str(ruta)) as d:
        return d[i].get_text("text")


def test_guarda_texto_dentro_del_original(tmp_path):
    pdf = _escaneado(tmp_path / "oficio.pdf")
    n = memoria_ocr.guardarEnOriginal(pdf, {0: (TEXTO, 91.0), 1: (TEXTO, 88.0)})
    assert n == 2
    assert "IMI-OC-2021-00254-M" in _texto(pdf, 0)
    with fitz.open(str(pdf)) as d:
        assert d.page_count == 2
        assert memoria_ocr.tieneMarca(d)
    assert int(pdf.stat().st_mtime) == 1_600_000_000          # misma fecha
    assert not list(tmp_path.glob("*.~ocr.pdf"))              # sin temporales ni copias
    assert sorted(p.name for p in tmp_path.iterdir()) == ["oficio.pdf"]


def test_no_toca_hojas_con_texto_ni_pdf_con_clave(tmp_path):
    pdf = _escaneado(tmp_path / "a.pdf", con_texto=(0,))
    antes = _texto(pdf, 0)
    assert memoria_ocr.guardarEnOriginal(pdf, {0: (TEXTO, 90.0)}) == 0
    assert _texto(pdf, 0) == antes

    pdf2 = _escaneado(tmp_path / "b.pdf")
    with fitz.open(str(pdf2)) as d:
        d.save(str(tmp_path / "c.pdf"), encryption=fitz.PDF_ENCRYPT_AES_256,
               owner_pw="x", user_pw="x")
    bytes_antes = (tmp_path / "c.pdf").read_bytes()
    assert memoria_ocr.guardarEnOriginal(tmp_path / "c.pdf", {0: (TEXTO, 90.0)}) == 0
    assert (tmp_path / "c.pdf").read_bytes() == bytes_antes


def test_apagado_en_config(tmp_path):
    pdf = _escaneado(tmp_path / "a.pdf")
    assert memoria_ocr.guardarEnOriginal(pdf, {0: (TEXTO, 90.0)}, config={"ocr_dentro_del_pdf": False}) == 0
    assert _texto(pdf, 0).strip() == ""


def test_texto_paginas_ocr_una_sola_vez_aunque_se_mueva(tmp_path, monkeypatch):
    llamadas = []

    def falso_ocr(img, config, motor):
        llamadas.append(1)
        return TEXTO, 90.0

    monkeypatch.setattr(escaneado, "_ocrImagen", falso_ocr)
    monkeypatch.setattr("ocr.motor_ocr.MotorOCR", lambda config: None)
    cache = escaneado.CacheOcr(tmp_path / "cache_ocr.json")
    pdf = _escaneado(tmp_path / "expediente.pdf", hojas=3)
    r = escaneado.textoPaginas(pdf, {}, cache)
    assert len(llamadas) == 3 and all("00254" in t for t, _ in r)
    # el original ya quedó con texto: en otra carpeta y con otro nombre no se vuelve a leer
    otra = tmp_path / "otra"
    otra.mkdir()
    movido = shutil.move(str(pdf), str(otra / "renombrado.pdf"))
    r2 = escaneado.textoPaginas(movido, {}, escaneado.CacheOcr(None))
    assert len(llamadas) == 3
    assert all("00254" in t for t, _ in r2)


def test_original_bloqueado_queda_en_memoria(tmp_path, monkeypatch):
    """Si no se puede escribir el PDF (abierto, sin permiso), la memoria igual evita el OCR."""
    llamadas = []
    monkeypatch.setattr(escaneado, "_ocrImagen", lambda i, c, m: (llamadas.append(1), (TEXTO, 90.0))[1])
    monkeypatch.setattr("ocr.motor_ocr.MotorOCR", lambda config: None)
    monkeypatch.setattr(memoria_ocr, "guardarEnOriginal", lambda *a, **k: 0)
    cache = escaneado.CacheOcr(tmp_path / "cache_ocr.json")
    pdf = _escaneado(tmp_path / "x.pdf", hojas=2)
    escaneado.textoPaginas(pdf, {}, cache)
    copia = shutil.copy(pdf, tmp_path / "copia.pdf")
    escaneado.textoPaginas(copia, {}, escaneado.CacheOcr(tmp_path / "cache_ocr.json"))
    assert len(llamadas) == 2


def test_memoria_unica_junta_las_viejas(tmp_path):
    (tmp_path / "cache_ocr_paquete.json").write_text(json.dumps({"a": {"t": "uno", "c": 90}}))
    (tmp_path / "cache_ocr_escaneado.json").write_text(json.dumps({"b": {"t": "dos", "c": 80}}))
    ruta = memoria_ocr.rutaCache(tmp_path)
    assert ruta.name == "cache_ocr.json"
    datos = json.loads(ruta.read_text())
    assert set(datos) == {"a", "b"}
    assert not (tmp_path / "cache_ocr_paquete.json").exists()
    assert not (tmp_path / "cache_ocr_escaneado.json").exists()


def test_pantalla1_confia_en_texto_guardado(tmp_path):
    """Pantalla 1 (procesador completo) no rehace el OCR de lo que este programa ya dejó."""
    from ocr.procesador import procesarPagina
    pdf = _escaneado(tmp_path / "a.pdf", hojas=1)
    memoria_ocr.guardarEnOriginal(pdf, {0: (TEXTO, 55.0)})

    class Gen:
        def __init__(self):
            self.copiadas = []

        def agregarPaginaOriginal(self, doc, i):
            self.copiadas.append(i)

    class SinMotor:
        def __getattr__(self, n):
            raise AssertionError("no debía pasar OCR")

    g = Gen()
    with fitz.open(str(pdf)) as d:
        r = procesarPagina(d[0], 0, {"confianza_minima_pagina": 60}, SinMotor(), g, d)
    assert g.copiadas == [0]
    assert r.fuente == "ocr" and r.variante == "ocr_guardado" and "00254" in r.texto


def _distintas(ruta, hojas):
    """Escaneado con hojas DISTINTAS (hojas iguales tienen la misma huella y se leen una vez)."""
    doc = fitz.open()
    for i in range(hojas):
        a = np.full((400, 300), 255, np.uint8)
        a[50 + 20 * i:120 + 20 * i, 30:270] = 0
        b = io.BytesIO()
        Image.fromarray(a).save(b, format="PNG")
        p = doc.new_page(width=300, height=400)
        p.insert_image(p.rect, stream=b.getvalue())
    doc.save(str(ruta))
    doc.close()
    return ruta


def _ocrFalso(monkeypatch, llamadas):
    """Reemplaza Tesseract en el procesador completo (pantalla «Separar y nombrar»)."""
    from ocr import procesador

    class Res:
        texto = TEXTO
        confianza_media = 90.0
        palabras = []
        psm_usado = 3
        variante = "principal"
        reintento = False

    class Motor:
        def __init__(self, config):
            pass

        def ocrMejorConfirmado(self, *a, **k):
            llamadas.append(1)
            return Res()

        def ocrPagina(self, *a, **k):
            return Res()

    monkeypatch.setattr(procesador, "MotorOCR", Motor)
    monkeypatch.setattr(procesador.preprocesado, "detectarRotacionOSD", lambda g: 0)


def test_pantalla1_original_bloqueado_no_repite_ocr(tmp_path, monkeypatch):
    """Si el PDF no se pudo escribir (abierto, firmado, solo lectura), la 2.ª vez usa la memoria."""
    import logging
    from ocr.procesador import procesarDocumento
    llamadas: list = []
    _ocrFalso(monkeypatch, llamadas)
    monkeypatch.setattr(memoria_ocr, "guardarEnOriginal", lambda *a, **k: 0)
    pdf = _distintas(tmp_path / "a.pdf", 2)
    ruta = tmp_path / "datos" / "cache_ocr.json"
    log = logging.getLogger("prueba")
    procesarDocumento(pdf, tmp_path / "s1.pdf", {}, log, cache=escaneado.CacheOcr(ruta))
    assert len(llamadas) == 2 and ruta.exists()
    r = procesarDocumento(pdf, tmp_path / "s2.pdf", {}, log, cache=escaneado.CacheOcr(ruta))
    assert len(llamadas) == 2                                   # no se volvió a leer
    assert all(x.variante == "ocr_memoria" and "00254" in x.texto for x in r)
    assert "00254" in _texto(tmp_path / "s2.pdf", 0)            # el PDF de trabajo es buscable


def test_pantalla1_cancelado_a_medias_guarda_lo_leido(tmp_path, monkeypatch):
    import logging
    from ocr.procesador import CanceladoPorUsuario, procesarDocumento
    llamadas: list = []
    _ocrFalso(monkeypatch, llamadas)
    pdf = _distintas(tmp_path / "a.pdf", 3)
    ruta = tmp_path / "datos" / "cache_ocr.json"
    with pytest.raises(CanceladoPorUsuario):
        procesarDocumento(pdf, tmp_path / "s1.pdf", {}, logging.getLogger("p"),
                          cancelado=lambda: len(llamadas) >= 2, cache=escaneado.CacheOcr(ruta))
    assert len(json.loads(ruta.read_text(encoding="utf-8"))) == 2
    procesarDocumento(pdf, tmp_path / "s2.pdf", {}, logging.getLogger("p"),
                      cache=escaneado.CacheOcr(ruta))
    assert len(llamadas) == 3                                   # solo la hoja que faltaba
