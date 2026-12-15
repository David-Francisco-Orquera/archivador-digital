"""La entrega no espera el OCR: usa lo ya leído y deja los escaneados para leerlos de fondo
(David 2026-12-15)."""
import os
from pathlib import Path

import fitz
import pytest

from pruebas.test_entrega import _docx, _pdf


def _escaneado(ruta: Path, hojas: int = 2):
    """PDF sin texto (como un escaneo que nunca pasó por OCR)."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for _ in range(hojas):
        p = d.new_page()
        p.draw_rect(fitz.Rect(72, 72, 300, 200), color=(0, 0, 0), fill=(0, 0, 0))
    d.save(ruta)
    return ruta


def test_texto_paginas_sin_ocr_anota_las_que_faltan(tmp_path):
    from salida.escaneado import CacheOcr, textoPaginas
    pdf = _escaneado(tmp_path / "escaneo.pdf", 3)
    faltan: list = []
    t = textoPaginas(pdf, {}, CacheOcr(None), sin_ocr=True, faltan=faltan,
                     escribir_original=False)
    assert faltan == [0, 1, 2] and all(x == ("", 0.0) for x in t)


def test_pdfs_para_fondo_primero_los_pendientes(tmp_path):
    from salida.ocr_fondo import pdfsParaFondo
    a = _escaneado(tmp_path / "c" / "a.pdf", 1)
    b = _escaneado(tmp_path / "c" / "b.pdf", 5)
    otro = tmp_path / "c" / "sub" / "otro.pdf"
    _pdf(otro, texto="ya tiene texto")
    _escaneado(tmp_path / "c" / "ENTREGA" / "copia.pdf", 1)
    lista = pdfsParaFondo({a: 1, b: 5}, [tmp_path / "c"], excluir=[tmp_path / "c" / "ENTREGA"])
    assert lista[:2] == [b, a]                      # más hojas pendientes primero
    assert otro.name in [p.name for p in lista[2:]]
    assert "copia.pdf" not in [p.name for p in lista]   # la carpeta de entrega no se lee


def test_entrega_sin_esperar_ocr_sigue_y_avisa(tmp_path):
    from salida.entrega import crearEntrega
    origen = tmp_path / "convenio"
    _pdf(origen / "2019-10-26_Acta_de_asamblea.pdf", texto="acta")
    _escaneado(origen / "escaneos" / "documentos_varios.pdf", 2)
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Acta asamblea", "26/10/2019", "2019-10-26_Acta_de_asamblea.pdf", ""],
                ["2", "Informe técnico de avance", "01/01/2021", "informe_tecnico_avance.pdf", ""]])
    r = crearEntrega(idx, [origen], tmp_path / "ENTREGA", esperar_ocr=False)
    # lo que se tuvo que abrir y no tenía texto queda para leer de fondo (sin pasar OCR ahora)
    assert r["sin_leer"] and all(n >= 1 for n in r["sin_leer"].values())
    assert all(Path(x).suffix.lower() == ".pdf" for x in r["sin_leer"])
    obs = " ".join(x.observacion for x in r["resultados"])
    assert "OCR pendiente" in obs


def test_pantalla_entrega_tiene_la_opcion_de_ocr(tmp_path, monkeypatch):
    pytest.importorskip("PySide6")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    import gui.entrega as ge
    guardado = {}
    monkeypatch.setattr(ge, "leer_json", lambda n: dict(guardado))
    monkeypatch.setattr(ge, "guardar_json", lambda n, d: guardado.update(d))
    app = QApplication.instance() or QApplication([])
    w = ge.PantallaEntrega()
    assert w.c_ocr.count() == 3 and w.c_ocr.currentIndex() == 0
    w.c_ocr.setCurrentIndex(1)
    assert guardado["ocr"] == 1
    assert not w.fondoOcupado()
    w.detenerFondo()          # sin lectura de fondo: no pasa nada
