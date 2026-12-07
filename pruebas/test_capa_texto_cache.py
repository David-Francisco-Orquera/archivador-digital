"""La copia de la entrega queda con el OCR guardado como texto invisible (salida/capa_texto_cache.py)."""
from __future__ import annotations

import pymupdf as fitz

from salida.capa_texto_cache import agregarCapa
from salida.escaneado import huellaPagina


def _pdfImagen(ruta, n):
    """PDF con hojas que son solo imagen (como un escaneo)."""
    d = fitz.open()
    for i in range(n):
        pg = d.new_page()
        pix = fitz.Pixmap(fitz.csGRAY, fitz.IRect(0, 0, 60, 80), False)
        pix.set_rect(pix.irect, (255 - 20 * i,))
        pg.insert_image(pg.rect, pixmap=pix)
    d.save(str(ruta))
    d.close()


class _Cache(dict):
    def get(self, k):
        return dict.get(self, k)


def test_capa_desde_cache_en_hojas_extraidas(tmp_path):
    origen = tmp_path / "expediente.pdf"
    _pdfImagen(origen, 4)
    cache = _Cache()
    with fitz.open(str(origen)) as d:
        for i in range(4):
            cache[huellaPagina(d, i)] = {"t": f"MEMORANDO Nro. PCIS-2020-0{i}-M\nIbarra, hoja {i}", "c": 90}
    copia = tmp_path / "copia.pdf"
    with fitz.open(str(origen)) as src:
        nuevo = fitz.open()
        nuevo.insert_pdf(src, from_page=2, to_page=3)
        nuevo.save(str(copia))
        nuevo.close()
    assert agregarCapa(copia, origen, [2, 3], cache) == 2
    with fitz.open(str(copia)) as d:
        assert "PCIS-2020-02-M" in d[0].get_text() and "PCIS-2020-03-M" in d[1].get_text()
        assert d[0].search_for("Ibarra")     # Ctrl+F lo encuentra
    # el original no se toca
    with fitz.open(str(origen)) as d:
        assert not d[0].get_text().strip()


def test_sin_ocr_guardado_no_cambia_nada(tmp_path):
    origen = tmp_path / "a.pdf"
    _pdfImagen(origen, 1)
    antes = origen.read_bytes()
    assert agregarCapa(origen, origen, None, _Cache()) == 0
    assert origen.read_bytes() == antes


def test_lo_leido_en_la_corrida_tambien_sirve(tmp_path):
    origen = tmp_path / "b.pdf"
    _pdfImagen(origen, 2)
    copia = tmp_path / "b_copia.pdf"
    copia.write_bytes(origen.read_bytes())
    assert agregarCapa(copia, origen, None, None, leidas=[("Oficio 062-2021", 80.0), ("", 0.0)]) == 1
