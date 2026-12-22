"""PDF dañados, vacíos o con clave: la entrega los avisa (revisión 2026-12-22, error 5).
Antes: se contaban como revisados y la entrega podía decir «ÍNDICE COMPLETO» sin mencionarlos."""
from __future__ import annotations

import pymupdf as fitz

from pruebas.test_entrega import _docx, _pdf
from salida.entrega import crearEntrega, pdfsIlegibles


def _carpeta(tmp_path):
    c = tmp_path / "convenio"
    _pdf(c / "2019-10-26_Acta_de_asamblea.pdf", texto="acta")
    (c / "dañado.pdf").write_bytes(b"%PDF-1.4\n esto no es un pdf")
    (c / "vacío.pdf").write_bytes(b"")
    d = fitz.open()
    d.new_page().insert_text((72, 72), "secreto")
    d.save(str(c / "con clave.pdf"), encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="1234", owner_pw="1234")
    d.close()
    return c


def test_detecta_los_tres(tmp_path):
    c = _carpeta(tmp_path)
    malos = {p.name: motivo for p, motivo in pdfsIlegibles(sorted(c.iterdir()))}
    assert set(malos) == {"dañado.pdf", "vacío.pdf", "con clave.pdf"}
    assert "clave" in malos["con clave.pdf"] and "vacío" in malos["vacío.pdf"]


def test_la_entrega_los_avisa(tmp_path):
    c = _carpeta(tmp_path)
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Acta asamblea", "26/10/2019", "2019-10-26_Acta_de_asamblea.pdf", "Adjunto"]])
    r = crearEntrega(idx, [c], tmp_path / "ENTREGA")
    aviso = r["resumen"]["PDF que no se pudieron leer"]
    assert "dañado.pdf" in aviso and "vacío.pdf" in aviso and "con clave.pdf" in aviso
    assert "no se pudieron leer" in r["resumen"]["Estado del índice"]
