"""Al actualizar la carpeta de entrega no se pierde un PDF que el usuario cambió a mano
(revisión 2026-12-22, error 4). Antes: el archivo numerado cambiado a mano se reemplazaba con
os.replace y no quedaba en ningún lado."""
from __future__ import annotations

import hashlib
from pathlib import Path

import pymupdf as fitz

from pruebas.test_entrega import _docx, _pdf
from salida.actualizar_carpeta import sincronizar
from salida.entrega import crearEntrega, esArchivoDeEntrega


def _md5(p: Path) -> str:
    return hashlib.md5(p.read_bytes()).hexdigest()


def test_pdf_cambiado_a_mano_no_se_pierde(tmp_path, monkeypatch):
    # en un disco fijo de Windows va a la Papelera; aquí se fuerza _REEMPLAZADOS_ para verlo
    from herramientas import repetidos_motor
    monkeypatch.setattr(repetidos_motor, "tiene_papelera", lambda ruta: False)
    origen = tmp_path / "convenio"
    _pdf(origen / "2019-10-26_Acta_de_asamblea.pdf", texto="acta")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Acta asamblea", "26/10/2019", "2019-10-26_Acta_de_asamblea.pdf", "Adjunto"]])
    destino = tmp_path / "ENTREGA_999"
    crearEntrega(idx, [origen], destino)
    hecho = next(p for p in destino.iterdir() if p.name.startswith("01 - "))
    # el usuario pone encima un escaneo mejor con el mismo nombre
    d = fitz.open()
    d.new_page().insert_text((72, 72), "VERSION CORREGIDA A MANO")
    d.save(str(hecho))
    d.close()
    suyo = _md5(hecho)
    r = crearEntrega(idx, [origen], destino)
    guardados = [p for p in tmp_path.rglob("*.pdf") if _md5(p) == suyo]
    assert guardados, "la versión cambiada a mano se perdió"
    assert "a mano" in r["resumen"].get("Carpeta existente", ""), r["resumen"]


def test_lo_que_hizo_el_programa_se_reemplaza_sin_guardar_copias(tmp_path):
    """Un archivo que el programa dejó y nadie tocó se reemplaza como antes (sin llenar la
    Papelera de copias)."""
    nueva, destino = tmp_path / "nueva", tmp_path / "ENTREGA"
    nueva.mkdir()
    (nueva / "01 - 26 oct 2019 - Acta.pdf").write_bytes(b"version 1")
    r1 = sincronizar(nueva, destino, esArchivoDeEntrega, conocidos=None)   # primera vez
    conocidos = r1["entregados"]
    nueva.mkdir()
    (nueva / "01 - 26 oct 2019 - Acta.pdf").write_bytes(b"version 2")
    r2 = sincronizar(nueva, destino, esArchivoDeEntrega, conocidos=conocidos)
    assert r2["cambiados"] == 1 and not r2["a_mano"]
    assert not (tmp_path / "_REEMPLAZADOS_ENTREGA").exists()
    assert (destino / "01 - 26 oct 2019 - Acta.pdf").read_bytes() == b"version 2"
