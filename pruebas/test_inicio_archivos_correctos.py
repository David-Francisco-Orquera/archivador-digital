"""Inicio debe elegir el índice en Word y no marcar pasos que no se hicieron (revisión 2026-12-22,
error 3). Antes: tomaba el Excel «…_INDICE_DOCUMENTOS_RESPALDO_revision.xlsx» como índice (era el
más nuevo) y por ese mismo Excel daba por hecho «Revisar escaneado»."""
from __future__ import annotations

import os
import time

from salida.estado_convenio import buscarArchivo, estadoConvenio


def _tocar(ruta, segundos_despues=0.0):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_bytes(b"x")
    t = time.time() + segundos_despues
    os.utime(ruta, (t, t))


def test_indice_word_aunque_el_excel_sea_mas_nuevo(tmp_path):
    c = tmp_path / "89-PSM-2022_LA_CAROLINA"
    _tocar(c / "09_INFORME_CIERRE" / "89-PSM-2022_INDICE_DOCUMENTOS_RESPALDO.docx")
    _tocar(c / "09_INFORME_CIERRE" / "89-PSM-2022_INDICE_DOCUMENTOS_RESPALDO_revision.xlsx", 5)
    e = estadoConvenio(c)
    assert buscarArchivo(e, "indice").endswith("_INDICE_DOCUMENTOS_RESPALDO.docx")
    assert not next(p for p in e.pasos if p.clave == "escaneado").hecho


def test_indice_word_mas_nuevo_de_varios(tmp_path):
    c = tmp_path / "89-PSM-2022_LA_CAROLINA"
    _tocar(c / "89-PSM-2022_INDICE_DOCUMENTOS_RESPALDO.docx")
    _tocar(c / "89-PSM-2022_INDICE_DOCUMENTOS_RESPALDO_2.docx", 3)
    _tocar(c / "89-PSM-2022_INDICE_DOCUMENTOS_RESPALDO_2_revision.xlsx", 6)
    assert buscarArchivo(estadoConvenio(c), "indice").endswith("_RESPALDO_2.docx")


def test_indice_solo_excel_hecho_a_mano(tmp_path):
    """Si solo hay un índice en Excel (no el de revisión), se usa ese."""
    c = tmp_path / "89-PSM-2022_LA_CAROLINA"
    _tocar(c / "89-PSM-2022_INDICE_DOCUMENTOS.xlsx")
    assert buscarArchivo(estadoConvenio(c), "indice").endswith("_INDICE_DOCUMENTOS.xlsx")


def test_escaneado_si_se_hizo(tmp_path):
    c = tmp_path / "89-PSM-2022_LA_CAROLINA"
    _tocar(c / "ESCANEADO ENTREGA_REVISION.xlsx")
    assert next(p for p in estadoConvenio(c).pasos if p.clave == "escaneado").hecho
