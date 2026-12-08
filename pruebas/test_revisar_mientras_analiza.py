"""Revisar mientras el lote se analiza y retomar al día siguiente (pedido de David 2026-12-08)."""
from __future__ import annotations

import json
import logging
from pathlib import Path

import pytest

from config.cargador import cargarConfig
from pruebas.test_fase4 import PAGINAS, _pdf
from salida import revision as rv
from salida.lote import procesarLote
from salida.revision import LoteRevision


@pytest.fixture
def config(tmp_path):
    c = cargarConfig()
    c["salida"] = dict(c.get("salida", {}), carpeta=str(tmp_path / "salida"))
    return c


def _leer(carpeta: Path) -> dict:
    return json.loads((carpeta / "lote.json").read_text(encoding="utf-8"))


def test_se_revisa_antes_de_que_termine_el_lote(tmp_path, config):
    a = _pdf(tmp_path / "a.pdf", PAGINAS)
    b = _pdf(tmp_path / "b.pdf", [PAGINAS[3].replace("00732", "00999")])
    c = _pdf(tmp_path / "c.pdf", [PAGINAS[1].replace("00098", "00555")])
    vistos: dict = {}

    def progreso(ev):
        carpeta = Path(ev["carpeta"])
        if ev["n_archivo"] == 1 and ev["estado"] == "procesando" and "inicio" not in vistos:
            vistos["inicio"] = _leer(carpeta)          # ya existe desde el principio
        if ev["n_archivo"] == 1 and ev["estado"] != "procesando":
            # termina el 1.er PDF: el lote sigue, pero ya se puede revisar
            lote = LoteRevision(carpeta)
            vistos["lote"] = lote
            assert lote.enCurso and len(lote.documentos) == 3
            assert lote.conteo()["pdf_listos"] == 1 and lote.conteo()["pdf_total"] == 3
            d = next(x for x in lote.documentos if x["estado"] == "pendiente")
            lote.corregir(d["id"], "Informe", "INF-001", "2021-05-02")
            vistos["corregido"] = d["id"]
        if ev["n_archivo"] == 2 and ev["estado"] != "procesando":
            lote = vistos["lote"]
            assert lote.recargar() == 1                  # llegó el documento del 2.º PDF
            assert len(lote.documentos) == 4
            # una corrección hecha ahora tampoco borra nada del análisis
            lote.corregir(lote.documentos[-1]["id"], "Memorando", "IMI-OC-2021-00999-M", "2021-04-14")

    r = procesarLote([a, b, c], config, nombre_lote="en vivo", log=logging.getLogger("tv"),
                     progreso=progreso)
    assert vistos["inicio"]["en_curso"] is True and vistos["inicio"]["documentos"] == []
    datos = _leer(r["carpeta"])
    assert datos["en_curso"] is False
    assert len(datos["documentos"]) == 5                  # nada se perdió (3 + 1 + 1)
    revisados = [d for d in datos["documentos"] if d["estado"] == "revisado"]
    assert {d["numero"] for d in revisados} == {"INF-001", "IMI-OC-2021-00999-M"}
    assert (r["carpeta"] / "documentos" / "2021-05-02_Informe_INF-001.pdf").exists()
    assert datos["resumen"]["Documentos revisados"] == 2
    assert len({d["id"] for d in datos["documentos"]}) == 5
    # y la pantalla ve el final sin perder lo suyo
    lote = vistos["lote"]
    lote.recargar()
    assert not lote.enCurso and len(lote.documentos) == 5


def test_siguiente_sin_revisar_y_conteo(tmp_path, config):
    r = procesarLote([_pdf(tmp_path / "a.pdf", PAGINAS)], config, nombre_lote="s",
                     log=logging.getLogger("tv"))
    lote = LoteRevision(r["carpeta"])
    ids = [d["id"] for d in lote.documentos]
    assert lote.conteo()["revisados"] == 0
    lote.corregir(ids[0], "Otro", "", "")
    assert lote.siguienteSinRevisar(ids[0]) == ids[1]
    assert lote.siguienteSinRevisar(ids[2]) == ids[1]          # vuelve al principio
    assert lote.siguienteSinRevisar(None, solo_dudas=True) is None or \
        lote.doc(lote.siguienteSinRevisar(None, solo_dudas=True))["estado"] == "pendiente"
    for i in ids[1:]:
        lote.corregir(i, "Otro", "", "")
    assert lote.siguienteSinRevisar(ids[0]) is None
    assert lote.conteo()["revisados"] == 3


def test_recuerda_donde_me_quede(tmp_path, config):
    r = procesarLote([_pdf(tmp_path / "a.pdf", PAGINAS)], config, nombre_lote="dia1",
                     log=logging.getLogger("tv"))
    ruta = tmp_path / "datos" / "revision_reciente.json"
    assert rv.posicionGuardada(ruta=ruta) == (None, None)
    lote = LoteRevision(r["carpeta"])
    rv.guardarPosicion(r["carpeta"], lote.documentos[1]["id"], ruta=ruta)
    # "al día siguiente": se abre de nuevo el programa
    carpeta, doc_id = rv.posicionGuardada(ruta=ruta)
    assert carpeta == r["carpeta"] and doc_id == lote.documentos[1]["id"]
    assert rv.posicionGuardada(r["carpeta"], ruta=ruta)[1] == doc_id
    # si el lote se borró, no se ofrece
    import shutil
    shutil.rmtree(r["carpeta"])
    assert rv.posicionGuardada(ruta=ruta) == (None, None)


def test_lote_viejo_sin_ids_sigue_funcionando(tmp_path, config):
    r = procesarLote([_pdf(tmp_path / "a.pdf", PAGINAS)], config, nombre_lote="viejo",
                     log=logging.getLogger("tv"))
    datos = _leer(r["carpeta"])
    for d in datos["documentos"]:
        d.pop("id")
    datos.pop("en_curso")
    (r["carpeta"] / "lote.json").write_text(json.dumps(datos), encoding="utf-8")
    lote = LoteRevision(r["carpeta"])
    lote.corregir(lote.documentos[0]["id"], "Acta", "1", "")
    assert len(_leer(r["carpeta"])["documentos"]) == 3          # no se duplica nada
    assert not lote.enCurso
