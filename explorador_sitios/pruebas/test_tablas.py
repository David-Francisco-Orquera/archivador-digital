"""Buscadores con tabla larga (ScriptCase) dentro de un marco, con un sitio FICTICIO en 127.0.0.1."""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402


@pytest.fixture()
def sitio(tmp_path, monkeypatch):
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(tmp_path / "trabajo"))
    from piezas import rutas, scriptcase_prueba
    rutas.NOMBRE = "Explorador de sitios"
    srv, base = scriptcase_prueba.arrancar()
    yield base, scriptcase_prueba
    srv.shutdown()
    srv.server_close()


def test_con_solo_el_link_baja_todas_las_filas(sitio):
    from app import nucleo
    base, fake = sitio
    r = nucleo.explorar(None, nucleo.Ajustes(base + "/site/consulta/", espera=0), False)
    assert not r.get("error")
    listados = sorted(p.name for p in (r["carpeta"] / "listados").glob("*.xlsx"))
    assert len(listados) == 2
    idx = nucleo.Indice(r["carpeta"])
    try:
        l = {x["app"].rstrip("/").rsplit("/", 1)[-1]: x for x in idx.listados()}
        assert l["search_ad_convenio_lectura"]["guardadas"] == 1203 == l["search_ad_convenio_lectura"]["total"]
        assert l["search_ad_contrato_lectura"]["guardadas"] == 30
    finally:
        idx.cerrar()
    assert fake.Estado.bajados == []           # sin «fichas»: no baja ningún PDF
    from openpyxl import load_workbook
    ws = load_workbook(r["carpeta"] / "MAPA_DEL_SITIO.xlsx")["Buscadores con tabla"]
    assert ws.max_row == 3


def test_fichas_y_pdf_respetan_el_maximo_y_continuan(sitio):
    from app import nucleo
    base, fake = sitio
    aj = nucleo.Ajustes(base + "/site/consulta/", espera=0, fichas=True, max_paginas=20)
    r = nucleo.explorar(None, aj, False)
    assert r["hechas"] <= 20
    primera = len(fake.Estado.bajados)
    assert 0 < primera <= 20
    r = nucleo.explorar(None, nucleo.Ajustes(base + "/site/consulta/", espera=0, fichas=True, max_paginas=20), True)
    assert len(fake.Estado.bajados) > primera and len(set(fake.Estado.bajados)) == len(fake.Estado.bajados)
    idx = nucleo.Indice(r["carpeta"])
    try:
        con_ficha = idx.db.execute("SELECT COUNT(*) FROM registros WHERE ficha IS NOT NULL").fetchone()[0]
        assert con_ficha == len(fake.Estado.bajados)
    finally:
        idx.cerrar()


def test_marco_de_otro_servidor_del_mismo_dominio():
    from app import nucleo, web
    assert web.mismo_dominio("https://sigm2.ibarra.gob.ec/sigm8/x/", "https://www.ibarra.gob.ec/site/")
    assert not web.mismo_dominio("https://www.quito.gob.ec/", "https://www.ibarra.gob.ec/")
    assert not web.mismo_dominio("http://127.0.0.2/", "http://127.0.0.1/")
    ex = nucleo.Explorador.__new__(nucleo.Explorador)
    ex.aj = nucleo.Ajustes("https://www.ibarra.gob.ec/site/servicios/consulta/", solo_debajo=True)
    ex.hosts_extra, ex.variantes = {}, {}
    ex.prefijo = "/site/servicios/consulta/"
    assert not ex.se_sigue("https://sigm2.ibarra.gob.ec/sigm8/search_ad_convenio_lectura/")
    ex.agregar_marco("https://sigm2.ibarra.gob.ec/sigm8/consultadocumentos/")
    assert ex.se_sigue("https://sigm2.ibarra.gob.ec/sigm8/search_ad_convenio_lectura/")   # hermana del marco
    assert not ex.se_sigue("https://sigm2.ibarra.gob.ec/otra/cosa")
    assert not ex.se_sigue("https://www.ibarra.gob.ec/site/noticias/")                   # fuera de la carpeta
