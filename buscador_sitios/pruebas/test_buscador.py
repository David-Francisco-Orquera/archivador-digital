"""Buscador de sitios: lee lo que dejó el Explorador (sitio FICTICIO en 127.0.0.1) y busca con tolerancia."""
import os
import subprocess
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
REPO = AQUI.parent
sys.path.insert(0, str(AQUI))
sys.path.insert(0, str(REPO / "biblioteca"))

import pytest  # noqa: E402


@pytest.fixture()
def explorado(tmp_path, monkeypatch):
    """Explora la copia ficticia con el EXPLORADOR de verdad (otro proceso: los dos programas se llaman app)."""
    from piezas import rutas, scriptcase_prueba
    datos = tmp_path / "explorador"
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(datos))
    monkeypatch.setenv("BUSCADOR_DE_SITIOS_DATOS", str(tmp_path / "buscador"))
    rutas.NOMBRE = "Buscador de sitios"
    srv, base = scriptcase_prueba.arrancar()
    codigo = ("import sys; sys.path[:0] = [sys.argv[1], sys.argv[2]];"
              "from piezas import rutas; rutas.NOMBRE = 'Explorador de sitios';"
              "from app import nucleo;"
              "r = nucleo.explorar(None, nucleo.Ajustes(sys.argv[3], espera=0, fichas=True, max_paginas=8), False);"
              "assert not r.get('error'), r")
    env = dict(os.environ, NO_PROXY="127.0.0.1", no_proxy="127.0.0.1")
    subprocess.run([sys.executable, "-c", codigo, str(REPO / "explorador_sitios"), str(REPO / "biblioteca"),
                    base + "/site/consulta/"], check=True, env=env, timeout=240)
    yield datos, scriptcase_prueba
    srv.shutdown()
    srv.server_close()


def test_encuentra_y_abre(explorado):
    from app import nucleo
    datos, fake = explorado
    s = nucleo.sitios()
    assert len(s) == 1 and s[0]["listados"] and s[0]["listados"][0]["guardadas"] == 1203
    filas = nucleo.cargar(s[0]["carpeta"], "registros")
    assert len(filas) == sum(l["guardadas"] for l in s[0]["listados"]) and all(f["clase"] == "registro" for f in filas)   # sin páginas del portal
    assert len(nucleo.cargar(s[0]["carpeta"], s[0]["listados"][0]["app"])) == 1203
    r = nucleo.buscar(filas, "Nº161/dpcyg/2025 barcelona")
    assert r[0]["titulo"].startswith("CONVENIO 161") and r[0]["archivo"]      # el explorador ya bajó su PDF
    assert (s[0]["carpeta"] / r[0]["archivo"]).read_bytes().startswith(b"%PDF")
    assert "Monto" in nucleo.ficha_texto(r[0])
    # uno SIN PDF bajado: se pide solo ese al sitio
    otro = next(x for x in nucleo.buscar(filas, "convenio cogestion") if not x["archivo"])
    antes = len(fake.Estado.bajados)
    res = nucleo.bajar_del_sitio(None, otro, s[0]["nombre"])
    assert res["archivo"].read_bytes().startswith(b"%PDF") and len(fake.Estado.bajados) == antes + 1
    assert res["ficha_txt"].exists()
    x = nucleo.guardar_excel(r, datos.parent / "r.xlsx")
    assert x.exists()


def test_no_toca_el_indice_del_explorador(explorado):
    from app import nucleo
    datos, _ = explorado
    idx = next(datos.glob("*/indice.sqlite"))
    antes = idx.stat().st_mtime_ns
    nucleo.buscar(nucleo.cargar(idx.parent), "contrato barrio")
    assert idx.stat().st_mtime_ns == antes


def test_diagnostico(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_SITIOS_DATOS", str(tmp_path / "b"))
    monkeypatch.setenv("NO_PROXY", "127.0.0.1")
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0
