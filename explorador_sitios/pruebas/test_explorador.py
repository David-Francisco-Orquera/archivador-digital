"""Pruebas con un sitio FICTICIO en 127.0.0.1 (sin internet, sin datos reales)."""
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
    from piezas import rutas
    rutas.NOMBRE = "Explorador de sitios"
    from app import sitio_prueba
    srv, url = sitio_prueba.arrancar()
    yield url, sitio_prueba.Sitio
    srv.shutdown()
    srv.server_close()


def _aj(url, **kw):
    from app.nucleo import Ajustes
    return Ajustes(inicio=url, espera=0, **kw)


def test_normalizar_y_peligrosos():
    from app import web
    assert web.normalizar("/a b.pdf#x", "http://S.example/c/") == "http://s.example/a%20b.pdf"
    assert web.normalizar("mailto:x@y") == "" and web.normalizar("javascript:void(0)") == ""
    assert web.es_peligroso("http://s/sistema/cerrarSesion") and web.es_peligroso("http://s/x", "Eliminar")
    assert not web.es_peligroso("http://s/tramites/patente.html", "Patente")
    assert web.mismo_sitio("https://www.ibarra.gob.ec/x", "https://ibarra.gob.ec/")
    assert not web.mismo_sitio("https://smartgob.ibarra.gob.ec/", "https://ibarra.gob.ec/")
    assert web.mismo_sitio("https://smartgob.ibarra.gob.ec/", "https://ibarra.gob.ec/", subdominios=True)


def test_explorar_publico(sitio):
    url, S = sitio
    from app import nucleo
    r = nucleo.explorar(None, _aj(url), continuar=False)
    assert "error" not in r
    filas = {f["url"].replace(url, "/"): f for f in nucleo.Indice(r["carpeta"]).filas()}
    assert filas["/tramites/patente.html"]["estado"] == "bien"
    assert filas["/docs/requisitos%20patente.pdf"]["estado"] == "bien"
    assert filas["/docs/formulario.docx"]["archivo"] == "documentos/formulario.docx"
    assert filas["/tramites/prohibido.html"]["estado"] == "error" and "403" in filas["/tramites/prohibido.html"]["nota"]
    assert filas["/privado/secreto.html"]["estado"] == "omitido"           # robots.txt
    assert not any("/privado/" in v for v in S.visitas)
    assert not any("otro-sitio" in u for u in filas) and not any(u.endswith(".jpg") for u in filas)
    assert (r["carpeta"] / "MAPA_DEL_SITIO.xlsx").exists()
    md = (r["carpeta"] / "PARA_CLAUDE_mapa.md").read_text(encoding="utf-8")
    assert "Patente municipal" in md and "formulario.docx" in md
    # buscar sin tildes ni mayúsculas, en páginas y dentro del PDF y el Word
    res = nucleo.buscar(r["carpeta"], "tramites")
    assert any(x["titulo"] == "Trámites ciudadanos" for x in res)
    assert any(x["clase"] == "documento" for x in nucleo.buscar(r["carpeta"], "cedula RUC"))
    assert any("formulario" in x["archivo"] for x in nucleo.buscar(r["carpeta"], "funcionamiento"))
    assert nucleo.buscar(r["carpeta"], "palabrainexistente") == []


def test_limite_y_continuar(sitio):
    url, S = sitio
    from app import nucleo
    r = nucleo.explorar(None, _aj(url, max_paginas=2), continuar=False)
    assert r["hechas"] == 2 and r["pendiente"] > 0
    r2 = nucleo.explorar(None, _aj(url), continuar=True)
    assert r2["pendiente"] == 0 and r2["bien"] > r["bien"]


def test_con_sesion_no_toca_peligrosos(sitio):
    url, S = sitio
    from app import nucleo
    aj = _aj(url + "sistema/bandeja", login_url=url + "sistema/iniciarSesion", usuario="prueba",
             clave="clave-ficticia-123")
    r = nucleo.explorar(None, aj, continuar=False)
    assert "error" not in r, r
    filas = {f["url"].replace(url, "/"): f for f in nucleo.Indice(r["carpeta"]).filas()}
    assert filas["/sistema/tramite?id=7"]["estado"] == "bien"
    assert filas["/sistema/solo-jefes"]["estado"] == "error"
    assert "no tiene acceso" in filas["/sistema/solo-jefes"]["nota"]
    assert not any("eliminar" in v or "cerrarSesion" in v for v in S.visitas)
    assert any(x["url"].endswith("id=7") for x in nucleo.buscar(r["carpeta"], "licencia ambiental"))
    assert "clave" not in (r["carpeta"] / "ajustes.json").read_text(encoding="utf-8")


def test_clave_mala(sitio):
    url, S = sitio
    from app import nucleo
    aj = _aj(url + "sistema/bandeja", login_url=url + "sistema/iniciarSesion", usuario="prueba", clave="mala")
    r = nucleo.explorar(None, aj, continuar=False)
    assert "No se pudo iniciar sesión" in r["error"]


def test_credenciales_no_guardan_clave_sin_cifrar(tmp_path, monkeypatch):
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(tmp_path / "t"))
    from piezas import rutas
    rutas.NOMBRE = "Explorador de sitios"
    from app import credenciales
    credenciales.guardar("sitio.example", "ana", "secreta-123")
    texto = (rutas.carpeta_datos() / "credenciales.json").read_text(encoding="utf-8")
    assert "secreta-123" not in texto
    usuario, clave = credenciales.leer("sitio.example")
    assert usuario == "ana" and clave == ("secreta-123" if credenciales.disponible() else "")


def test_diagnostico(tmp_path, monkeypatch):
    monkeypatch.setenv("EXPLORADOR_DE_SITIOS_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0


def test_ventana_abre_y_busca(sitio, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    url, S = sitio
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import nucleo, ventana
    nucleo.explorar(None, _aj(url), continuar=False)
    w = ventana.Ventana()
    w.direccion.setText(url)
    w.cargar_sitios()
    assert w.sitios.count() == 1
    w.buscar_txt.setText("patente")
    w.buscar()
    assert w.tabla.rowCount() >= 2
    w.guardar_estado()
    w.close()
