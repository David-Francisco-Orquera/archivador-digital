"""Pruebas de autoactualizar.py y caducidad.py (copias de la biblioteca para los programas viejos)."""
import datetime as dt
import json
import sys
import time
from pathlib import Path

AQUI = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(AQUI))

import autoactualizar as A  # noqa: E402
from caducidad import Caducidad  # noqa: E402


def test_al_abrir(tmp_path, monkeypatch):
    monkeypatch.setattr(A, "carpeta_programa", lambda: tmp_path)
    monkeypatch.setattr(A.tempfile, "gettempdir", lambda: str(tmp_path))
    monkeypatch.setattr(A.sys, "argv", ["prog.exe"])
    salidas, lanzados = [], []
    monkeypatch.setattr(A.os, "_exit", salidas.append)
    monkeypatch.setattr(A, "lanzar", lambda: lanzados.append(1) or True)
    assert A.al_abrir() is False                       # sin actualizacion.json (desarrollo): sigue
    monkeypatch.setattr(A, "hay_version_nueva", lambda tiempo=4.0: None)
    assert A.al_abrir() is False and not lanzados       # sin internet o al día: sigue
    monkeypatch.setattr(A, "hay_version_nueva", lambda tiempo=4.0: "2026.12.04.0900")
    A.al_abrir()
    assert lanzados == [1] and salidas == [0]           # versión nueva: actualizador y se cierra
    assert A.al_abrir() is False and lanzados == [1]    # si falló, hoy no insiste
    monkeypatch.setattr(A.sys, "argv", ["prog.exe", "--sin-actualizar"])
    monkeypatch.setattr(A, "hay_version_nueva", lambda tiempo=4.0: "2026.12.05.0900")
    assert A.al_abrir() is False


def test_sin_internet_no_traba(tmp_path, monkeypatch):
    monkeypatch.setattr(A, "carpeta_programa", lambda: tmp_path)
    (tmp_path / "actualizacion.json").write_text(json.dumps({"version_url": "http://127.0.0.1:9/no"}))
    (tmp_path / "version.txt").write_text("2026.12.03.1000")
    inicio = time.time()
    assert A.hay_version_nueva() is None and time.time() - inicio < 5
    assert A._numeros("2026.12.03.1310") > A._numeros("2026.12.03.1000")


def test_agregar_al_paquete(tmp_path, monkeypatch):
    monkeypatch.setenv("DESCARGAS_LECTURA", "llave-de-prueba")
    monkeypatch.setenv("VERSION_PROGRAMA", "2026.12.03.1200")
    assert A.agregar_al_paquete(tmp_path, "Base de convenios", "BaseConvenios", "base-convenios") == "2026.12.03.1200"
    cfg = json.loads((tmp_path / "actualizacion.json").read_text(encoding="utf-8"))
    assert cfg["exe"] == "BaseConvenios.exe" and cfg["etiqueta"] == "base-convenios" and cfg["token"] == "llave-de-prueba"
    assert (tmp_path / "actualizar.ps1").read_bytes()[:3] == b"\xef\xbb\xbf"
    assert (tmp_path / "actualizar.bat").exists() and (tmp_path / "version.txt").read_text() == "2026.12.03.1200"


def test_caducidad_sin_aviso(tmp_path):
    cad = Caducidad("Prueba", "2026-12-30", sitios=[tmp_path / "c.dat"])
    for dia in (1, 27, 30):
        e = cad.estado(dt.date(2026, 12, dia))
        assert e["vigente"] and cad.mensaje(e) == ""
    e = cad.estado(dt.date(2026, 12, 31))
    assert not e["vigente"] and "ya no se puede usar" in cad.mensaje(e)
