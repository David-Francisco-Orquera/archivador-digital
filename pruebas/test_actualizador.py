"""actualizar.bat / actualizar.ps1 del Archivador: cambia los archivos del programa y conserva lo del
usuario (datos, salida, su configuracion y lo aprendido). Solo corre en Windows (GitHub Actions)."""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

RAIZ = Path(__file__).resolve().parent.parent

solo_windows = pytest.mark.skipif(sys.platform != "win32", reason="el actualizador es de Windows")


def _escribir(ruta: Path, texto: str):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(texto, encoding="utf-8")


@solo_windows
def test_actualiza_y_conserva_lo_del_usuario(tmp_path):
    # version nueva, como la arma empaquetar.py
    nueva = tmp_path / "armado" / "Archivador"
    _escribir(nueva / "Archivador.exe", "nuevo")
    _escribir(nueva / "config" / "config.json", '{"defecto": true}')
    _escribir(nueva / "config" / "reglas" / "paquete_cierre.json", "regla nueva")
    (nueva / "salida").mkdir()
    (nueva / "datos").mkdir()
    zip_ruta = tmp_path / "Archivador.zip"
    with zipfile.ZipFile(zip_ruta, "w") as z:
        for p in nueva.rglob("*"):
            z.write(p, p.relative_to(nueva.parent))

    # lo que el usuario tiene instalado
    app = tmp_path / "instalado" / "Archivador"
    _escribir(app / "Archivador.exe", "viejo")
    _escribir(app / "config" / "config.json", '{"mio": true}')
    _escribir(app / "config" / "reglas" / "paquete_cierre.json", "regla vieja")
    _escribir(app / "config" / "reglas" / "tipos_aprendidos.json", "aprendido")
    _escribir(app / "salida" / "30-PSM-2020" / "doc.pdf", "mi documento")
    _escribir(app / "datos" / "correcciones.sqlite", "mis correcciones")
    for n in ("actualizar.bat", "actualizar.ps1"):
        shutil.copy2(RAIZ / "actualizador" / n, app / n)
    cfg = {"programa": "Archivador", "exe": "Archivador.exe", "zip": zip_ruta.as_uri(),
           "conservar": ["salida", "respaldos"], "mantener": ["config\\config.json"], "devolver_en": ["config"]}
    (app / "actualizacion.json").write_text(json.dumps(cfg), encoding="utf-8")

    r = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(app / "actualizar.ps1"), "-Carpeta", str(app), "-Silencioso", "-NoAbrir"],
                       capture_output=True, text=True, timeout=300)
    assert r.returncode == 0, r.stdout + r.stderr
    assert (app / "Archivador.exe").read_text() == "nuevo"
    assert (app / "config" / "reglas" / "paquete_cierre.json").read_text() == "regla nueva"
    assert (app / "config" / "config.json").read_text() == '{"mio": true}'
    assert (app / "config" / "reglas" / "tipos_aprendidos.json").read_text() == "aprendido"
    assert (app / "salida" / "30-PSM-2020" / "doc.pdf").read_text() == "mi documento"
    assert (app / "datos" / "correcciones.sqlite").read_text() == "mis correcciones"
    assert not (app / "_anterior").exists()


def test_paquete_trae_el_actualizador(tmp_path, monkeypatch):
    import empaquetar
    monkeypatch.setenv("DESCARGAS_LECTURA", "llave")
    empaquetar.agregarActualizador(tmp_path)
    cfg = json.loads((tmp_path / "actualizacion.json").read_text(encoding="utf-8"))
    assert cfg["exe"] == "Archivador.exe" and cfg["etiqueta"] == "archivador" and cfg["token"] == "llave"
    assert "salida" in cfg["conservar"] and (tmp_path / "actualizar.bat").is_file()
