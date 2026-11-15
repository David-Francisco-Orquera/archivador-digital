"""Las pantallas Buscar en el indice y Quitar repetidos guardan preferencias en datos/:
en las pruebas se usa una carpeta temporal para no ensuciar la del proyecto."""
import pytest


@pytest.fixture(autouse=True)
def _datos_temporales(tmp_path, monkeypatch):
    from gui import herramientas_comun
    monkeypatch.setattr(herramientas_comun, "carpeta_base", lambda: tmp_path / "_base")


# En los equipos de GitHub (Windows sin pantalla) Qt a veces falla al cerrar Python DESPUES de
# terminar todas las pruebas. Se sale directo con el resultado real de las pruebas.
_resultado = {"codigo": 0}


def pytest_sessionfinish(session, exitstatus):
    _resultado["codigo"] = int(exitstatus)


def pytest_unconfigure(config):
    import os
    import sys
    if os.environ.get("GITHUB_ACTIONS") == "true":
        sys.stdout.flush()
        sys.stderr.flush()
        os._exit(_resultado["codigo"])
