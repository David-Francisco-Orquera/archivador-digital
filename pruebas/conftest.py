"""Las pantallas Buscar en el indice y Quitar repetidos guardan preferencias en datos/:
en las pruebas se usa una carpeta temporal para no ensuciar la del proyecto."""
import pytest


@pytest.fixture(autouse=True)
def _datos_temporales(tmp_path, monkeypatch):
    from gui import herramientas_comun
    monkeypatch.setattr(herramientas_comun, "carpeta_base", lambda: tmp_path / "_base")
