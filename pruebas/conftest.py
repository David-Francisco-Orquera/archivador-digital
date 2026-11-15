"""Las pantallas Buscar en el indice y Quitar repetidos guardan preferencias en datos/:
en las pruebas se usa una carpeta temporal para no ensuciar la del proyecto."""
import pytest


@pytest.fixture(autouse=True)
def _datos_temporales(tmp_path, monkeypatch):
    from gui import herramientas_comun
    monkeypatch.setattr(herramientas_comun, "carpeta_base", lambda: tmp_path / "_base")



def pytest_sessionfinish(session, exitstatus):
    """Destruye las ventanas de Qt antes de que Python cierre: si quedan vivas, Qt puede
    fallar al salir (pasaba en los equipos de GitHub aunque todas las pruebas pasaran)."""
    import sys
    if "PySide6.QtWidgets" not in sys.modules:
        return
    from PySide6.QtCore import QCoreApplication, QEvent
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance()
    if app is None:
        return
    for w in app.topLevelWidgets():
        w.close()
        w.deleteLater()
    QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
    app.processEvents()
