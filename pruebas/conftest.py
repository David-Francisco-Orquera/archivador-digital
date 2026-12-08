"""Las pantallas Buscar en el indice y Quitar repetidos guardan preferencias en datos/:
en las pruebas se usa una carpeta temporal para no ensuciar la del proyecto."""
import pytest


@pytest.fixture(autouse=True)
def _datos_temporales(tmp_path, monkeypatch):
    from gui import herramientas_comun
    monkeypatch.setattr(herramientas_comun, "carpeta_base", lambda: tmp_path / "_base")
    from ocr import memoria_ocr
    datos = tmp_path / "_base" / "datos"
    monkeypatch.setattr(memoria_ocr, "carpetaDatos",
                        lambda: (datos.mkdir(parents=True, exist_ok=True), datos)[1])
    # «Continuar donde me quedé» guarda su posición en datos/: aquí, en la temporal
    from salida import revision
    monkeypatch.setattr(revision, "rutaPosicion", lambda: datos / "revision_reciente.json")
    # los PDF de ejemplo del repositorio no se modifican (test_memoria_ocr lo activa aparte)
    monkeypatch.setenv("ARCHIVADOR_PRUEBAS_SIN_OCR_EN_ORIGINAL", "1")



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
