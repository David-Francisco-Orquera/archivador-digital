import sys
from pathlib import Path

import pytest

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI.parent))
sys.path.insert(0, str(AQUI))


@pytest.fixture
def pdf_prueba(tmp_path):
    import formulario as F
    return F.guardar_pdf([F.dibujar(F.PERSONAS), F.dibujar(F.PERSONAS[:1], parroquia="SAN ANTONIO")],
                         tmp_path / "hoja_prueba.pdf")


@pytest.fixture
def nueva_base(tmp_path):
    from rp.base import Base
    from rp.rutas import recurso
    from rp.textos import cargar_barrios_lista
    creadas = []

    def crear(nombre: str):
        b = Base(tmp_path / f"datos_{nombre}")
        b.poner_meta("usuario", nombre)
        b.cargar_barrios_iniciales(cargar_barrios_lista(recurso("barrios_ibarra.json")))
        creadas.append(b)
        return b
    yield crear
    for b in creadas:
        b.cerrar()


def pytest_sessionfinish(session, exitstatus):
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
