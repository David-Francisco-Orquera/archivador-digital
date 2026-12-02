"""En las pruebas ningún cuadro de mensaje puede quedarse esperando un clic: falla con su texto."""
import pytest


@pytest.fixture(autouse=True)
def _sin_cuadros(monkeypatch):
    try:
        from PySide6.QtWidgets import QFileDialog, QMessageBox
    except ImportError:
        return

    def falla(*a, **k):
        raise AssertionError(f"Se abrió un cuadro de mensaje en la prueba: {a[1:3]}")
    for nombre in ("information", "warning", "critical", "question"):
        monkeypatch.setattr(QMessageBox, nombre, staticmethod(falla))
    for nombre in ("getOpenFileName", "getOpenFileNames", "getSaveFileName"):
        monkeypatch.setattr(QFileDialog, nombre, staticmethod(falla))


@pytest.fixture(autouse=True)
def _sin_carga_automatica(monkeypatch):
    """Las pruebas cargan los informes a mano; la que prueba la carga automática la vuelve a encender."""
    try:
        from app import ventana
    except Exception:  # noqa: BLE001
        return
    monkeypatch.setattr(ventana.Ventana, "CARGAR_AL_ABRIR", False)
