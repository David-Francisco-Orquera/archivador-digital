"""En las pruebas ningún cuadro de mensaje puede quedarse esperando un clic: falla con su texto."""
import pytest


@pytest.fixture(autouse=True)
def _sin_cuadros(monkeypatch):
    try:
        from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox
    except ImportError:
        return

    def falla(*a, **k):
        raise AssertionError(f"Se abrió un cuadro de mensaje en la prueba: {a[1:3]}")
    for nombre in ("information", "warning", "critical", "question"):
        monkeypatch.setattr(QMessageBox, nombre, staticmethod(falla))
    for nombre in ("getOpenFileName", "getOpenFileNames", "getSaveFileName"):
        monkeypatch.setattr(QFileDialog, nombre, staticmethod(falla))
    monkeypatch.setattr(QInputDialog, "getInt", staticmethod(falla))


@pytest.fixture(autouse=True)
def _sin_navegador(monkeypatch):
    """Las pruebas nunca abren el navegador ni archivos."""
    try:
        from app import servidor, ventana
    except Exception:  # noqa: BLE001
        return
    monkeypatch.setattr(servidor, "abrir_en_navegador", lambda url: None)
    monkeypatch.setattr(ventana.Ventana, "_abrir_archivo", staticmethod(lambda ruta: None))


@pytest.fixture(autouse=True)
def _uniones_en_tmp(tmp_path, monkeypatch):
    """Lo que David confirma (uniones dudosas) se guarda en una carpeta de la prueba, nunca en su Documentos."""
    try:
        from app import uniones
    except Exception:  # noqa: BLE001
        return
    monkeypatch.setattr(uniones, "_ruta", lambda: tmp_path / "datos" / "uniones_confirmadas.json")
