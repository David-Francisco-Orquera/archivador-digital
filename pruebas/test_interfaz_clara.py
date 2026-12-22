"""La ventana cabe en una laptop chica y se entiende sin saber computación
(revisión 2026-12-22: error 7 y «lo confuso», aprobados por David).

- La ventana entra en 1366 x 768 (con la barra de tareas de Windows).
- Cada pantalla se llama igual en el menú y en su título.
- Un solo botón azul (principal) por pantalla.
- Sin palabras técnicas ni referencias a «pantalla 4» que ya no existen.
- Arriba siempre está el botón con el siguiente paso del convenio.
"""
from __future__ import annotations

import os
import re

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
QtWidgets = pytest.importorskip("PySide6.QtWidgets")

from PySide6.QtWidgets import (QCheckBox, QGroupBox, QLabel, QLineEdit, QPushButton,  # noqa: E402
                               QRadioButton, QTableWidget)

MALAS = re.compile(r"\bOCR\b|\btokens?\b|checklist|cuarentena|\bdpi\b|\bppp\b|\bAPI\b|pantalla \d",
                   re.IGNORECASE)


@pytest.fixture(scope="module")
def app():
    return QtWidgets.QApplication.instance() or QtWidgets.QApplication([])


@pytest.fixture
def ventana(app, tmp_path, monkeypatch):
    from config import cargador
    from gui import ventana as modulo
    original = cargador.cargarConfig

    def config_temporal(*a, **k):
        c = original(*a, **k)
        c["salida"]["carpeta"] = str(tmp_path / "salida")
        return c
    monkeypatch.setattr(modulo, "cargarConfig", config_temporal)
    v = modulo.VentanaPrincipal()
    yield v
    v.close()


def _limpio(t: str) -> str:
    return re.sub(r"[^\wáéíóúñÁÉÍÓÚÑ ]", "", re.sub(r"\s+", " ", t)).strip().lower()


def test_cabe_en_laptop_de_1366x768(ventana):
    m = ventana.minimumSizeHint()
    assert m.width() <= 1280 and m.height() <= 640, (m.width(), m.height())


def test_mismo_nombre_en_menu_y_titulo(ventana):
    from gui.ventana import MENU
    for texto, clave, _ in MENU:
        if not clave or clave == "inicio":
            continue
        pagina = ventana.paginas.widget(ventana._indice[clave])
        titulos = [x.text() for x in pagina.findChildren(QLabel) if x.objectName() == "titulo"]
        assert titulos and _limpio(titulos[0]) == _limpio(texto), (clave, texto, titulos)


def test_un_solo_boton_azul_por_pantalla(ventana):
    for clave, i in ventana._indice.items():
        pagina = ventana.paginas.widget(i)
        azules = [b.text() for b in pagina.findChildren(QPushButton) if b.objectName() == "principal"]
        assert len(azules) <= 1, (clave, azules)


def test_sin_palabras_tecnicas(ventana):
    malas = []
    for clave, i in ventana._indice.items():
        p = ventana.paginas.widget(i)
        for cls, f in ((QLabel, "text"), (QPushButton, "text"), (QCheckBox, "text"),
                       (QGroupBox, "title"), (QRadioButton, "text"), (QLineEdit, "placeholderText")):
            for x in p.findChildren(cls):
                t = getattr(x, f)() or ""
                if MALAS.search(t):
                    malas.append((clave, t[:90]))
        for t in p.findChildren(QTableWidget):
            for c in range(t.columnCount()):
                h = t.horizontalHeaderItem(c)
                if h and MALAS.search(h.text()):
                    malas.append((clave, "columna " + h.text()))
    assert not malas, malas


def test_boton_siguiente_paso_arriba(ventana, tmp_path):
    conv = tmp_path / "89-PSM-2022_LA_CAROLINA"
    conv.mkdir()
    ventana.inicio.elegir(str(conv), avisar=True)
    ventana.irA("config")
    b = ventana.b_siguiente
    assert not b.isHidden() and "Siguiente" in b.text()
    b.click()
    assert ventana.pantallaActual() == ventana.inicio.estado.siguiente.pantalla
