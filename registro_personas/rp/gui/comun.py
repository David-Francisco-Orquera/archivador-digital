"""Piezas comunes de las pantallas (mismo estilo que el Archivador)."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QPixmap
from PySide6.QtWidgets import (QAbstractItemView, QHeaderView, QLabel, QPushButton, QTableWidget,
                               QTableWidgetItem)

ESTILO = """
QWidget { font-size: 11pt; }
QLabel#titulo { font-size: 17pt; font-weight: bold; color: #1F3864; padding: 4px 0 8px 0; }
QLabel#ayuda { color: #44546A; }
QLabel#aviso { color: #B71C1C; font-weight: bold; }
QLabel#bien { color: #2E7D32; font-weight: bold; }
QLabel#info { color: #1F3864; background: #E8EEF8; border-radius: 5px; padding: 6px; }
QLabel#numero { font-size: 22pt; font-weight: bold; color: #1F3864; }
QLabel#recorte { background: white; border: 1px solid #B4C6E7; }
QLabel#zona { border: 2px dashed #8EA9DB; border-radius: 10px; background: #F2F6FC; color: #305496; font-size: 12pt; }
QPushButton { padding: 6px 14px; }
QPushButton#principal { background: #305496; color: white; font-weight: bold; border-radius: 5px; padding: 8px 18px; }
QPushButton#principal:disabled { background: #9DB0D3; }
QListWidget#menu { font-size: 12pt; }
QListWidget#menu::item { padding: 12px 8px; }
QListWidget#menu::item:selected { background: #305496; color: white; }
QLineEdit[sugerido="true"], QComboBox[sugerido="true"] { background: #FFF2CC; }
QLineEdit[debase="true"], QComboBox[debase="true"] { background: #E2EFDA; }
"""


def aplicar_tema(app) -> None:
    from PySide6.QtGui import QPalette
    app.setStyle("Fusion")
    p = QPalette()
    for rol, color in {
        QPalette.Window: "#F3F3F3", QPalette.WindowText: "#1A1A1A", QPalette.Base: "#FFFFFF",
        QPalette.AlternateBase: "#F7F9FC", QPalette.Text: "#1A1A1A", QPalette.Button: "#E9EDF3",
        QPalette.ButtonText: "#1A1A1A", QPalette.Highlight: "#305496", QPalette.HighlightedText: "#FFFFFF",
        QPalette.ToolTipBase: "#FFFFE1", QPalette.ToolTipText: "#1A1A1A", QPalette.PlaceholderText: "#7A7A7A",
    }.items():
        p.setColor(rol, QColor(color))
    app.setPalette(p)
    app.setStyleSheet(ESTILO)


def boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(36)
    if principal:
        b.setObjectName("principal")
    return b


def titulo(texto: str) -> QLabel:
    t = QLabel(texto)
    t.setObjectName("titulo")
    return t


def ayuda(texto: str) -> QLabel:
    t = QLabel(texto)
    t.setObjectName("ayuda")
    t.setWordWrap(True)
    return t


def tabla(columnas: list[str], estirar: int | None = None) -> QTableWidget:
    t = QTableWidget(0, len(columnas))
    t.setHorizontalHeaderLabels(columnas)
    t.setSelectionBehavior(QAbstractItemView.SelectRows)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.verticalHeader().setVisible(False)
    t.setAlternatingRowColors(True)
    h = t.horizontalHeader()
    h.setSectionResizeMode(QHeaderView.ResizeToContents)
    if estirar is not None:
        h.setSectionResizeMode(estirar, QHeaderView.Stretch)
    return t


def llenar(t: QTableWidget, filas: list[list], datos: list | None = None, colores: list | None = None):
    t.setSortingEnabled(False)
    t.setRowCount(len(filas))
    for i, fila in enumerate(filas):
        for j, v in enumerate(fila):
            it = QTableWidgetItem("" if v is None else str(v))
            if isinstance(v, (int, float)):
                it.setData(Qt.DisplayRole, v)
            if j == 0 and datos is not None:
                it.setData(Qt.UserRole, datos[i])
            if colores and colores[i]:
                it.setBackground(QColor(colores[i]))
            t.setItem(i, j, it)


def dato_fila(t: QTableWidget, fila: int | None = None):
    fila = t.currentRow() if fila is None else fila
    it = t.item(fila, 0) if fila is not None and fila >= 0 else None
    return it.data(Qt.UserRole) if it else None


def imagen(ruta: Path, ancho: int, agrandar: bool = False, alto_max: int = 0) -> QPixmap | None:
    if not ruta or not Path(ruta).exists():
        return None
    pm = QPixmap(str(ruta))
    if pm.isNull():
        return None
    if pm.width() > ancho or agrandar:
        pm = pm.scaledToWidth(max(100, ancho), Qt.SmoothTransformation)
    if alto_max and pm.height() > alto_max:
        pm = pm.scaledToHeight(alto_max, Qt.SmoothTransformation)
    return pm


def abrir(ruta: Path):
    QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))


def fecha_corta(iso: str | None) -> str:
    return (iso or "")[:16].replace("T", " ")
