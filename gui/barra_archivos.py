"""Barras de avance por archivo y boton "Saltar este archivo" (pantallas 8 y 9).

Arriba: cuantos archivos van. Abajo: las paginas del archivo que se esta leyendo. Si un archivo
es muy grande o largo, "Saltar este archivo" lo deja (queda como omitido) y sigue con el siguiente.
"""
from __future__ import annotations

import threading

from PySide6.QtWidgets import QGridLayout, QLabel, QProgressBar, QPushButton, QWidget


class BarrasArchivos(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.saltar = threading.Event()
        g = QGridLayout(self)
        g.setContentsMargins(0, 0, 0, 0)
        self.lbl_total = QLabel("Archivos:")
        self.b_total = QProgressBar()
        self.b_total.setFormat("%v de %m archivos")
        self.lbl_archivo = QLabel("")
        self.lbl_archivo.setMinimumWidth(80)
        self.b_archivo = QProgressBar()
        self.b_archivo.setFormat("página %v de %m")
        self.b_saltar = QPushButton("Saltar este archivo")
        self.b_saltar.setToolTip("Deja de leer este archivo (queda como omitido) y sigue con el siguiente. "
                                 "Lo ya leído de él se guarda.")
        self.b_saltar.clicked.connect(self._saltar)
        g.addWidget(self.lbl_total, 0, 0)
        g.addWidget(self.b_total, 0, 1)
        g.addWidget(self.lbl_archivo, 1, 0)
        g.addWidget(self.b_archivo, 1, 1)
        g.addWidget(self.b_saltar, 1, 2)
        g.setColumnStretch(1, 1)
        self.setVisible(False)

    def empezar(self):
        self.saltar.clear()
        self.b_total.setRange(0, 1)
        self.b_total.setValue(0)
        self.b_archivo.setRange(0, 1)
        self.b_archivo.setValue(0)
        self.lbl_archivo.setText("")
        self.b_saltar.setEnabled(False)
        self.setVisible(True)

    def avanzar(self, archivo: int, archivos: int, nombre: str, listas: int, paginas: int):
        self.b_total.setRange(0, max(archivos, 1))
        self.b_total.setValue(archivo - 1 if listas < paginas else archivo)
        self.b_archivo.setRange(0, max(paginas, 1))
        self.b_archivo.setValue(listas)
        corto = nombre if len(nombre) <= 40 else nombre[:18] + "…" + nombre[-20:]
        self.lbl_archivo.setText(corto)
        self.lbl_archivo.setToolTip(nombre)
        self.b_saltar.setEnabled(listas < paginas and not self.saltar.is_set())

    def _saltar(self):
        self.saltar.set()
        self.b_saltar.setEnabled(False)
        self.lbl_archivo.setText("saltando…")

    def terminar(self):
        self.b_saltar.setEnabled(False)
        self.setVisible(False)
