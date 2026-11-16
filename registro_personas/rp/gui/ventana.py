"""Ventana principal del Registro de Personas."""
from __future__ import annotations

from PySide6.QtWidgets import (QHBoxLayout, QInputDialog, QListWidget, QMainWindow, QMessageBox,
                               QStackedWidget, QWidget)

from .. import VERSION
from ..base import Base
from ..rutas import carpeta_datos, recurso
from ..textos import cargar_barrios_lista
from .pantallas import (PantallaCompartir, PantallaConfig, PantallaPersonas, PantallaProcesar,
                        PantallaSupervision)
from .revisar import PantallaRevisar


class Ventana(QMainWindow):
    def __init__(self, base: Base | None = None):
        super().__init__()
        self.base = base or Base(carpeta_datos())
        self.base.cargar_barrios_iniciales(cargar_barrios_lista(recurso("barrios_ibarra.json")))
        self.setWindowTitle(f"Registro de Personas {VERSION} - {self.base.usuario}")
        self.resize(1250, 860)
        self.menu = QListWidget()
        self.menu.setObjectName("menu")
        self.menu.setFixedWidth(230)
        self.pantallas = QStackedWidget()
        self.procesar = PantallaProcesar(self.base)
        self.revisar = PantallaRevisar(self.base)
        self.personas = PantallaPersonas(self.base)
        self.compartir = PantallaCompartir(self.base)
        self.supervision = PantallaSupervision(self.base)
        self.config = PantallaConfig(self.base)
        for t, p in [("1. Procesar hojas", self.procesar), ("2. Revisar", self.revisar),
                     ("3. Personas", self.personas), ("4. Compartir y Excel", self.compartir),
                     ("5. Supervisión", self.supervision), ("6. Configuración", self.config)]:
            self.menu.addItem(t)
            self.pantallas.addWidget(p)
            if hasattr(p, "cambio"):
                p.cambio.connect(self._hubo_cambio)
        self.menu.currentRowChanged.connect(self._ir)
        central = QWidget()
        capa = QHBoxLayout(central)
        capa.addWidget(self.menu)
        capa.addWidget(self.pantallas, 1)
        self.setCentralWidget(central)
        self.menu.setCurrentRow(1 if self.base.resumen()["pendientes"] else 0)
        self._estado()

    def _ir(self, i: int):
        self.pantallas.setCurrentIndex(i)
        p = self.pantallas.widget(i)
        if p is self.revisar:
            self.revisar.actualizar_listas()
            self.revisar.recargar()
        elif hasattr(p, "actualizar"):
            p.actualizar()

    def _hubo_cambio(self):
        self.setWindowTitle(f"Registro de Personas {VERSION} - {self.base.usuario}")
        self._estado()

    def _estado(self):
        r = self.base.resumen()
        self.statusBar().showMessage(
            f"Usuario: {self.base.usuario}   ·   {r['revisadas']} filas revisadas   ·   {r['pendientes']} pendientes"
            f"   ·   {r['conflictos']} conflictos")

    def pedir_nombre_si_falta(self):
        if self.base.meta("usuario"):
            return
        nombre, ok = QInputDialog.getText(
            self, "¿Quién usa esta copia?",
            "Escriba su nombre (aparecerá en el historial de cada cambio que haga):")
        nombre = (nombre or "").strip() or "Sin nombre"
        self.base.poner_meta("usuario", nombre)
        self.base.anotar("copia", self.base.puesto, "copia nueva", {"nombre": nombre})
        self.base.con.commit()
        self._hubo_cambio()

    def closeEvent(self, e):
        if self.procesar.ocupado():
            if QMessageBox.question(self, "Procesando", "Todavía se están procesando PDF. ¿Cerrar igual?") \
                    != QMessageBox.Yes:
                e.ignore()
                return
            self.procesar.trabajo.cancelar()
            self.procesar.hilo.quit()
            self.procesar.hilo.wait(60000)
        self.base.con.commit()
        e.accept()
