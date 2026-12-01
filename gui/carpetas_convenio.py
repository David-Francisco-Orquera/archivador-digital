"""Pantalla "Ordenar carpetas de convenio": revisa la carpeta de trabajo de un convenio (o la
carpeta CONVENIOS entera), dice que tiene, que esta repetido y que falta, y manda lo repetido
a cuarentena (se puede devolver, o borrar para siempre cuando el usuario quiera).
Motor: salida/carpeta_convenio.py."""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView, QFileDialog, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMessageBox, QPushButton,
    QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from config.cargador import cargarConfig
from gui.herramientas_comun import guardar_json, leer_json, ruta_datos
from salida import carpeta_convenio as cc

PREFS = "carpetas_convenio.json"
RESUMEN_GENERAL = "RESUMEN_CONVENIOS.xlsx"


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(36)
    if principal:
        b.setObjectName("principal")
    return b


def _kb(n: int) -> str:
    return f"{n / 1024 / 1024:.1f} MB" if n >= 1024 * 1024 else f"{max(1, round(n / 1024))} KB"


class _Trabajo(QObject):
    avance = Signal(str)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, raiz: str):
        super().__init__()
        self.raiz = raiz
        self.parar = threading.Event()

    def ejecutar(self):
        try:
            convenios = cc.buscarConvenios(self.raiz)
            if not convenios:
                raise ValueError("No encontré carpetas de convenio (nombres tipo 33-PSM-2020_AMBUQUI) en lo "
                                 "elegido. Elija la carpeta de un convenio o la carpeta CONVENIOS.")
            resultados, avisos = [], []
            for k, c in enumerate(convenios, start=1):
                etiqueta = f"[{k}/{len(convenios)}] {c.name}: "
                inv = cc.inventariar(c, cargarConfig(), cache_ruta=ruta_datos("cache_ocr_paquete.json"),
                                     avance=lambda t, e=etiqueta: self.avance.emit(e + t),
                                     cancelado=self.parar.is_set)
                try:
                    cc.escribirInventario(inv)
                except PermissionError:
                    avisos.append(f"{inv.convenio}: el inventario Excel está abierto, no se actualizó")
                resultados.append(inv)
            general = None
            if len(resultados) > 1:
                try:
                    general = cc.escribirResumenGeneral(resultados, Path(self.raiz) / RESUMEN_GENERAL)
                except PermissionError:
                    avisos.append(f"{RESUMEN_GENERAL} está abierto, no se actualizó")
            self.terminado.emit({"inventarios": resultados, "general": general, "avisos": avisos})
        except Exception as e:  # se muestra al usuario
            self.fallo.emit("" if type(e).__name__ == "CanceladoPorUsuario" else (str(e) or type(e).__name__))


class PantallaCarpetas(QWidget):
    def __init__(self):
        super().__init__()
        self.hilo: QThread | None = None
        self.trabajo: _Trabajo | None = None
        self.inventarios: list[cc.Inventario] = []
        self.general: Path | None = None
        v = QVBoxLayout(self)
        titulo = QLabel("Ordenar carpetas de convenio")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel(
            "Elija la carpeta de un convenio (ej. 33-PSM-2020_AMBUQUI) o la carpeta CONVENIOS entera. "
            "El programa lee todos los PDF (también los escaneados grandes), separa los documentos y los "
            "compara: dice qué tiene cada convenio y dónde, qué falta del checklist A01-A13 y qué archivos "
            "están repetidos. Deja un Excel de inventario en 00_CONTROL. Los Word y Excel de análisis no "
            "se tocan. Lo repetido solo se mueve si usted lo marca, a _REPETIDOS_cuarentena (se puede "
            "devolver, o borrar para siempre cuando quiera).")
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("Carpeta:"))
        self.e_carpeta = QLineEdit()
        self.e_carpeta.setPlaceholderText("…\\TRABAJO PARTICIPACION CIUDADANA\\CONVENIOS")
        fila.addWidget(self.e_carpeta, 1)
        b = QPushButton("Elegir…")
        b.clicked.connect(self._elegir)
        fila.addWidget(b)
        self.b_detener = _boton("Detener")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self._detener)
        self.b_revisar = _boton("Revisar", principal=True)
        self.b_revisar.clicked.connect(self._revisar)
        fila.addWidget(self.b_detener)
        fila.addWidget(self.b_revisar)
        v.addLayout(fila)
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        self.lbl.setObjectName("resumen")
        v.addWidget(self.lbl)

        self.t_conv = QTableWidget(0, 7)
        self.t_conv.setHorizontalHeaderLabels(["Convenio", "PDF", "Págs.", "Documentos", "Repetidos",
                                               "Falta del checklist", "En cuarentena"])
        h = self.t_conv.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.ResizeToContents)
        h.setSectionResizeMode(5, QHeaderView.Stretch)
        self.t_conv.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t_conv.setSelectionMode(QAbstractItemView.SingleSelection)
        self.t_conv.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t_conv.verticalHeader().setVisible(False)
        self.t_conv.itemSelectionChanged.connect(self._mostrarRepetidos)
        v.addWidget(self.t_conv, 1)

        v.addWidget(QLabel("Archivos repetidos del convenio elegido (los idénticos vienen marcados; los de «mismo contenido» revíselos y márquelos usted):"))
        self.t_rep = QTableWidget(0, 4)
        self.t_rep.setHorizontalHeaderLabels(["Archivo que sobra", "Ya está en", "Por qué", "Tamaño"])
        h = self.t_rep.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.Stretch)
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        h.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        h.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.t_rep.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t_rep.verticalHeader().setVisible(False)
        v.addWidget(self.t_rep, 1)

        fila2 = QHBoxLayout()
        self.b_excel = _boton("Abrir inventario Excel")
        self.b_abrir = _boton("Abrir carpeta del convenio")
        self.b_mover = _boton("Mover marcados a cuarentena", principal=True)
        self.b_devolver = _boton("Devolver la cuarentena")
        self.b_borrar = _boton("Borrar la cuarentena para siempre…")
        for x in (self.b_excel, self.b_abrir, self.b_mover, self.b_devolver, self.b_borrar):
            x.setEnabled(False)
            fila2.addWidget(x)
        self.b_excel.clicked.connect(lambda: self._actual() and self._actual().excel
                                     and self._abrir(self._actual().excel))
        self.b_abrir.clicked.connect(lambda: self._actual() and self._abrir(self._actual().carpeta))
        self.b_mover.clicked.connect(self._mover)
        self.b_devolver.clicked.connect(self._devolver)
        self.b_borrar.clicked.connect(self._borrar)
        v.addLayout(fila2)

        self.e_carpeta.setText(leer_json(PREFS).get("carpeta", ""))

    # ------------------------------------------------------------------ utilidades
    @staticmethod
    def _abrir(ruta):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def _actual(self) -> cc.Inventario | None:
        filas = self.t_conv.selectionModel().selectedRows() if self.t_conv.selectionModel() else []
        if not filas or filas[0].row() >= len(self.inventarios):
            return None
        return self.inventarios[filas[0].row()]

    def _elegir(self):
        r = QFileDialog.getExistingDirectory(self, "Carpeta del convenio o carpeta CONVENIOS",
                                             self.e_carpeta.text().strip() or str(Path.home()))
        if r:
            self.e_carpeta.setText(r)

    def ocupado(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()

    # ------------------------------------------------------------------ revisar
    def _revisar(self):
        raiz = self.e_carpeta.text().strip()
        if not raiz or not Path(raiz).is_dir():
            QMessageBox.information(self, "Falta la carpeta", "Elija la carpeta de un convenio o la carpeta CONVENIOS.")
            return
        guardar_json(PREFS, {"carpeta": raiz})
        self.b_revisar.setEnabled(False)
        self.b_detener.setEnabled(True)
        self.lbl.setText("Empezando… (la primera vez el OCR de los escaneados tarda; después usa lo ya leído)")
        self.hilo = QThread(self)
        self.trabajo = _Trabajo(raiz)
        self.trabajo.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajo.ejecutar)
        self.trabajo.avance.connect(self.lbl.setText)
        self.trabajo.terminado.connect(self._alTerminar)
        self.trabajo.fallo.connect(self._alFallar)
        self.trabajo.terminado.connect(self.hilo.quit)
        self.trabajo.fallo.connect(self.hilo.quit)
        self.hilo.finished.connect(self.trabajo.deleteLater)
        self.hilo.start()

    def _detener(self):
        if self.trabajo:
            self.trabajo.parar.set()
            self.lbl.setText("Deteniendo… (lo ya leído queda guardado)")

    def _alFallar(self, msg: str):
        self.b_revisar.setEnabled(True)
        self.b_detener.setEnabled(False)
        if not msg:
            self.lbl.setText("Detenido. Lo ya leído queda guardado para la próxima vez.")
            return
        self.lbl.setText("")
        QMessageBox.critical(self, "No se pudo revisar", msg)

    def _alTerminar(self, r: dict):
        self.b_revisar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.inventarios, self.general = r["inventarios"], r["general"]
        rep = sum(len(i.repetidos) for i in self.inventarios)
        texto = (f"Listo: {len(self.inventarios)} convenio(s), {sum(len(i.docs) for i in self.inventarios)} "
                 f"documentos, {rep} archivos repetidos. Elija un convenio para ver sus repetidos. El detalle "
                 "(qué hay, dónde y qué falta) está en el inventario Excel de cada convenio")
        texto += f" y el resumen de todos en «{self.general.name}»." if self.general else "."
        if r["avisos"]:
            texto += " Ojo: " + "; ".join(r["avisos"]) + "."
        self.lbl.setText(texto)
        self._llenarConvenios()

    def _llenarConvenios(self, fila: int = 0):
        self.t_conv.setRowCount(0)
        for inv in self.inventarios:
            i = self.t_conv.rowCount()
            self.t_conv.insertRow(i)
            faltan = [c["id"] for c in inv.checklist if c["estado"] != "Está"]
            cuar = sum(n for _, n, _ in cc.sesionesCuarentena(inv.carpeta))
            for col, val in enumerate([inv.convenio, len(inv.pdfs), inv.paginas, len(inv.docs), len(inv.repetidos),
                                       ", ".join(faltan) or "nada", cuar or ""]):
                it = QTableWidgetItem(str(val))
                it.setToolTip(str(inv.carpeta) if col == 0 else str(val))
                if col == 4 and inv.repetidos:
                    it.setForeground(QColor("#C62828"))
                self.t_conv.setItem(i, col, it)
        if self.inventarios:
            self.t_conv.selectRow(min(fila, len(self.inventarios) - 1))
        self._mostrarRepetidos()

    def _mostrarRepetidos(self):
        inv = self._actual()
        self.t_rep.setRowCount(0)
        for x in (inv.repetidos if inv else []):
            i = self.t_rep.rowCount()
            self.t_rep.insertRow(i)
            for col, val in enumerate([x.quitar, x.conservar, x.motivo, _kb(x.tam)]):
                it = QTableWidgetItem(val)
                it.setToolTip(val)
                if col == 0:
                    it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
                    # identico byte a byte: seguro; "mismo contenido" es por texto: que lo marque el usuario
                    it.setCheckState(Qt.Checked if x.motivo == "archivo idéntico" else Qt.Unchecked)
                self.t_rep.setItem(i, col, it)
        hay_cuar = bool(inv and cc.sesionesCuarentena(inv.carpeta))
        self.b_excel.setEnabled(bool(inv and inv.excel))
        self.b_abrir.setEnabled(bool(inv))
        self.b_mover.setEnabled(bool(inv and inv.repetidos))
        self.b_devolver.setEnabled(hay_cuar)
        self.b_borrar.setEnabled(hay_cuar)

    # ------------------------------------------------------------------ cuarentena
    def _mover(self):
        inv = self._actual()
        if not inv:
            return
        marcados = [inv.repetidos[i] for i in range(self.t_rep.rowCount())
                    if self.t_rep.item(i, 0).checkState() == Qt.Checked]
        if not marcados:
            return
        movidos, fallidos, _ = cc.moverRepetidos(inv, marcados)
        inv.repetidos = [x for x in inv.repetidos if x.quitar not in set(movidos)]
        msg = f"{len(movidos)} archivo(s) movidos a {cc.CUARENTENA} dentro del convenio. Puede devolverlos."
        if fallidos:
            msg += " No se movieron: " + "; ".join(f"{Path(r).name} ({m})" for r, m in fallidos[:5])
        self.lbl.setText(msg)
        self._llenarConvenios(self.t_conv.currentRow())

    def _devolver(self):
        inv = self._actual()
        if not inv:
            return
        n, fallos = cc.devolverCuarentena(inv.carpeta)
        self.lbl.setText(f"{n} archivo(s) devueltos a su lugar." + (
            f" No se pudieron devolver {len(fallos)}." if fallos else " Pulse Revisar para actualizar la lista."))
        self._llenarConvenios(self.t_conv.currentRow())

    def _borrar(self):
        inv = self._actual()
        if not inv:
            return
        ses = cc.sesionesCuarentena(inv.carpeta)
        n, b = sum(x[1] for x in ses), sum(x[2] for x in ses)
        if QMessageBox.warning(
                self, "Borrar para siempre",
                f"Se borrarán PARA SIEMPRE {n} archivo(s) ({_kb(b)}) de la cuarentena del convenio "
                f"{inv.convenio}. No van a la Papelera y no se pueden recuperar.\n\n¿Borrar?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        borrados = cc.borrarCuarentena(inv.carpeta)
        self.lbl.setText(f"{borrados} archivo(s) borrados para siempre de la cuarentena de {inv.convenio}.")
        self._llenarConvenios(self.t_conv.currentRow())
