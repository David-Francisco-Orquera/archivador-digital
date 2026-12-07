"""Pantalla "Revisar escaneado": se elige el PDF escaneado que se va armando con los
documentos de una carpeta de entrega y el programa dice cuales faltan todavia.
El motor esta en salida/escaneado.py. No modifica ningun archivo."""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QCheckBox, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QMessageBox, QPushButton, QRadioButton, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

from ocr.memoria_ocr import rutaCache
from gui.herramientas_comun import ponerTexto, rutaPaso
from gui.herramientas_comun import guardar_json, leer_json
from salida.entrega import SUFIJO_INFORME
from salida.escaneado import (ESTA, FALTA, INCOMPLETO, NO_COMPARABLE, REVISAR, juntarFaltantes,
                              ordenarEsperados, rangos, revisarEscaneado)

COLOR = {ESTA: "#2E7D32", INCOMPLETO: "#EF6C00", REVISAR: "#AD1457", NO_COMPARABLE: "#1565C0",
         FALTA: "#C62828"}
PREFS = "revisar_escaneado.json"


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    if principal:
        b.setObjectName("principal")
    return b


class _Trabajo(QObject):
    avance = Signal(str)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, kwargs):
        super().__init__()
        self.kwargs = kwargs
        self.parar = threading.Event()

    def ejecutar(self):
        try:
            r = revisarEscaneado(avance=self.avance.emit, cancelado=self.parar.is_set,
                                 cache_ruta=str(rutaCache()), **self.kwargs)
            self.terminado.emit(r)
        except Exception as e:  # se muestra al usuario
            if type(e).__name__ == "CanceladoPorUsuario":
                self.fallo.emit("")
            else:
                self.fallo.emit(str(e) or type(e).__name__)


class PantallaEscaneado(QWidget):
    def __init__(self):
        super().__init__()
        self.hilo: QThread | None = None
        self.trabajo: _Trabajo | None = None
        self.ultimo: dict | None = None
        v = QVBoxLayout(self)
        titulo = QLabel("Revisar escaneado")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel("Elija el PDF que está escaneando (aunque sea solo imagen) y la carpeta de "
                       "entrega con la que lo está armando. El programa lee el escaneado (OCR), lo "
                       "compara con cada documento de la carpeta y le dice cuáles ya están, cuáles "
                       "están incompletos y cuáles le faltan. Puede volver a revisarlo cada vez que "
                       "agregue hojas: las páginas ya leídas no se vuelven a leer.")
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        g = QGroupBox("Datos")
        f = QFormLayout(g)
        fila = QHBoxLayout()
        self.e_escaneado = QLineEdit()
        self.e_escaneado.setPlaceholderText("PDF escaneado")
        b = QPushButton("Elegir…")
        b.clicked.connect(self._elegirEscaneado)
        fila.addWidget(self.e_escaneado, 1)
        fila.addWidget(b)
        f.addRow("Escaneado:", fila)

        tipo = QHBoxLayout()
        self.r_carpeta = QRadioButton("Carpeta de entrega (recomendado)")
        self.r_indice = QRadioButton("Índice .docx / .xlsx (solo por número y fecha)")
        self.r_carpeta.setChecked(True)
        grupo = QButtonGroup(self)
        grupo.addButton(self.r_carpeta)
        grupo.addButton(self.r_indice)
        tipo.addWidget(self.r_carpeta)
        tipo.addWidget(self.r_indice)
        tipo.addStretch()
        f.addRow("Comparar con:", tipo)

        fila2 = QHBoxLayout()
        self.e_lista = QLineEdit()
        self.e_lista.setPlaceholderText("carpeta de entrega creada en la pantalla 4")
        b2 = QPushButton("Elegir…")
        b2.clicked.connect(self._elegirLista)
        fila2.addWidget(self.e_lista, 1)
        fila2.addWidget(b2)
        f.addRow("Carpeta o índice:", fila2)
        self.c_pendientes = QCheckBox("Buscar también los documentos FÍSICOS y no encontrados del "
                                      "informe de la entrega (por su número, fecha y monto)")
        self.c_pendientes.setChecked(True)
        f.addRow(self.c_pendientes)
        self.r_carpeta.toggled.connect(self._cambioTipo)
        v.addWidget(g)

        fila3 = QHBoxLayout()
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        self.lbl.setObjectName("resumen")
        fila3.addWidget(self.lbl, 1)
        self.b_detener = _boton("Detener")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self._detener)
        self.b_revisar = _boton("Revisar escaneado", principal=True)
        self.b_revisar.clicked.connect(self._revisar)
        fila3.addWidget(self.b_detener)
        fila3.addWidget(self.b_revisar)
        v.addLayout(fila3)

        self.tabla = QTableWidget(0, 5)
        self.tabla.setHorizontalHeaderLabels(["N.º", "Documento", "Estado", "Págs. escaneado",
                                              "Detalle"])
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        h.setSectionResizeMode(4, QHeaderView.Stretch)
        self.tabla.setColumnWidth(0, 60)
        self.tabla.setColumnWidth(2, 110)
        self.tabla.setColumnWidth(3, 110)
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.cellDoubleClicked.connect(self._abrirFila)
        v.addWidget(self.tabla, 1)

        fila4 = QHBoxLayout()
        self.b_copiar = _boton("Copiar lista de faltantes")
        self.b_juntar = _boton("Juntar faltantes en un PDF para imprimir")
        self.b_informe = _boton("Abrir informe")
        fila4.addStretch()
        for x in (self.b_copiar, self.b_juntar, self.b_informe):
            x.setEnabled(False)
            fila4.addWidget(x)
        self.b_copiar.clicked.connect(self._copiarFaltantes)
        self.b_juntar.clicked.connect(self._juntar)
        self.b_informe.clicked.connect(lambda: self.ultimo and self.ultimo["informe"]
                                       and self._abrir(self.ultimo["informe"]))
        v.addLayout(fila4)

        prefs = leer_json(PREFS)
        self.e_escaneado.setText(prefs.get("escaneado", ""))
        self.e_lista.setText(prefs.get("lista", ""))
        if prefs.get("tipo") == "indice":
            self.r_indice.setChecked(True)

    # -------------------------------------------------------------- acciones
    @staticmethod
    def _abrir(ruta):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def _cambioTipo(self):
        carpeta = self.r_carpeta.isChecked()
        self.c_pendientes.setEnabled(carpeta)
        self.e_lista.setPlaceholderText("carpeta de entrega creada en la pantalla 4" if carpeta
                                        else "índice .docx o .xlsx con una columna ARCHIVO")

    def _elegirEscaneado(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Elegir el PDF escaneado",
                                              str(Path(self.e_escaneado.text()).parent)
                                              if self.e_escaneado.text() else "",
                                              "Documentos PDF (*.pdf)")
        if ruta:
            self.e_escaneado.setText(str(Path(ruta)))

    def _elegirLista(self):
        inicio = self.e_lista.text() or str(Path(self.e_escaneado.text()).parent)
        if self.r_carpeta.isChecked():
            ruta = QFileDialog.getExistingDirectory(self, "Carpeta de entrega", inicio)
        else:
            ruta, _ = QFileDialog.getOpenFileName(self, "Índice de documentos", inicio,
                                                  "Índice (*.docx *.xlsx)")
        if ruta:
            self.e_lista.setText(str(Path(ruta)))
            if self.r_carpeta.isChecked():
                self.c_pendientes.setText(
                    "Buscar también los documentos FÍSICOS y no encontrados del informe de la "
                    "entrega (por su número, fecha y monto)"
                    + ("" if Path(ruta + SUFIJO_INFORME).is_file()
                       else " — esta carpeta no tiene informe al lado"))

    def _revisar(self):
        esc, lista = self.e_escaneado.text().strip(), self.e_lista.text().strip()
        if not esc or not Path(esc).is_file():
            QMessageBox.information(self, "Falta el escaneado", "Elija el PDF escaneado.")
            return
        carpeta = self.r_carpeta.isChecked()
        if not lista or (carpeta and not Path(lista).is_dir()) or (not carpeta and not Path(lista).is_file()):
            QMessageBox.information(self, "Falta la carpeta",
                                    "Elija la carpeta de entrega." if carpeta else "Elija el índice.")
            return
        guardar_json(PREFS, {"escaneado": esc, "lista": lista,
                             "tipo": "carpeta" if carpeta else "indice"})
        kwargs = {"escaneado": esc, "carpeta": lista if carpeta else None,
                  "indice": None if carpeta else lista,
                  "incluir_pendientes": self.c_pendientes.isChecked()}
        self.b_revisar.setEnabled(False)
        self.b_detener.setEnabled(True)
        for x in (self.b_copiar, self.b_juntar, self.b_informe):
            x.setEnabled(False)
        self.tabla.setRowCount(0)
        self.hilo = QThread(self)
        self.trabajo = _Trabajo(kwargs)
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
            self.lbl.setText("Detenido. Las páginas ya leídas quedan guardadas para la próxima vez.")
            return
        self.lbl.setText("")
        QMessageBox.critical(self, "No se pudo revisar el escaneado", msg)

    def _alTerminar(self, r: dict):
        self.b_revisar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.ultimo = r
        s = r["resumen"]
        texto = (f"Escaneado de {s['Páginas del escaneado']} página(s) comparado con "
                 f"{s['Documentos esperados']} documento(s): están {s['Están']}")
        if s["Incompletos"]:
            texto += f", incompletos {s['Incompletos']}"
        if s["Para revisar"]:
            texto += f", para revisar {s['Para revisar']}"
        texto += f", FALTAN {s['Faltan']}."
        if s["Páginas sin identificar"]:
            texto += (f" {s['Páginas sin identificar']} página(s) del escaneado no coinciden con "
                      "ningún documento (vea el informe).")
        self.lbl.setText(texto)
        for e in ordenarEsperados(r["esperados"]):
            i = self.tabla.rowCount()
            self.tabla.insertRow(i)
            valores = [e.numero, e.nombre, e.estado, rangos([j + 1 for j in e.paginasEscaneo()]),
                       e.detalle]
            for c, val in enumerate(valores):
                it = QTableWidgetItem(val)
                it.setToolTip(str(e.ruta) if c == 1 and e.ruta else val)
                if c == 2:
                    it.setForeground(QColor(COLOR.get(e.estado, "#000000")))
                    fnt = it.font()
                    fnt.setBold(True)
                    it.setFont(fnt)
                self.tabla.setItem(i, c, it)
        hay = any(e.estado in (FALTA, INCOMPLETO) for e in r["esperados"])
        self.b_copiar.setEnabled(hay)
        self.b_juntar.setEnabled(hay and any(e.ruta for e in r["esperados"]
                                             if e.estado in (FALTA, INCOMPLETO)))
        self.b_informe.setEnabled(bool(r["informe"]))

    def _filaEsperado(self, fila: int):
        if not self.ultimo:
            return None
        return ordenarEsperados(self.ultimo["esperados"])[fila]

    def _abrirFila(self, fila: int, _col: int):
        e = self._filaEsperado(fila)
        if e and e.ruta:
            self._abrir(e.ruta)

    def _copiarFaltantes(self):
        if not self.ultimo:
            return
        lineas = []
        for e in ordenarEsperados(self.ultimo["esperados"]):
            if e.estado == FALTA:
                lineas.append(f"{e.numero}  {e.nombre}")
            elif e.estado == INCOMPLETO:
                lineas.append(f"{e.numero}  {e.nombre}  (incompleto: {e.detalle.split('.')[0]})")
        QGuiApplication.clipboard().setText("\n".join(lineas))
        self.lbl.setText(f"Lista copiada ({len(lineas)} documento(s)): péguela donde quiera con Ctrl+V.")

    def _juntar(self):
        if not self.ultimo:
            return
        try:
            ruta, no = juntarFaltantes(self.ultimo)
        except Exception as e:
            QMessageBox.critical(self, "No se pudo juntar", str(e))
            return
        msg = ""
        if ruta:
            msg = f"Se creó «{ruta.name}» con los documentos que faltan (de los incompletos, solo las páginas que faltan)."
            self._abrir(ruta)
        if no:
            msg += "\n\nNo se incluyeron:\n" + "\n".join(no[:25])
        QMessageBox.information(self, "Faltantes", msg or "No hay nada que juntar.")

    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: su carpeta de entrega."""
        ponerTexto(self.e_lista, rutaPaso(estado, "entrega"), forzar)

    def ocupado(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()
