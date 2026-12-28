"""Pantalla "Buscar procesos en el SERCOP" (pedido de David 2026-12-18): con el Excel REGISTRO
MAESTRO y el informe Word del convenio busca en el portal de compras públicas los procesos de
ese convenio: desde su año, en su parroquia y con las palabras de sus obras. El motor está en
salida/sercop_convenio.py. Desde 2026-12-28 lo principal es buscar SOLO con el convenio (PDF): de él
salen la fecha y la parroquia que contrata (salida/sercop_desde_convenio.py). No modifica ningún archivo del convenio: deja un Excel nuevo."""
from __future__ import annotations

import datetime as _dt
import threading
from pathlib import Path

from PySide6.QtCore import QDate, QObject, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QDateEdit, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QRadioButton, QSpinBox,
    QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from gui.herramientas_comun import carpeta_datos, guardar_json, leer_json, log_error, ponerTexto, rutaPaso
from salida import sercop_archivos as A
from salida import sercop_convenio as S
from salida import sercop_desde_convenio as C

PREFS = "buscar_sercop.json"
COLOR = {S.DEL_CONVENIO: "#2E7D32", S.MUY_PROBABLE: "#33691E", S.POSIBLE: "#EF6C00", S.POCO: "#757575"}


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    if principal:
        b.setObjectName("principal")
    return b


def _conPdf(r: dict, convenio: Path | None) -> None:
    """Lo ya bajado del portal para cada proceso (SERCOP_DESCARGAS\\decisiones.json del convenio)."""
    if convenio is None or not (Path(convenio) / A.DESCARGAS / "decisiones.json").exists():
        return
    reg = A.Descargas(convenio)
    for p in r.get("procesos", []):
        res = reg.resumen(p["codigo"] or p["ocid"])
        p["pdf_sirven"], p["acta_bajada"], p["pdf_pendientes"] = res["sirven"], res["acta"], res["pendientes"]


class _Trabajo(QObject):
    avance = Signal(str)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, datos: S.DatosConvenio, carpeta_salida: Path, convenio: Path | None = None):
        super().__init__()
        self.datos = datos
        self.carpeta_salida = carpeta_salida
        self.convenio = convenio
        self.parar = threading.Event()

    def ejecutar(self):
        try:
            motor = C if isinstance(self.datos, C.DatosDelConvenio) else S
            r = motor.buscarProcesos(self.datos, Path(carpeta_datos()) / "sercop", avance=self.avance.emit,
                                     detener=self.parar.is_set)
            _conPdf(r, self.convenio)
            for t in r.get("detalle_errores", []):
                log_error(f"SERCOP ({self.datos.convenio}): {t}")
            # sin conexión no se deja un Excel con «0 procesos» que parezca un resultado
            r["excel"] = (None if r.get("sin_conexion") and not r["procesos"]
                          else motor.guardarExcel(self.datos, r, self.carpeta_salida))
            self.terminado.emit(r)
        except Exception as e:  # se muestra al usuario
            self.fallo.emit(str(e) or type(e).__name__)


class _Lectura(QObject):
    """Lee el PDF del convenio aparte (si es escaneado pasa OCR y tarda)."""
    avance = Signal(str)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, ruta: str):
        super().__init__()
        self.ruta = ruta
        self.parar = threading.Event()

    def ejecutar(self):
        try:
            self.terminado.emit(C.leerConvenio(self.ruta, avance=self.avance.emit, cancelado=self.parar.is_set))
        except Exception as e:  # se muestra al usuario
            self.fallo.emit("" if type(e).__name__ == "CanceladoPorUsuario" else str(e) or type(e).__name__)


class PantallaSercop(QWidget):
    def __init__(self):
        super().__init__()
        self.hilo: QThread | None = None
        self.trabajo: _Trabajo | None = None
        self.ultimo: dict | None = None
        self.datos: S.DatosConvenio | None = None
        self._leido: tuple = ("-", "-")
        self._conv: C.DatosDelConvenio | None = None      # lo leído del PDF del convenio
        self._docs: S.DatosConvenio | None = None         # lo leído del Excel y el Word
        self._buscarAlLeer = False
        self._seguir = False
        self._buscado: S.DatosConvenio | None = None      # con qué se hizo la última búsqueda
        v = QVBoxLayout(self)
        titulo = QLabel("Buscar procesos en el SERCOP")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        self.ayuda = QLabel("")
        self.ayuda.setWordWrap(True)
        v.addWidget(self.ayuda)

        modos = QHBoxLayout()
        modos.addWidget(QLabel("Buscar con:"))
        self.r_convenio = QRadioButton("Solo el convenio (PDF)")
        self.r_docs = QRadioButton("El Excel maestro y el informe Word")
        self.r_convenio.setChecked(True)
        self.g_modo = QButtonGroup(self)
        for b in (self.r_convenio, self.r_docs):
            self.g_modo.addButton(b)
            modos.addWidget(b)
        modos.addStretch()
        v.addLayout(modos)

        g = QGroupBox("Documentos del convenio")
        f = QFormLayout(g)
        self.f_docs = f
        self.e_convenio = QLineEdit()
        self.e_convenio.setPlaceholderText("El PDF del convenio firmado (puede ser escaneado)")
        fila = QHBoxLayout()
        self.b_convenio = QPushButton("Elegir…")
        self.b_convenio.clicked.connect(self._elegirConvenio)
        self.e_convenio.textChanged.connect(self._cambioConvenio)
        fila.addWidget(self.e_convenio, 1)
        fila.addWidget(self.b_convenio)
        self.w_convenio = QWidget()
        fila.setContentsMargins(0, 0, 0, 0)
        self.w_convenio.setLayout(fila)
        f.addRow("Convenio:", self.w_convenio)
        self.e_excel = QLineEdit()
        self.e_excel.setPlaceholderText("REGISTRO MAESTRO .xlsx")
        self.e_word = QLineEdit()
        self.e_word.setPlaceholderText("Informe técnico .docx")
        for campo, texto, filtro in ((self.e_excel, "Excel:", "Excel (*.xlsx *.xlsm)"),
                                     (self.e_word, "Word:", "Word (*.docx)")):
            fila = QHBoxLayout()
            fila.setContentsMargins(0, 0, 0, 0)
            b = QPushButton("Elegir…")
            b.clicked.connect(lambda _=False, c=campo, fl=filtro: self._elegir(c, fl))
            campo.editingFinished.connect(self._leerDatos)
            fila.addWidget(campo, 1)
            fila.addWidget(b)
            w = QWidget()
            w.setLayout(fila)
            f.addRow(texto, w)
            if campo is self.e_excel:
                self.w_excel = w
            else:
                self.w_word = w
        v.addWidget(g)

        g2 = QGroupBox("Qué se va a buscar")
        f2 = QFormLayout(g2)
        self.lbl_conv = QLabel("Elija el Excel o el Word del convenio.")
        self.lbl_conv.setWordWrap(True)
        f2.addRow(self.lbl_conv)
        self.d_firma = QDateEdit()
        self.d_firma.setCalendarPopup(True)
        self.d_firma.setDisplayFormat("dd/MM/yyyy")
        self.d_firma.setDateRange(QDate(2010, 1, 1), QDate(2035, 12, 31))
        self.d_firma.setToolTip("Lo contratado antes de esta fecha no se pudo pagar con el convenio.")
        self.d_firma.dateChanged.connect(self._cambioFirma)
        f2.addRow("Convenio firmado el:", self.d_firma)
        self.f_buscar = f2
        anios = QHBoxLayout()
        self.s_desde, self.s_hasta = QSpinBox(), QSpinBox()
        for s in (self.s_desde, self.s_hasta):
            s.setRange(2010, 2035)
        anios.addWidget(QLabel("Desde"))
        anios.addWidget(self.s_desde)
        anios.addWidget(QLabel("hasta"))
        anios.addWidget(self.s_hasta)
        anios.addStretch()
        f2.addRow("Años:", anios)
        self.e_parroquia = QLineEdit()
        self.e_parroquia.setPlaceholderText("ej. Ambuquí")
        self.l_parroquia = QLabel("Parroquia:")
        f2.addRow(self.l_parroquia, self.e_parroquia)
        self.t_palabras = QPlainTextEdit()
        self.t_palabras.setPlaceholderText("Una palabra o código por línea")
        self.t_palabras.setFixedHeight(110)
        f2.addRow("Palabras y códigos:", self.t_palabras)
        v.addWidget(g2)

        fila3 = QHBoxLayout()
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        self.lbl.setObjectName("resumen")
        fila3.addWidget(self.lbl, 1)
        self.b_detener = _boton("Detener")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self._detener)
        self.b_buscar = _boton("Buscar en el SERCOP", principal=True)
        self.b_buscar.clicked.connect(self._buscar)
        fila3.addWidget(self.b_detener)
        fila3.addWidget(self.b_buscar)
        v.addLayout(fila3)

        self.tabla = QTableWidget(0, 8)
        self.tabla.setHorizontalHeaderLabels(["Qué tan seguro", "Código", "Objeto en el SERCOP",
                                              "Por qué se relaciona", "Etapa", "¿Acta?", "Fecha", "Monto"])
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(2, QHeaderView.Stretch)
        h.setSectionResizeMode(3, QHeaderView.Stretch)
        self.tabla.setColumnWidth(0, 130)
        self.tabla.setColumnWidth(1, 170)
        self.tabla.setColumnWidth(4, 190)
        self.tabla.setColumnWidth(5, 110)
        self.tabla.setWordWrap(True)
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.cellDoubleClicked.connect(self._copiarCodigo)
        v.addWidget(self.tabla, 1)

        fila4 = QHBoxLayout()
        fila4.addStretch()
        self.b_pdf = _boton("Bajar PDF del proceso…")
        self.b_pdf.setToolTip("Abre el portal del SERCOP con el proceso elegido en la lista, baja solo sus PDF y "
                              "le deja decidir: «Sí me sirve» lo pasa a 01_HABILITANTES, «No es» lo borra.")
        self.b_pdf.setEnabled(False)
        self.b_pdf.clicked.connect(self._bajarPdf)
        fila4.addWidget(self.b_pdf)
        self.b_excel = _boton("Abrir Excel de procesos")
        self.b_excel.setEnabled(False)
        self.b_excel.clicked.connect(lambda: self.ultimo and self._abrir(self.ultimo["excel"]))
        fila4.addWidget(self.b_excel)
        v.addLayout(fila4)

        prefs = leer_json(PREFS)
        self.e_convenio.setText(prefs.get("convenio", ""))
        self.r_docs.setChecked(prefs.get("modo") == "docs")
        self.e_excel.setText(prefs.get("excel", ""))
        self.e_word.setText(prefs.get("word", ""))
        self._leerDatos()
        self.r_convenio.toggled.connect(self._cambioModo)
        self._cambioModo()

    # -------------------------------------------------------------- buscar solo con el convenio
    def _soloConvenio(self) -> bool:
        return self.r_convenio.isChecked()

    def _cambioModo(self, *_):
        solo = self._soloConvenio()
        self.ayuda.setText(
            "Elija el PDF del convenio. De ahí salen la fecha de firma y la parroquia que contrata, y el programa "
            "trae lo que esa parroquia contrató en el SERCOP desde ese día: lo que se pudo pagar con el convenio, "
            "de lo más a lo menos probable. Necesita internet; lo ya consultado queda guardado." if solo else
            "Con el Excel REGISTRO MAESTRO y el informe Word del convenio (no hace falta tener los dos) el programa "
            "saca el año, la parroquia, los códigos de proceso y los nombres de las obras, y busca solo eso. "
            "Necesita internet; lo ya consultado queda guardado.")
        self.f_docs.setRowVisible(self.w_convenio, solo)
        self.f_docs.setRowVisible(self.w_excel, not solo)
        self.f_docs.setRowVisible(self.w_word, not solo)
        self.f_buscar.setRowVisible(self.d_firma, solo)
        self.s_desde.setEnabled(not solo)       # con el convenio, el año sale de la fecha de firma
        self.l_parroquia.setText("Parroquia que contrata:" if solo else "Parroquia:")
        self._mostrar(self._conv if solo else self._docs)

    def _elegirConvenio(self):
        inicio = self.e_convenio.text() or self.e_excel.text() or self.e_word.text()
        ruta, _ = QFileDialog.getOpenFileName(self, "Elegir el convenio", str(Path(inicio).parent) if inicio else "",
                                              "Convenio (*.pdf *.docx)")
        if ruta:
            self.e_convenio.setText(str(Path(ruta)))
            self._leerConvenio()

    def _cambioConvenio(self, *_):
        """Otro PDF: lo leído del anterior ya no vale."""
        if self._conv is not None and self._conv.archivo != self.e_convenio.text().strip():
            self._conv = None
        if self._soloConvenio():
            self._mostrar(self._conv)

    def _cambioFirma(self, fecha: QDate):
        if self._soloConvenio():
            corre = self.s_hasta.value() - self.s_desde.value()
            self.s_desde.setValue(fecha.year())
            self.s_hasta.setValue(max(fecha.year(), min(QDate.currentDate().year(), fecha.year() + max(0, corre))))

    def _leerConvenio(self, y_buscar: bool = False):
        ruta = self.e_convenio.text().strip()
        if self.ocupado():
            return
        if not ruta or not Path(ruta).is_file():
            QMessageBox.information(self, "Falta el convenio", "Elija el PDF del convenio.")
            return
        self._buscarAlLeer = y_buscar
        self.b_buscar.setEnabled(False)
        self.b_convenio.setEnabled(False)
        self.b_detener.setEnabled(True)
        self.lbl.setStyleSheet("")
        self.lbl.setText("Leyendo el convenio…")
        self._lanzar(_Lectura(ruta), self._alLeer, self._alFallarLectura)

    def _finLectura(self):
        self.b_buscar.setEnabled(True)
        self.b_convenio.setEnabled(True)
        self.b_detener.setEnabled(False)

    def _alFallarLectura(self, msg: str):
        self._finLectura()
        self.lbl.setText("")
        if msg:
            QMessageBox.critical(self, "No se pudo leer el convenio", msg)

    def _alLeer(self, d: C.DatosDelConvenio):
        self._finLectura()
        if d.archivo != str(Path(self.e_convenio.text().strip())):
            return                              # se cambió de convenio mientras se leía
        d.archivo = self.e_convenio.text().strip()
        self._conv = d
        if not self._soloConvenio():
            return
        self._mostrar(d)
        if self._buscarAlLeer and not d.avisos:
            self._seguir = True                 # sigue cuando el hilo de la lectura haya cerrado
        else:
            self.lbl.setText("Revise la fecha y la parroquia, y pulse «Buscar en el SERCOP».")

    def _mostrar(self, d: S.DatosConvenio | None):
        """Pone en los campos lo que se leyó de los documentos."""
        self.datos = d
        solo = self._soloConvenio()
        if d is None:
            self.lbl_conv.setText("Elija el PDF del convenio y pulse «Buscar en el SERCOP»." if solo else
                                  "Elija el Excel o el Word del convenio.")
            self.e_parroquia.setText("")
            self.t_palabras.setPlainText("")
            return
        if solo:
            if d.suscripcion:
                self.d_firma.setDate(QDate(d.suscripcion.year, d.suscripcion.month, d.suscripcion.day))
            texto = f"Convenio <b>{d.convenio or '¿?'}</b>"
            texto += f", ${d.monto:,.2f}" if d.monto else ", monto sin leer"
            texto += f", plazo {d.plazo}" if d.plazo else ""
            texto += f". {len(d.obras)} obra(s) nombradas en el convenio."
            if d.modalidad == "B":
                texto += " Contrata la Prefectura: se busca lo que hizo en esa parroquia."
        else:
            texto = (f"Convenio <b>{d.convenio or '¿?'}</b>: {len(d.codigos)} código(s) de proceso y "
                     f"{len(d.obras)} obra(s) nombradas en sus documentos.")
            if d.modalidad == "B":
                texto += " Modalidad B: también se busca en la Prefectura."
        if d.desde:
            self.s_desde.setValue(d.desde)
            self.s_hasta.setValue(d.hasta)
        self.e_parroquia.setText(S.PARROQUIAS.get(d.parroquia, d.parroquia).title())
        self.t_palabras.setPlainText("\n".join(d.codigos + d.palabras))
        if d.avisos:
            texto += "<br><span style='color:#C62828'>" + " ".join(d.avisos) + "</span>"
        self.lbl_conv.setText(texto)

    def _lanzar(self, trabajo, al_terminar, al_fallar):
        self.hilo = QThread(self)
        self.trabajo = trabajo
        self._seguir = False
        trabajo.moveToThread(self.hilo)
        self.hilo.started.connect(trabajo.ejecutar)
        trabajo.avance.connect(self.lbl.setText)
        trabajo.terminado.connect(al_terminar)
        trabajo.fallo.connect(al_fallar)
        trabajo.terminado.connect(self.hilo.quit)
        trabajo.fallo.connect(self.hilo.quit)
        self.hilo.finished.connect(trabajo.deleteLater)
        self.hilo.finished.connect(self._alCerrarHilo)
        self.hilo.start()

    def _alCerrarHilo(self):
        if self.hilo is not None:
            self.hilo.wait(5000)                # «finished» llega un instante antes de que cierre
        if self._seguir:
            self._seguir = False
            self._buscar()

    # -------------------------------------------------------------- acciones
    @staticmethod
    def _abrir(ruta):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def _elegir(self, campo: QLineEdit, filtro: str):
        inicio = campo.text() or self.e_excel.text() or self.e_word.text()
        ruta, _ = QFileDialog.getOpenFileName(self, "Elegir documento del convenio",
                                              str(Path(inicio).parent) if inicio else "", filtro)
        if ruta:
            campo.setText(str(Path(ruta)))
            self._leerDatos()

    def _rutas(self) -> tuple[str | None, str | None]:
        ex, wd = self.e_excel.text().strip(), self.e_word.text().strip()
        return (ex if ex and Path(ex).is_file() else None), (wd if wd and Path(wd).is_file() else None)

    def _leerDatos(self):
        ex, wd = self._rutas()
        if (ex, wd) == self._leido:      # mismos documentos: no pisar lo que usted cambió
            return
        self._leido = (ex, wd)
        self._docs = S.datosDelConvenio(ex, wd) if ex or wd else None
        if not self._soloConvenio():
            self._mostrar(self._docs)

    def _datosEditados(self) -> S.DatosConvenio | None:
        d = self.datos
        if d is None:
            return None
        lineas = [x.strip() for x in self.t_palabras.toPlainText().splitlines() if x.strip()]
        d.codigos = [x.upper() for x in lineas if S.codigos_en(x)]
        d.palabras = [S.norm(x) for x in lineas if not S.codigos_en(x) and S.norm(x)]
        d.parroquia = S.parroquia_en(self.e_parroquia.text()) or S.norm(self.e_parroquia.text())
        if isinstance(d, C.DatosDelConvenio):
            f = self.d_firma.date()
            C.cambiarFirma(d, _dt.date(f.year(), f.month(), f.day()))
            if d.parroquia:                     # ya la escribió usted
                d.avisos = [a for a in d.avisos if "con qué parroquia" not in a]
        d.desde, d.hasta = self.s_desde.value(), max(self.s_desde.value(), self.s_hasta.value())
        return d

    def _buscar(self):
        if self.ocupado():
            return
        ex, wd = self._rutas()
        solo, conv = self._soloConvenio(), self.e_convenio.text().strip()
        if solo and self._conv is None:         # todavía no se leyó: se lee y sigue solo
            self._leerConvenio(y_buscar=True)
            return
        d = self._datosEditados()
        if d is None:
            QMessageBox.information(self, "Faltan los documentos",
                                    "Elija el Excel REGISTRO MAESTRO o el informe Word del convenio.")
            return
        if not d.parroquia:
            QMessageBox.information(self, "Falta la parroquia", "Escriba la parroquia del convenio.")
            return
        if not d.codigos and not d.palabras:
            QMessageBox.information(self, "Faltan palabras", "Escriba al menos una palabra o código.")
            return
        guardar_json(PREFS, {"excel": ex or "", "word": wd or "", "convenio": conv, "modo": "convenio" if solo else "docs"})
        self.b_buscar.setEnabled(False)
        self.b_detener.setEnabled(True)
        self.b_excel.setEnabled(False)
        self.b_pdf.setEnabled(False)
        self.tabla.setRowCount(0)
        self.ultimo = None
        self.lbl.setStyleSheet("")
        self.lbl.setText("Conectando con el portal del SERCOP…")
        self._buscado = d
        base = conv if solo else ex or wd
        self.convenio = A.carpetaConvenio(base)
        salida = C.carpetaSalida(base) if solo else Path(base).parent
        self._lanzar(_Trabajo(d, salida, self.convenio), self._alTerminar, self._alFallar)

    def _detener(self):
        if self.trabajo:
            self.trabajo.parar.set()
            self.lbl.setText("Deteniendo… (lo ya consultado queda guardado)")

    def _alFallar(self, msg: str):
        self.b_buscar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.lbl.setText("")
        QMessageBox.critical(self, "No se pudo buscar en el SERCOP", msg)

    def _alTerminar(self, r: dict):
        self.b_buscar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.ultimo = r
        if r.get("sin_conexion"):
            detalle = "\n".join(r.get("detalle_errores", [])[:4])
            self.lbl.setStyleSheet("color:#C62828; font-weight:bold;")
            self.lbl.setText("No se pudo conectar con el portal del SERCOP, así que todavía no se sabe qué "
                             "procesos hay. Revise el internet y vuelva a buscar.")
            QMessageBox.warning(self, "Sin conexión con el SERCOP",
                                "El programa no pudo llegar al portal de compras públicas por ningún camino "
                                "(Python, curl y PowerShell de Windows). No es que no haya procesos: no hubo "
                                "respuesta.\n\nPruebe abrir datosabiertos.compraspublicas.gob.ec en el "
                                "navegador. Si allí abre y aquí no, mande a Claude el archivo "
                                "logs\\herramientas_errores.log.\n\nDetalle:\n" + detalle)
            if not r["procesos"]:
                return
        else:
            self.lbl.setStyleSheet("")
        d = self._buscado
        solo = "anteriores" in r
        cuenta = {n: sum(1 for p in r["procesos"] if p["nivel"] == n) for n in S.ORDEN_NIVEL}
        texto = (f"{len(r['procesos'])} proceso(s): {cuenta[S.DEL_CONVENIO]} con el mismo código del convenio, "
                 f"{cuenta[S.MUY_PROBABLE]} muy probables, {cuenta[S.POSIBLE]} posibles y "
                 f"{cuenta[S.POCO]} poco probables.")
        if solo:
            texto = (f"{len(r['procesos'])} proceso(s) de la parroquia desde la firma del convenio: "
                     f"{cuenta[S.DEL_CONVENIO] + cuenta[S.MUY_PROBABLE]} muy probables, {cuenta[S.POSIBLE]} posibles y "
                     f"{cuenta[S.POCO]} poco probables.")
            if not r["procesos"] and not r["anteriores"] and not r["errores"] and not r["detenido"]:
                texto = ("El SERCOP contestó, pero no salió ningún proceso de esa parroquia en esos años. Revise la "
                         "parroquia o suba el año «hasta».")
                if r["ajenos"]:
                    texto += " Solo salieron otras entidades: " + "; ".join(r["ajenos"][:4]) + "."
            if r["suma"] and d is not None and d.monto:
                texto += f" Los muy probables suman ${r['suma']:,.2f}; el convenio es de ${d.monto:,.2f}."
            if r["anteriores"]:
                texto += f" {len(r['anteriores'])} anteriores a la firma quedan aparte en el Excel."
        if r["no_hallados"]:
            texto += f" No aparecieron: {', '.join(r['no_hallados'])}."
        if r["detenido"]:
            texto += " Se detuvo antes de terminar: vuelva a buscar para completar."
        elif r["errores"]:
            texto += (f" {r['errores']} consulta(s) sin respuesta del portal: vuelva a buscar más tarde "
                      "(lo ya consultado no se repite).")
        if r.get("excel"):
            texto += f" Guardado en «{Path(r['excel']).name}»."
        if r.get("sin_conexion"):
            texto = self.lbl.text() + " Abajo, lo que ya estaba guardado de antes: " + texto
        self.lbl.setText(texto)
        self._llenarTabla(r)
        self.b_excel.setEnabled(bool(r.get("excel")))
        self.b_pdf.setEnabled(bool(r["procesos"]))

    def _llenarTabla(self, r: dict):
        self.tabla.setRowCount(0)
        for p in r["procesos"]:
            i = self.tabla.rowCount()
            self.tabla.insertRow(i)
            monto = f"{p['monto']:,.2f}" if isinstance(p["monto"], float) else ""
            acta = p.get("acta", "")
            acta_corta = (f"Sí, bajada ({p['acta_bajada']})" if p.get("acta_bajada") else
                          f"{p['pdf_pendientes']} PDF por revisar" if p.get("pdf_pendientes") else
                          "Probablemente sí" if acta.startswith("Probablemente") else
                          "Todavía no" if acta.startswith("Todavía") else
                          "No aplica" if acta.startswith("No aplica") else "Ver en el portal")
            for c, val in enumerate([p["nivel"], p["codigo"] or p["ocid"], p.get("objeto") or p["descripcion"],
                                     " Ojo: ".join(x for x in [p.get("relacion", ""), p.get("nota") if "anteriores" in r
                                                               else ""] if x), p.get("etapa", ""), acta_corta, p["fecha"], monto]):
                it = QTableWidgetItem(str(val))
                if c == 2:
                    it.setToolTip(p["descripcion"] + (f"\nComprador: {p['comprador']}" if p["comprador"] else ""))
                if c in (3, 4, 5):
                    it.setToolTip("\n".join(x for x in [p.get("relacion", ""), "Etapa: " + p.get("etapa", ""),
                                                        "Adjudicado: " + p.get("adjudicado", ""),
                                                        "Contrato: " + (p.get("contrato") or "no"),
                                                        "Acta: " + acta] if x))
                if c == 0:
                    it.setForeground(QColor(COLOR.get(p["nivel"], "#000000")))
                    fnt = it.font()
                    fnt.setBold(True)
                    it.setFont(fnt)
                self.tabla.setItem(i, c, it)
        self.tabla.resizeRowsToContents()

    def _bajarPdf(self):
        if not self.ultimo or not self.ultimo.get("procesos"):
            return
        ex, wd = self._rutas()
        convenio = getattr(self, "convenio", None) or A.carpetaConvenio(
            self.e_convenio.text().strip() if self._soloConvenio() else ex or wd)
        fila = max(0, self.tabla.currentRow())
        try:
            from gui.sercop_archivos import VentanaArchivosSercop
            v = VentanaArchivosSercop(self.ultimo["procesos"], convenio, inicio=fila, parent=self)
        except ImportError as e:              # paquete sin navegador
            QMessageBox.warning(self, "Falta el navegador", f"Esta versión no trae el navegador interno ({e}).")
            return
        v.exec()
        if v.cambios:
            _conPdf(self.ultimo, convenio)
            self._llenarTabla(self.ultimo)
            if self._buscado is not None and self.ultimo.get("excel"):
                try:
                    motor = C if "anteriores" in self.ultimo else S
                    self.ultimo["excel"] = motor.guardarExcel(self._buscado, self.ultimo, Path(self.ultimo["excel"]).parent)
                except OSError as e:
                    log_error(f"SERCOP: no se pudo volver a guardar el Excel ({e})")

    def _copiarCodigo(self, fila: int, _col: int):
        it = self.tabla.item(fila, 1)
        if it:
            QGuiApplication.clipboard().setText(it.text())
            self.lbl.setText(f"Código «{it.text()}» copiado: péguelo en el buscador del portal con Ctrl+V.")

    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: el PDF del convenio, su Excel maestro y su informe Word."""
        if not self.ocupado() and carpeta and (forzar or not self.e_convenio.text().strip()):
            pdf = C.buscarPdfConvenio(carpeta)
            ponerTexto(self.e_convenio, str(pdf) if pdf else "", forzar)
        ponerTexto(self.e_excel, rutaPaso(estado, "maestro"), forzar)
        ponerTexto(self.e_word, rutaPaso(estado, "informe"), forzar)
        self._leerDatos()

    def ocupado(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()

    def detener_y_esperar(self, ms: int = 30000) -> None:
        if self.ocupado():
            self.trabajo.parar.set()
            self.hilo.quit()
            self.hilo.wait(ms)
