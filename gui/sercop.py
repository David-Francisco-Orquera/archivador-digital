"""Pantalla "Buscar procesos en el SERCOP" (pedido de David 2026-12-18): con el Excel REGISTRO
MAESTRO y el informe Word del convenio busca en el portal de compras públicas los procesos de
ese convenio: desde su año, en su parroquia y con las palabras de sus obras. El motor está en
salida/sercop_convenio.py. No modifica ningún archivo del convenio: deja un Excel nuevo."""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (
    QAbstractItemView, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QHeaderView, QLabel,
    QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QSpinBox, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget,
)

from gui.herramientas_comun import carpeta_datos, guardar_json, leer_json, log_error, ponerTexto, rutaPaso
from salida import sercop_archivos as A
from salida import sercop_convenio as S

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
            r = S.buscarProcesos(self.datos, Path(carpeta_datos()) / "sercop", avance=self.avance.emit,
                                 detener=self.parar.is_set)
            _conPdf(r, self.convenio)
            for t in r.get("detalle_errores", []):
                log_error(f"SERCOP ({self.datos.convenio}): {t}")
            # sin conexión no se deja un Excel con «0 procesos» que parezca un resultado
            r["excel"] = (None if r.get("sin_conexion") and not r["procesos"]
                          else S.guardarExcel(self.datos, r, self.carpeta_salida))
            self.terminado.emit(r)
        except Exception as e:  # se muestra al usuario
            self.fallo.emit(str(e) or type(e).__name__)


class PantallaSercop(QWidget):
    def __init__(self):
        super().__init__()
        self.hilo: QThread | None = None
        self.trabajo: _Trabajo | None = None
        self.ultimo: dict | None = None
        self.datos: S.DatosConvenio | None = None
        self._leido: tuple = ("-", "-")
        v = QVBoxLayout(self)
        titulo = QLabel("Buscar procesos en el SERCOP")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel("Con el Excel REGISTRO MAESTRO y el informe Word del convenio (los ya revisados, "
                       "no hace falta tener los dos) el programa saca el año, la parroquia, los códigos de "
                       "proceso y los nombres de las obras, y con eso busca en el portal de compras "
                       "públicas solo lo de ese convenio. Puede cambiar los años y las palabras antes de "
                       "buscar. Necesita internet; lo ya consultado queda guardado.")
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        g = QGroupBox("Documentos del convenio")
        f = QFormLayout(g)
        self.e_excel = QLineEdit()
        self.e_excel.setPlaceholderText("REGISTRO MAESTRO .xlsx")
        self.e_word = QLineEdit()
        self.e_word.setPlaceholderText("Informe técnico .docx")
        for campo, texto, filtro in ((self.e_excel, "Excel:", "Excel (*.xlsx *.xlsm)"),
                                     (self.e_word, "Word:", "Word (*.docx)")):
            fila = QHBoxLayout()
            b = QPushButton("Elegir…")
            b.clicked.connect(lambda _=False, c=campo, fl=filtro: self._elegir(c, fl))
            campo.editingFinished.connect(self._leerDatos)
            fila.addWidget(campo, 1)
            fila.addWidget(b)
            f.addRow(texto, fila)
        v.addWidget(g)

        g2 = QGroupBox("Qué se va a buscar")
        f2 = QFormLayout(g2)
        self.lbl_conv = QLabel("Elija el Excel o el Word del convenio.")
        self.lbl_conv.setWordWrap(True)
        f2.addRow(self.lbl_conv)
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
        f2.addRow("Parroquia:", self.e_parroquia)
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
        self.e_excel.setText(prefs.get("excel", ""))
        self.e_word.setText(prefs.get("word", ""))
        self._leerDatos()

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
        if not ex and not wd:
            self.datos = None
            self.lbl_conv.setText("Elija el Excel o el Word del convenio.")
            return
        d = S.datosDelConvenio(ex, wd)
        self.datos = d
        self.s_desde.setValue(d.desde)
        self.s_hasta.setValue(d.hasta)
        self.e_parroquia.setText(S.PARROQUIAS.get(d.parroquia, d.parroquia).title())
        self.t_palabras.setPlainText("\n".join(d.codigos + d.palabras))
        texto = (f"Convenio <b>{d.convenio or '¿?'}</b>: {len(d.codigos)} código(s) de proceso y "
                 f"{len(d.obras)} obra(s) nombradas en sus documentos.")
        if d.modalidad == "B":
            texto += " Modalidad B: también se busca en la Prefectura."
        if d.avisos:
            texto += "<br><span style='color:#C62828'>" + " ".join(d.avisos) + "</span>"
        self.lbl_conv.setText(texto)

    def _datosEditados(self) -> S.DatosConvenio | None:
        d = self.datos
        if d is None:
            return None
        lineas = [x.strip() for x in self.t_palabras.toPlainText().splitlines() if x.strip()]
        d.codigos = [x.upper() for x in lineas if S.codigos_en(x)]
        d.palabras = [S.norm(x) for x in lineas if not S.codigos_en(x) and S.norm(x)]
        d.parroquia = S.parroquia_en(self.e_parroquia.text()) or S.norm(self.e_parroquia.text())
        d.desde, d.hasta = self.s_desde.value(), max(self.s_desde.value(), self.s_hasta.value())
        return d

    def _buscar(self):
        ex, wd = self._rutas()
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
        guardar_json(PREFS, {"excel": ex or "", "word": wd or ""})
        self.b_buscar.setEnabled(False)
        self.b_detener.setEnabled(True)
        self.b_excel.setEnabled(False)
        self.b_pdf.setEnabled(False)
        self.tabla.setRowCount(0)
        self.ultimo = None
        self.lbl.setStyleSheet("")
        self.lbl.setText("Conectando con el portal del SERCOP…")
        self.hilo = QThread(self)
        self.convenio = A.carpetaConvenio(ex or wd)
        self.trabajo = _Trabajo(d, Path(ex or wd).parent, self.convenio)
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
        cuenta = {n: sum(1 for p in r["procesos"] if p["nivel"] == n) for n in S.ORDEN_NIVEL}
        texto = (f"{len(r['procesos'])} proceso(s): {cuenta[S.DEL_CONVENIO]} con el mismo código del convenio, "
                 f"{cuenta[S.MUY_PROBABLE]} muy probables, {cuenta[S.POSIBLE]} posibles y "
                 f"{cuenta[S.POCO]} poco probables.")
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
                                     p.get("relacion", ""), p.get("etapa", ""), acta_corta, p["fecha"], monto]):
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
        convenio = getattr(self, "convenio", None) or A.carpetaConvenio(ex or wd)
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
            if self.datos is not None and self.ultimo.get("excel"):
                try:
                    self.ultimo["excel"] = S.guardarExcel(self.datos, self.ultimo, Path(self.ultimo["excel"]).parent)
                except OSError as e:
                    log_error(f"SERCOP: no se pudo volver a guardar el Excel ({e})")

    def _copiarCodigo(self, fila: int, _col: int):
        it = self.tabla.item(fila, 1)
        if it:
            QGuiApplication.clipboard().setText(it.text())
            self.lbl.setText(f"Código «{it.text()}» copiado: péguelo en el buscador del portal con Ctrl+V.")

    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: su Excel maestro y su informe Word."""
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
