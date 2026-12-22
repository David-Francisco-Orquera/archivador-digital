"""Pantalla "Paquete para informe de cierre": de la carpeta escaneada de un convenio a un
texto compacto para mandar a Claude (ahorra tokens). Motor: salida/paquete_cierre.py.
No modifica ningun PDF."""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QGuiApplication
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QFrame, QComboBox, QFileDialog, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QListWidget,
    QMessageBox, QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from config.cargador import cargarConfig
from gui.barra_archivos import BarrasArchivos
from ocr.memoria_ocr import rutaCache
from gui.herramientas_comun import ponerPrincipal, ponerTexto, rutaPaso
from gui.herramientas_comun import guardar_json, leer_json
from salida.informe_cierre import generarInforme
from salida.maestro_cierre import MODALIDAD_A, MODALIDAD_B, crearMaestro, maestroEditado, rutaLibre
from salida.seguimiento_cierre import ORIGENES, agregarExpediente, cargar, resumen

PREFS = "paquete_cierre.json"
COLOR = {"Está": "#2E7D32", "Solo citado": "#EF6C00", "No hallado": "#C62828"}


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    if principal:
        b.setObjectName("principal")
    return b


def _miles(n: int) -> str:
    return f"{n:,}".replace(",", ".")


class _Trabajo(QObject):
    avance = Signal(str)
    progreso = Signal(int, int, str, int, int)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, entradas: list[str], convenio: str, maestro: bool = True,
                 modalidad: str | None = None, origen: str = "", carpeta: str | None = None):
        super().__init__()
        self.entradas, self.convenio = entradas, convenio
        self.maestro, self.modalidad = maestro, modalidad
        self.origen, self.carpeta = origen, carpeta
        self.parar = threading.Event()
        self.saltar = threading.Event()

    def ejecutar(self):
        try:
            r = agregarExpediente(self.entradas, self.origen, cargarConfig(), convenio=self.convenio,
                                  carpeta=self.carpeta, cache_ruta=str(rutaCache()),
                                  avance=self.avance.emit, cancelado=self.parar.is_set,
                                  progreso=self.progreso.emit, saltar=self.saltar)
            r["maestro"] = None
            editado = maestroEditado(r["carpeta"])
            if self.maestro and editado:
                # el usuario ya trabaja en su maestro: no se toca ni se crea otro borrador
                r["maestro_editado"] = editado
            elif self.maestro:
                self.avance.emit("Creando el Excel maestro pre-llenado…")
                try:
                    r["maestro"] = crearMaestro(r, rutaLibre(r["carpeta"], r["convenio"]), self.modalidad)
                except PermissionError:
                    r["maestro_error"] = "el Excel maestro está abierto: ciérrelo y vuelva a armar"
            self.terminado.emit(r)
        except Exception as e:  # se muestra al usuario
            if type(e).__name__ == "CanceladoPorUsuario":
                self.fallo.emit("")
            else:
                self.fallo.emit(str(e) or type(e).__name__)


class PantallaPaquete(QWidget):
    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.hilo: QThread | None = None
        self.trabajo: _Trabajo | None = None
        self.ultimo: dict | None = None
        self.parte_a_copiar = 0
        v = QVBoxLayout(self)
        titulo = QLabel("Informe de cierre")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel(
            "<b>Paso 1.</b> Agregue los PDF del convenio (o la carpeta entera) y pulse «Armar paquete»: "
            "sale un texto corto para pedirle el análisis a Claude y el Excel REGISTRO MAESTRO.")
        ayuda.setToolTip(
            "El programa lee los escaneados, quita páginas repetidas, separa los documentos y arma un "
            "texto corto con el índice, la lista de requisitos (A01 a A13), los montos, la línea de "
            "tiempo y el texto de los documentos clave. Si el expediente llega por partes (primero "
            "Financiero, luego Participación…), elija el convenio en curso y agregue solo lo nuevo: "
            "el programa recuerda lo anterior y arma un texto de NOVEDADES.")
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        fila_c = QHBoxLayout()
        fila_c.addWidget(QLabel("Convenio en curso:"))
        self.c_curso = QComboBox()
        self.c_curso.setMinimumWidth(260)
        fila_c.addWidget(self.c_curso, 1)
        fila_c.addSpacing(20)
        fila_c.addWidget(QLabel("Este expediente viene de:"))
        self.c_origen = QComboBox()
        self.c_origen.setEditable(True)
        self.c_origen.addItems(ORIGENES)
        fila_c.addWidget(self.c_origen, 1)
        v.addLayout(fila_c)
        self.lbl_seg = QLabel("")
        self.lbl_seg.setWordWrap(True)
        v.addWidget(self.lbl_seg)

        self.lista = QListWidget()
        self.lista.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.lista.setMaximumHeight(130)
        v.addWidget(self.lista)
        fila = QHBoxLayout()
        for texto, accion in (("Agregar PDF…", self._agregarPdfs), ("Agregar carpeta…", self._agregarCarpeta),
                              ("Quitar de la lista", self._quitar)):
            b = QPushButton(texto)
            b.clicked.connect(accion)
            fila.addWidget(b)
        fila.addSpacing(20)
        fila.addWidget(QLabel("Nro. de convenio:"))
        self.e_convenio = QLineEdit()
        self.e_convenio.setPlaceholderText("opcional, ej. 179-GPI-PS-2020")
        fila.addWidget(self.e_convenio, 1)
        v.addLayout(fila)

        fila_m = QHBoxLayout()
        self.c_maestro = QCheckBox("Crear también el Excel REGISTRO MAESTRO pre-llenado (borrador)")
        self.c_maestro.setChecked(True)
        fila_m.addWidget(self.c_maestro)
        fila_m.addSpacing(20)
        fila_m.addWidget(QLabel("Modalidad:"))
        self.c_modalidad = QComboBox()
        self.c_modalidad.addItem("Automática", None)
        self.c_modalidad.addItem("A: ejecuta el GAD Parroquial", MODALIDAD_A)
        self.c_modalidad.addItem("B: ejecuta el GPI (Prefectura)", MODALIDAD_B)
        fila_m.addWidget(self.c_modalidad)
        fila_m.addStretch()
        self.c_maestro.toggled.connect(self.c_modalidad.setEnabled)
        v.addLayout(fila_m)

        fila2 = QHBoxLayout()
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        self.lbl.setObjectName("resumen")
        fila2.addWidget(self.lbl, 1)
        self.b_detener = _boton("Detener")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self._detener)
        self.b_armar = _boton("Armar paquete", principal=True)
        self.b_armar.clicked.connect(self._armar)
        fila2.addWidget(self.b_detener)
        fila2.addWidget(self.b_armar)
        v.addLayout(fila2)
        self.barras = BarrasArchivos()
        v.addWidget(self.barras)

        self.tabla = QTableWidget(0, 4)
        self.tabla.setHorizontalHeaderLabels(["ID", "Requisito", "Estado (automático)", "Dónde"])
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        h.setSectionResizeMode(3, QHeaderView.Stretch)
        self.tabla.setColumnWidth(0, 50)
        self.tabla.setColumnWidth(2, 150)
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.verticalHeader().setVisible(False)
        v.addWidget(self.tabla, 1)

        fila3 = QHBoxLayout()
        self.b_copiar = _boton("Copiar paquete")
        self.b_carpeta = _boton("Abrir carpeta del paquete")
        self.b_indice = _boton("Abrir índice Excel")
        self.b_maestro = _boton("Abrir Excel maestro")
        fila3.addStretch()
        for x in (self.b_copiar, self.b_carpeta, self.b_indice, self.b_maestro):
            x.setEnabled(False)
            fila3.addWidget(x)
        self.b_copiar.clicked.connect(self._copiar)
        self.b_carpeta.clicked.connect(lambda: self.ultimo and self._abrir(self.ultimo["carpeta"]))
        self.b_indice.clicked.connect(lambda: self.ultimo and self.ultimo["indice"]
                                      and self._abrir(self.ultimo["indice"]))
        self.b_maestro.clicked.connect(lambda: self.ultimo and self.ultimo.get("maestro")
                                       and self._abrir(self.ultimo["maestro"]))
        v.addLayout(fila3)

        # ---------------- paso 2: Word del informe desde el Excel maestro ya completado
        linea = QFrame()
        linea.setFrameShape(QFrame.HLine)
        v.addWidget(linea)
        paso2 = QLabel("<b>Paso 2.</b> Con el Excel maestro ya completo, elíjalo y pulse «Generar "
                       "informe Word»: lo que hay que redactar queda en amarillo.")
        paso2.setToolTip("El programa arma el INFORME TÉCNICO ECONÓMICO con su formato y llena tablas y "
                         "cifras. El texto «PARA CLAUDE» pide solo la redacción de lo que está en amarillo.")
        paso2.setWordWrap(True)
        v.addWidget(paso2)
        fila4 = QHBoxLayout()
        fila4.addWidget(QLabel("Excel maestro:"))
        self.e_excel = QLineEdit()
        self.e_excel.setPlaceholderText("…_00_REGISTRO-MAESTRO.xlsx")
        fila4.addWidget(self.e_excel, 1)
        b = QPushButton("Elegir…")
        b.clicked.connect(self._elegirExcel)
        fila4.addWidget(b)
        v.addLayout(fila4)
        fila5 = QHBoxLayout()
        fila5.addWidget(QLabel("Elaborado por:"))
        self.e_elaborado = QLineEdit()
        self.e_elaborado.setPlaceholderText("Ing. Nombre Apellido; Título; Dirección  (separe las líneas con ;)")
        fila5.addWidget(self.e_elaborado, 1)
        self.b_informe = _boton("Generar informe Word")
        self.b_informe.clicked.connect(self._generarInforme)
        fila5.addWidget(self.b_informe)
        v.addLayout(fila5)
        # un solo azul: «Armar paquete» hasta que haya Excel maestro; luego «Generar informe Word»
        self.e_excel.textChanged.connect(self._azulSegunPaso)
        fila6 = QHBoxLayout()
        self.lbl_inf = QLabel("")
        self.lbl_inf.setWordWrap(True)
        fila6.addWidget(self.lbl_inf, 1)
        self.b_abrir_inf = _boton("Abrir informe")
        self.b_copiar_red = _boton("Copiar texto para Claude")
        for x in (self.b_abrir_inf, self.b_copiar_red):
            x.setEnabled(False)
            fila6.addWidget(x)
        self.b_abrir_inf.clicked.connect(lambda: self.informe and self._abrir(self.informe["informe"]))
        self.b_copiar_red.clicked.connect(self._copiarRedaccion)
        v.addLayout(fila6)
        self.informe = None

        prefs = leer_json(PREFS)
        self.e_excel.setText(prefs.get("excel", ""))
        self._azulSegunPaso()
        self.e_elaborado.setText(prefs.get("elaborado_por", ""))
        self._llenarCursos(prefs)
        self.c_curso.currentIndexChanged.connect(self._alElegirCurso)
        self._alElegirCurso()
        self.c_maestro.setChecked(prefs.get("maestro", True))

    # -------------------------------------------------------------- lista
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        self._agregar([u.toLocalFile() for u in e.mimeData().urls()])
        e.acceptProposedAction()

    def _agregar(self, rutas: list[str]):
        ya = {self.lista.item(i).text().lower() for i in range(self.lista.count())}
        for r in rutas:
            p = Path(r)
            if not r or not p.exists() or (p.is_file() and p.suffix.lower() != ".pdf"):
                continue
            if str(p).lower() not in ya:
                self.lista.addItem(str(p))
                ya.add(str(p).lower())

    def _inicio(self) -> str:
        return self.lista.item(self.lista.count() - 1).text() if self.lista.count() else ""

    def _agregarPdfs(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "PDF del convenio", self._inicio(),
                                                "Documentos PDF (*.pdf)")
        self._agregar(rutas)

    def _agregarCarpeta(self):
        r = QFileDialog.getExistingDirectory(self, "Carpeta del convenio", self._inicio())
        if r:
            self._agregar([r])

    def _quitar(self):
        for it in self.lista.selectedItems():
            self.lista.takeItem(self.lista.row(it))

    # -------------------------------------------------------------- acciones
    @staticmethod
    def _abrir(ruta):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def _azulSegunPaso(self, *_):
        hay_excel = bool(self.e_excel.text().strip())
        ponerPrincipal(self.b_informe, hay_excel)
        ponerPrincipal(self.b_armar, not hay_excel)

    def _armar(self):
        entradas = [self.lista.item(i).text() for i in range(self.lista.count())]
        if not entradas and not self.c_curso.currentData():
            QMessageBox.information(self, "Faltan los PDF",
                                    "Agregue los PDF escaneados del convenio o su carpeta.")
            return
        convenio = self.e_convenio.text().strip()
        self._guardarPrefs(convenio=convenio, maestro=self.c_maestro.isChecked())
        self.b_armar.setEnabled(False)
        self.b_detener.setEnabled(True)
        for x in (self.b_copiar, self.b_carpeta, self.b_indice, self.b_maestro):
            x.setEnabled(False)
        self.tabla.setRowCount(0)
        self.lbl.setText("Empezando…")
        self.hilo = QThread(self)
        self.trabajo = _Trabajo(entradas, convenio, self.c_maestro.isChecked(),
                                self.c_modalidad.currentData(), self.c_origen.currentText().strip(),
                                self.c_curso.currentData())
        self.trabajo.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajo.ejecutar)
        self.trabajo.saltar = self.barras.saltar
        self.barras.empezar()
        self.trabajo.avance.connect(self.lbl.setText)
        self.trabajo.progreso.connect(self.barras.avanzar)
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
        self.barras.terminar()
        self.b_armar.setEnabled(True)
        self.b_detener.setEnabled(False)
        if not msg:
            self.lbl.setText("Detenido. Las páginas ya leídas quedan guardadas para la próxima vez.")
            return
        self.lbl.setText("")
        QMessageBox.critical(self, "No se pudo armar el paquete", msg)

    def _alTerminar(self, r: dict):
        self.barras.terminar()
        self.b_armar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.ultimo = r
        self.parte_a_copiar = 0
        self.lista.clear()
        self._recordarCurso(r)
        s = r["resumen"]
        if not self.e_convenio.text().strip() and s["Convenio"] != "(no detectado)":
            self.e_convenio.setText(s["Convenio"])
        ahorro = 100 - round(100 * s["Tokens del paquete (aprox.)"] / max(1, s["Tokens mandando los PDF (aprox.)"]))
        texto = (f"Listo: {s['Páginas']} páginas, {s['Documentos']} documentos "
                 f"({s['Resumidos']} resumidos, {s['Copias omitidas']} copias omitidas, "
                 f"{s['Páginas repetidas quitadas']} páginas repetidas quitadas). Paquete de unos "
                 f"{_miles(s['Tokens del paquete (aprox.)'])} tokens en vez de unos "
                 f"{_miles(s['Tokens mandando los PDF (aprox.)'])} mandando los PDF "
                 f"(ahorro aprox. {max(ahorro, 0)} %).")
        if r.get("novedades"):
            texto = (f"Expediente {r['expediente']} agregado: {r['nuevos']} documentos nuevos"
                     + (f", {len(r['cambios'])} cambios en el checklist" if r["cambios"] else "")
                     + ". Mande a Claude SOLO las NOVEDADES (botón «Copiar novedades»), en la misma "
                       "conversación del convenio. El paquete completo también quedó al día. " + texto)
        elif r.get("ya_estaban") and not r["nuevos"] and r["expediente"] > 0:
            texto = "Esos PDF ya estaban en el convenio: no hay nada nuevo (se rearmó el paquete). " + texto
        malos = r.get("errores") or {}
        saltados = [p for p in r.get("omitidos") or [] if p not in malos]
        if saltados:
            texto += (f" OMITIDOS (los saltó usted, no se leyeron): {', '.join(p.name for p in saltados)}. "
                      "Vuelva a agregarlos cuando tenga tiempo.")
        if malos:
            texto += (" NO SE PUDIERON LEER y se siguió con los demás: "
                      + "; ".join(f"{p.name} ({m})" for p, m in malos.items()) + ".")
        if s["Partes"] > 1 and not r.get("novedades"):
            texto += f" Está en {s['Partes']} partes: mándelas en orden."
        if r.get("maestro"):
            texto += (f" Excel maestro: «{Path(r['maestro']).name}» (lo automático está en amarillo: "
                      "mándelo junto con el paquete para que Claude solo revise y complete).")
        elif r.get("maestro_editado"):
            texto += (f" Su Excel maestro «{Path(r['maestro_editado']).name}» ya fue editado: no se tocó. "
                      "Las novedades traen los datos nuevos para agregarle.")
        elif r.get("maestro_error"):
            texto += f" No se creó el Excel maestro: {r['maestro_error']}."
        self.lbl.setText(texto)
        for c in r["checklist"]:
            i = self.tabla.rowCount()
            self.tabla.insertRow(i)
            for col, val in enumerate([c["id"], c["nombre"], c["estado"], c["donde"]]):
                it = QTableWidgetItem(val)
                it.setToolTip(val)
                if col == 2:
                    it.setForeground(QColor(COLOR.get(c["estado"], "#000000")))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                self.tabla.setItem(i, col, it)
        self._textoCopiar()
        for x in (self.b_copiar, self.b_carpeta):
            x.setEnabled(True)
        self.b_indice.setEnabled(bool(r["indice"]))
        self.b_maestro.setEnabled(bool(r.get("maestro")))
        if r.get("maestro") and not self.e_excel.text().strip():
            self.e_excel.setText(str(r["maestro"]))

    def _paraCopiar(self) -> list:
        """Con novedades: primero las novedades; si se vuelve a pulsar, el paquete completo (para
        empezar una conversacion nueva con Claude)."""
        if not self.ultimo:
            return []
        return ([self.ultimo["novedades"]] if self.ultimo.get("novedades") else []) + list(self.ultimo["partes"])

    def _nombreCopia(self, k: int) -> str:
        partes = self.ultimo["partes"]
        if self.ultimo.get("novedades"):
            if k == 0:
                return "novedades"
            k -= 1
        if len(partes) == 1:
            return "paquete completo" if self.ultimo.get("novedades") else "paquete"
        return f"parte {k + 1} de {len(partes)}"

    def _textoCopiar(self):
        n = len(self._paraCopiar())
        if not n:
            self.b_copiar.setText("Copiar paquete")
            return
        self.b_copiar.setText("Copiar " + self._nombreCopia(self.parte_a_copiar % n))

    def _copiar(self):
        if not self.ultimo:
            return
        partes = self._paraCopiar()
        k = self.parte_a_copiar % len(partes)
        try:
            texto = Path(partes[k]).read_text(encoding="utf-8")
        except OSError as e:
            QMessageBox.critical(self, "No se pudo copiar", str(e))
            return
        QGuiApplication.clipboard().setText(texto)
        msg = "Se copió: " + self._nombreCopia(k)
        self.lbl.setText(msg + ": péguelo en el chat de Claude con Ctrl+V (o adjunte el archivo "
                         f"«{Path(partes[k]).name}» de la carpeta del paquete).")
        self.parte_a_copiar += 1
        self._textoCopiar()

    # -------------------------------------------------------------- convenios en curso
    def _llenarCursos(self, prefs: dict | None = None, elegir: str | None = None):
        prefs = prefs if prefs is not None else leer_json(PREFS)
        self.c_curso.blockSignals(True)
        self.c_curso.clear()
        self.c_curso.addItem("(convenio nuevo)", None)
        for c in prefs.get("convenios", []):
            est = cargar(c["carpeta"])
            if not est:
                continue
            self.c_curso.addItem(f"{est.get('convenio') or Path(c['carpeta']).name}  ·  "
                                 f"{len(est['expedientes'])} expediente(s)", c["carpeta"])
            self.c_curso.setItemData(self.c_curso.count() - 1, c["carpeta"], Qt.ToolTipRole)
            if elegir and c["carpeta"] == elegir:
                self.c_curso.setCurrentIndex(self.c_curso.count() - 1)
        self.c_curso.blockSignals(False)

    def _alElegirCurso(self, *_):
        carpeta = self.c_curso.currentData()
        est = cargar(carpeta) if carpeta else None
        if est:
            self.lbl_seg.setText(resumen(est) + " Agregue abajo los PDF del expediente nuevo.")
            if est.get("convenio"):
                self.e_convenio.setText(est["convenio"])
            self.b_armar.setText("Agregar al convenio")
        else:
            self.lbl_seg.setText("")
            self.b_armar.setText("Armar paquete")

    def _recordarCurso(self, r: dict):
        if not r.get("estado") or not r["estado"].get("expedientes"):
            return
        prefs = leer_json(PREFS)
        carpeta = str(r["carpeta"])
        lista = [c for c in prefs.get("convenios", []) if c.get("carpeta") != carpeta]
        prefs["convenios"] = [{"convenio": r["convenio"], "carpeta": carpeta}] + lista[:29]
        guardar_json(PREFS, prefs)
        self._llenarCursos(prefs, elegir=carpeta)
        self._alElegirCurso()

    # -------------------------------------------------------------- paso 2
    def _guardarPrefs(self, **cambios):
        prefs = leer_json(PREFS)
        prefs.update(cambios)
        guardar_json(PREFS, prefs)

    def _elegirExcel(self):
        inicio = self.e_excel.text().strip() or (str(self.ultimo["carpeta"]) if self.ultimo else self._inicio())
        ruta, _ = QFileDialog.getOpenFileName(self, "Excel REGISTRO MAESTRO", inicio, "Excel (*.xlsx *.xlsm)")
        if ruta:
            self.e_excel.setText(ruta)

    def _generarInforme(self):
        ruta = self.e_excel.text().strip()
        if not ruta and self.ultimo and self.ultimo.get("maestro"):
            ruta = str(self.ultimo["maestro"])
            self.e_excel.setText(ruta)
        if not ruta or not Path(ruta).is_file():
            QMessageBox.information(self, "Falta el Excel maestro",
                                    "Elija el Excel REGISTRO MAESTRO del convenio (ya completado).")
            return
        elaborado = self.e_elaborado.text().strip()
        self._guardarPrefs(excel=ruta, elaborado_por=elaborado)
        self.lbl_inf.setText("Armando el informe…")
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            r = generarInforme(ruta, elaborado_por=[x for x in elaborado.split(";") if x.strip()])
        except PermissionError:
            self.lbl_inf.setText("")
            QMessageBox.warning(self, "Archivo abierto",
                                "No se pudo leer el Excel o guardar el informe porque está abierto. "
                                "Ciérrelo en Excel o Word y vuelva a intentar.")
            return
        except Exception as e:
            self.lbl_inf.setText("")
            QMessageBox.critical(self, "No se pudo armar el informe",
                                 f"{e}\n\n¿Es el Excel REGISTRO MAESTRO (hojas FICHA, LIQUIDACION…)?")
            return
        finally:
            QApplication.restoreOverrideCursor()
        self.informe = r
        self.lbl_inf.setText(
            f"Listo: «{Path(r['informe']).name}» (modalidad {r['modalidad']}). Quedan {r['marcadores']} "
            "partes en amarillo para redactar: copie el texto para Claude, péguelo en el chat junto con "
            "el informe y reemplace lo amarillo con lo que le devuelva. Revise siempre las cifras.")
        for x in (self.b_abrir_inf, self.b_copiar_red):
            x.setEnabled(True)

    def _copiarRedaccion(self):
        if not self.informe:
            return
        try:
            texto = Path(self.informe["redaccion"]).read_text(encoding="utf-8")
        except OSError as e:
            QMessageBox.critical(self, "No se pudo copiar", str(e))
            return
        QGuiApplication.clipboard().setText(texto)
        self.lbl_inf.setText("Texto copiado: péguelo en el chat de Claude con Ctrl+V (o adjunte "
                             f"«{Path(self.informe['redaccion']).name}»).")

    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: su carpeta en la lista, su número y su Excel maestro."""
        if forzar:
            self.lista.clear()
        if self.lista.count() == 0:
            self.lista.addItem(carpeta)
        ponerTexto(self.e_convenio, getattr(estado, "numero", "") or "", forzar)
        ponerTexto(self.e_excel, rutaPaso(estado, "maestro"), forzar)

    def ocupado(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()
