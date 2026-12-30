"""Pantalla "Ordenar carpetas de convenio": revisa la carpeta de trabajo de un convenio (o la
carpeta CONVENIOS entera), dice que tiene, que esta repetido y que falta, propone como dejarla
ordenada (01_HABILITANTES con todos los documentos, 00_CONTROL con el maestro, 06_CAMPO fotos,
09_INFORME_CIERRE informes) y cruza documentos nuevos con lo que ya tiene ("ya lo tienes" /
"no lo tienes, va en..."). Nada se aplica sin que el usuario lo marque; todo se puede deshacer.
Motor: salida/carpeta_convenio.py."""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QComboBox, QFileDialog, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMessageBox,
    QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from config.cargador import cargarConfig
from gui.barra_archivos import BarrasArchivos
from ocr.memoria_ocr import rutaCache
from gui.herramientas_comun import ponerTexto, ponerPrincipal, masOpciones
from gui.herramientas_comun import guardar_json, leer_json
from salida import carpeta_convenio as cc

PREFS = "carpetas_convenio.json"
RESUMEN_GENERAL = "RESUMEN_CONVENIOS.xlsx"
COLOR = {cc.YA_ESTA: "#2E7D32", cc.CUARENTENA_ACCION: "#C62828", cc.SEPARAR: "#1565C0",
         cc.COPIAR: "#1565C0", cc.MOVER: "#6A1B9A", cc.QUITAR_VACIA: "#757575"}


GRUPO_SELECCION = "Las filas seleccionadas"
GRUPOS = ["Todo", "Apartar (todos los repetidos)", "Apartar: solo archivos idénticos",
          "Apartar: solo «mismo contenido»", "Separar", "Mover", "Copiar", cc.QUITAR_VACIA,
          "Lo aprendido", GRUPO_SELECCION]


def enGrupo(a, grupo: str) -> bool:
    """Si la accion de la propuesta entra en el grupo elegido en «Marcar en grupo»."""
    if grupo == "Todo":
        return True
    if grupo == "Lo aprendido":
        return "aprendido" in a.motivo or "antes lo" in a.motivo
    if grupo.startswith("Apartar"):
        if a.tipo != cc.CUARENTENA_ACCION:
            return False
        if "idénticos" in grupo:
            return "idéntico" in a.motivo
        if "mismo contenido" in grupo:
            return "idéntico" not in a.motivo
        return True
    return a.tipo == grupo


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
    progreso = Signal(int, int, str, int, int)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, raiz: str, nuevos: list[str] | None = None, financiero: bool = False):
        super().__init__()
        self.raiz, self.nuevos, self.financiero = raiz, nuevos, financiero
        self.parar = threading.Event()
        self.saltar = threading.Event()

    def ejecutar(self):
        try:
            convenios = [Path(self.raiz)] if self.nuevos else cc.buscarConvenios(self.raiz)
            if not convenios:
                raise ValueError("No encontré carpetas de convenio (nombres tipo 33-PSM-2020_AMBUQUI) en lo "
                                 "elegido. Elija la carpeta de un convenio o la carpeta CONVENIOS.")
            from salida.orden_aprendido import Aprendido
            aprendido = Aprendido()
            resultados, avisos = [], []
            for k, c in enumerate(convenios, start=1):
                etiqueta = f"[{k}/{len(convenios)}] {c.name}: "
                try:
                    inv = cc.inventariar(c, cargarConfig(), cache_ruta=str(rutaCache()),
                                         avance=lambda t, e=etiqueta: self.avance.emit(e + t),
                                         cancelado=self.parar.is_set, nuevos=self.nuevos,
                                         progreso=self.progreso.emit, saltar=self.saltar)
                except Exception as e:  # un convenio con problemas no detiene a los demas
                    if type(e).__name__ == "CanceladoPorUsuario" or len(convenios) == 1:
                        raise
                    avisos.append(f"{c.name}: no se pudo revisar ({str(e) or type(e).__name__})")
                    continue
                if not self.nuevos:      # con documentos nuevos el inventario se actualiza al aplicar
                    aprendido.aprenderUbicaciones(inv.pdfs + [n for n, _, _ in inv.otros], inv.convenio)
                    try:
                        cc.escribirInventario(inv)
                    except PermissionError:
                        avisos.append(f"{inv.convenio}: el inventario Excel está abierto, no se actualizó")
                resultados.append(inv)
            # la propuesta va después de revisar TODOS: así usa lo aprendido de todos los convenios
            aprendido.guardar()
            for inv in resultados:
                inv.propuesta = cc.proponerOrden(inv, financiero=self.financiero, aprendido=aprendido)
            general = None
            if len(resultados) > 1:
                try:
                    general = cc.escribirResumenGeneral(resultados, Path(self.raiz) / RESUMEN_GENERAL)
                except PermissionError:
                    avisos.append(f"{RESUMEN_GENERAL} está abierto, no se actualizó")
            self.terminado.emit({"inventarios": resultados, "general": general, "avisos": avisos,
                                 "nuevos": bool(self.nuevos)})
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
        titulo = QLabel("Ordenar carpeta del convenio")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel(
            "Elija la carpeta del convenio y pulse «Revisar»: verá qué hay, qué falta de la lista de "
            "requisitos (A01 a A13) y a dónde va cada archivo. Solo se hace lo que usted marque, y se puede "
            "deshacer.")
        ayuda.setToolTip(
            "Propone: documentos en 01_HABILITANTES (separados de los escaneados grandes), el Excel maestro en "
            "00_CONTROL, fotos en 06_CAMPO, informes e índices en 09_INFORME_CIERRE y lo repetido a una "
            "carpeta de apartados (se puede devolver). Con «Cruzar documentos nuevos» compara lo que llegó "
            "con lo que ya tiene. Aprende dónde guarda usted cada cosa. Para carpetas viejas: elija CONVENIOS "
            "entera y use «Más opciones › Aplicar en todos los convenios».")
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
        self.barras = BarrasArchivos()
        v.addWidget(self.barras)

        self.t_conv = QTableWidget(0, 7)
        self.t_conv.setHorizontalHeaderLabels(["Convenio", "PDF", "Págs.", "Documentos", "Repetidos",
                                               "Falta de la lista", "Apartados"])
        h = self.t_conv.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.ResizeToContents)
        h.setSectionResizeMode(5, QHeaderView.Stretch)
        self.t_conv.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t_conv.setSelectionMode(QAbstractItemView.SingleSelection)
        self.t_conv.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t_conv.verticalHeader().setVisible(False)
        self.t_conv.setMaximumHeight(170)
        self.t_conv.itemSelectionChanged.connect(self._mostrarPropuesta)
        v.addWidget(self.t_conv)

        fila_n = QHBoxLayout()
        self.lbl_prop = QLabel("Propuesta para el convenio elegido:")
        fila_n.addWidget(self.lbl_prop, 1)
        self.c_financiero = QCheckBox("Lo nuevo es de Financiero (va entero a 05)")
        fila_n.addWidget(self.c_financiero)
        self.b_nuevos = _boton("Cruzar documentos nuevos…")
        self.b_nuevos.setEnabled(False)
        self.b_nuevos.clicked.connect(self._cruzarNuevos)
        fila_n.addWidget(self.b_nuevos)
        v.addLayout(fila_n)

        fila_g = QHBoxLayout()
        fila_g.addWidget(QLabel("Marcar en grupo:"))
        self.c_grupo = QComboBox()
        self.c_grupo.addItems(GRUPOS)
        self.c_grupo.setToolTip("Elija un grupo y pulse Marcar o Desmarcar. «Las filas seleccionadas»: "
                                "seleccione varias filas con Shift o Ctrl y clic.")
        fila_g.addWidget(self.c_grupo)
        self.b_marcar = QPushButton("Marcar")
        self.b_desmarcar = QPushButton("Desmarcar")
        self.b_marcar.clicked.connect(lambda: self._marcarGrupo(True))
        self.b_desmarcar.clicked.connect(lambda: self._marcarGrupo(False))
        fila_g.addWidget(self.b_marcar)
        fila_g.addWidget(self.b_desmarcar)
        self.lbl_marcadas = QLabel("")
        fila_g.addWidget(self.lbl_marcadas, 1)
        v.addLayout(fila_g)

        self.t_prop = QTableWidget(0, 4)
        self.t_prop.setHorizontalHeaderLabels(["Qué hacer", "Archivo", "A dónde", "Por qué"])
        h = self.t_prop.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        for i in (1, 2, 3):
            h.setSectionResizeMode(i, QHeaderView.Stretch)
        self.t_prop.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t_prop.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t_prop.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.t_prop.itemChanged.connect(lambda it: it.column() == 0 and self._contarMarcadas())
        self.t_prop.verticalHeader().setVisible(False)
        v.addWidget(self.t_prop, 1)

        fila2 = QHBoxLayout()
        self.b_excel = _boton("Abrir inventario Excel")
        self.b_abrir = _boton("Abrir carpeta")
        self.b_aplicar = _boton("Aplicar lo marcado", principal=True)
        self.b_todos = _boton("Aplicar en todos los convenios…")
        self.b_todos.setToolTip("Para carpetas viejas: aplica lo marcado en todos los convenios revisados a la vez")
        self.b_deshacer = _boton("Deshacer el último orden")
        self.b_devolver = _boton("Devolver lo apartado")
        self.b_borrar = _boton("Borrar lo apartado para siempre…")
        for x in (self.b_excel, self.b_abrir, self.b_aplicar, self.b_todos, self.b_deshacer, self.b_devolver,
                  self.b_borrar):
            x.setEnabled(False)
        # lo poco usado, en «Más opciones» (revisión 2026-12-22: 7 botones en fila no cabían)
        for x in (self.b_excel, self.b_abrir):
            fila2.addWidget(x)
        fila2.addStretch()
        fila2.addWidget(masOpciones([self.b_todos, self.b_deshacer, self.b_devolver, self.b_borrar]))
        fila2.addWidget(self.b_aplicar)
        ponerPrincipal(self.b_aplicar, False)   # el azul es «Revisar» hasta que haya propuesta
        self.b_excel.clicked.connect(lambda: self._actual() and self._actual().excel
                                     and self._abrir(self._actual().excel))
        self.b_abrir.clicked.connect(lambda: self._actual() and self._abrir(self._actual().carpeta))
        self.b_aplicar.clicked.connect(self._aplicar)
        self.b_todos.clicked.connect(self._aplicarTodos)
        self.b_deshacer.clicked.connect(self._deshacer)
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

    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio."""
        ponerTexto(self.e_carpeta, carpeta, forzar)

    def ocupado(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()

    # ------------------------------------------------------------------ revisar
    def _revisar(self):
        raiz = self.e_carpeta.text().strip()
        if not raiz or not Path(raiz).is_dir():
            QMessageBox.information(self, "Falta la carpeta", "Elija la carpeta de un convenio o la carpeta CONVENIOS.")
            return
        prefs = leer_json(PREFS)
        prefs["carpeta"] = raiz
        guardar_json(PREFS, prefs)
        self._lanzar(_Trabajo(raiz))

    def _cruzarNuevos(self):
        inv = self._actual()
        if not inv:
            QMessageBox.information(self, "Falta el convenio", "Primero pulse Revisar y elija el convenio en la "
                                    "tabla de arriba; después «Cruzar documentos nuevos…».")
            return
        caja = QMessageBox(self)
        caja.setWindowTitle("Cruzar documentos nuevos")
        caja.setText(f"¿Dónde están los documentos nuevos para {inv.convenio}?\n\n"
                     "Por ejemplo la carpeta de salida del Archivador (pantalla 1) o la de un expediente que "
                     "le mandaron. Se compara con lo que ya tiene el convenio: le dice qué ya tenía y propone "
                     "dónde guardar lo que falta. No se mueve nada hasta que pulse «Aplicar lo marcado».")
        b_carpeta = caja.addButton("Una carpeta…", QMessageBox.AcceptRole)
        b_pdfs = caja.addButton("Algunos PDF…", QMessageBox.AcceptRole)
        caja.addButton("Cancelar", QMessageBox.RejectRole)
        caja.exec()
        inicio = leer_json(PREFS).get("nuevos") or str(inv.carpeta.parent)
        if caja.clickedButton() is b_carpeta:
            r = QFileDialog.getExistingDirectory(self, f"Carpeta con los documentos nuevos para {inv.convenio}",
                                                 inicio)
            rutas = [r] if r else []
        elif caja.clickedButton() is b_pdfs:
            rutas = QFileDialog.getOpenFileNames(self, f"PDF nuevos para {inv.convenio}", inicio, "PDF (*.pdf)")[0]
        else:
            return
        if not rutas:
            return
        if Path(rutas[0]).resolve() == inv.carpeta.resolve() or inv.carpeta.resolve() in Path(rutas[0]).resolve().parents:
            QMessageBox.information(self, "Esa carpeta ya es del convenio",
                                    "Elija una carpeta que esté FUERA de la del convenio (lo nuevo que llegó).")
            return
        prefs = leer_json(PREFS)
        prefs["nuevos"] = str(Path(rutas[0]) if Path(rutas[0]).is_dir() else Path(rutas[0]).parent)
        guardar_json(PREFS, prefs)
        self._lanzar(_Trabajo(str(inv.carpeta), nuevos=rutas, financiero=self.c_financiero.isChecked()))

    def _lanzar(self, trabajo: _Trabajo):
        self.b_revisar.setEnabled(False)
        self.b_nuevos.setEnabled(False)
        self.b_detener.setEnabled(True)
        self.lbl.setText("Empezando… (la primera vez el OCR de los escaneados tarda; después usa lo ya leído)")
        self.hilo = QThread(self)
        self.trabajo = trabajo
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
        self.b_revisar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.b_nuevos.setEnabled(bool(self._actual()))
        if not msg:
            self.lbl.setText("Detenido. Lo ya leído queda guardado para la próxima vez.")
            return
        self.lbl.setText("")
        QMessageBox.critical(self, "No se pudo revisar", msg)

    def _alTerminar(self, r: dict):
        self.barras.terminar()
        self.b_revisar.setEnabled(True)
        self.b_detener.setEnabled(False)
        if r.get("nuevos"):
            inv = r["inventarios"][0]
            fila = next((i for i, x in enumerate(self.inventarios) if x.carpeta == inv.carpeta), None)
            if fila is None:
                self.inventarios.append(inv)
                fila = len(self.inventarios) - 1
            else:
                inv.excel = self.inventarios[fila].excel
                self.inventarios[fila] = inv
            nuevos = [a for a in inv.propuesta if a.origen.startswith(cc.NUEVO)]
            ya = sum(a.tipo == cc.YA_ESTA for a in nuevos)
            self.lbl.setText(f"Documentos nuevos para {inv.convenio}: {ya} ya los tienes y "
                             f"{len(nuevos) - ya} no los tienes (marcados para guardarlos donde van). "
                             "Revise la lista y pulse «Aplicar lo marcado».")
            self._llenarConvenios(fila)
            return
        self.inventarios, self.general = r["inventarios"], r["general"]
        rep = sum(len(i.repetidos) for i in self.inventarios)
        texto = (f"Listo: {len(self.inventarios)} convenio(s), {sum(len(i.docs) for i in self.inventarios)} "
                 f"documentos, {rep} archivos repetidos. Elija un convenio para ver la propuesta de orden. "
                 "El detalle (qué hay, dónde y qué falta) está en el inventario Excel de cada convenio")
        texto += f" y el resumen de todos en «{self.general.name}»." if self.general else "."
        crep = [f"{i.convenio}: {c} (ya está en {d})" for i in self.inventarios
                for c, d, _n in getattr(i, "carpetas_repetidas", [])]
        if crep:
            texto += (f" CARPETAS REPETIDAS (todo lo que tienen ya está en otra): {'; '.join(crep[:5])}"
                      + (" …" if len(crep) > 5 else "") + ". Sus archivos salen para apartar en la lista.")
        omit = [f"{i.convenio}: {x}" for i in self.inventarios for x in i.omitidos]
        if omit:
            texto += f" OMITIDOS (los saltó usted, no se revisaron): {'; '.join(omit)}."
        malos = [f"{i.convenio}: {x} ({m})" for i in self.inventarios for x, m in i.errores.items()]
        if malos:
            texto += (f" NO SE PUDIERON LEER y se siguió con los demás: {'; '.join(malos)}. "
                      "Están en la hoja Documentos del inventario.")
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
        self._mostrarPropuesta()

    def _mostrarPropuesta(self):
        inv = self._actual()
        self.t_prop.blockSignals(True)
        self.t_prop.setRowCount(0)
        acciones = getattr(inv, "propuesta", []) if inv else []
        for a in acciones:
            i = self.t_prop.rowCount()
            self.t_prop.insertRow(i)
            texto = ("Apartar (repetido)" if a.tipo == cc.CUARENTENA_ACCION else a.tipo) if a.tipo != cc.SEPARAR \
                else f"Separar págs. {cc.rangos([p + 1 for p in a.paginas])}"
            for col, val in enumerate([texto, a.origen, a.destino or "—", a.motivo]):
                it = QTableWidgetItem(val)
                it.setToolTip(val)
                if col == 0:
                    it.setForeground(QColor(COLOR.get(a.tipo, "#000000")))
                    if a.tipo != cc.YA_ESTA:
                        it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
                        it.setCheckState(Qt.Checked if a.marcada else Qt.Unchecked)
                self.t_prop.setItem(i, col, it)
        self.t_prop.blockSignals(False)
        self.lbl_prop.setText(f"Propuesta para {inv.convenio}: {len(acciones)} cosas. Lo marcado se hace al "
                              "pulsar «Aplicar lo marcado»; «mismo contenido» viene sin marcar: revíselo."
                              if inv else "Propuesta para el convenio elegido:")
        hay_cuar = bool(inv and cc.sesionesCuarentena(inv.carpeta))
        self.b_excel.setEnabled(bool(inv and inv.excel))
        self.b_abrir.setEnabled(bool(inv))
        # al terminar, el hilo sigue vivo un instante: se mira el boton Revisar, no el hilo
        self.b_nuevos.setEnabled(bool(inv) and self.b_revisar.isEnabled())
        for b in (self.b_marcar, self.b_desmarcar):
            b.setEnabled(any(a.tipo != cc.YA_ESTA for a in acciones))
        self._contarMarcadas()
        hay_que_hacer = any(a.tipo != cc.YA_ESTA for a in acciones)
        self.b_aplicar.setEnabled(hay_que_hacer)
        # un solo azul: «Aplicar» cuando hay propuesta, si no «Revisar»
        ponerPrincipal(self.b_aplicar, hay_que_hacer)
        ponerPrincipal(self.b_revisar, not hay_que_hacer)
        self.b_todos.setEnabled(len(self.inventarios) > 1 and any(
            a.tipo != cc.YA_ESTA for x in self.inventarios for a in getattr(x, "propuesta", [])))
        self.b_deshacer.setEnabled(bool(inv and cc.hayOrdenParaDeshacer(inv.carpeta)))
        self.b_devolver.setEnabled(hay_cuar)
        self.b_borrar.setEnabled(hay_cuar)

    def _filasDelGrupo(self, grupo: str) -> list[int]:
        acciones = getattr(self._actual(), "propuesta", [])
        if grupo == GRUPO_SELECCION:
            filas = sorted({x.row() for x in self.t_prop.selectionModel().selectedRows()})
        else:
            filas = [i for i, a in enumerate(acciones) if enGrupo(a, grupo)]
        return [i for i in filas if i < len(acciones) and acciones[i].tipo != cc.YA_ESTA]

    def _marcarGrupo(self, marcar: bool):
        filas = self._filasDelGrupo(self.c_grupo.currentText())
        self.t_prop.blockSignals(True)
        for i in filas:
            it = self.t_prop.item(i, 0)
            if it is not None and it.flags() & Qt.ItemIsUserCheckable:
                it.setCheckState(Qt.Checked if marcar else Qt.Unchecked)
        self.t_prop.blockSignals(False)
        self._contarMarcadas()

    def _contarMarcadas(self):
        n = total = 0
        for i in range(self.t_prop.rowCount()):
            it = self.t_prop.item(i, 0)
            if it is not None and it.flags() & Qt.ItemIsUserCheckable:
                total += 1
                n += it.checkState() == Qt.Checked
        self.lbl_marcadas.setText(f"{n} de {total} marcadas" if total else "")

    # ------------------------------------------------------------------ aplicar / deshacer
    def _leerMarcas(self, inv) -> None:
        """Pasa a las acciones lo que usted marcó en la tabla (solo del convenio que se ve)."""
        if inv is not self._actual():
            return
        for i, a in enumerate(getattr(inv, "propuesta", [])):
            it = self.t_prop.item(i, 0)
            if it is not None:
                a.marcada = bool(it.flags() & Qt.ItemIsUserCheckable) and it.checkState() == Qt.Checked

    def _aplicarInv(self, inv) -> dict | None:
        from salida.orden_aprendido import Aprendido
        acciones = getattr(inv, "propuesta", [])
        if not any(a.marcada and a.tipo != cc.YA_ESTA for a in acciones):
            return None
        r = cc.aplicarOrden(inv, acciones, aprendido=Aprendido())
        hechas = {id(a) for a in r["hechas"]}
        quitados = set(r["cuarentena"])
        inv.propuesta = [a for a in acciones if id(a) not in hechas and a.origen not in quitados
                         and not (a.tipo == cc.CUARENTENA_ACCION and a.marcada and not r["fallas"])]
        inv.repetidos = [x for x in inv.repetidos if x.quitar not in quitados]
        return r

    def _aplicar(self):
        inv = self._actual()
        if not inv:
            return
        self._leerMarcas(inv)
        r = self._aplicarInv(inv)
        if r is None:
            return
        msg = (f"Hecho: {len(r['hechas'])} cosa(s) ordenadas y {len(r['cuarentena'])} archivo(s) apartados. "
               "Se puede deshacer. Pulse Revisar para actualizar el inventario.")
        if r["fallas"]:
            msg += " No se pudo: " + "; ".join(m for _, m in r["fallas"][:4])
        self.lbl.setText(msg)
        self._llenarConvenios(self.t_conv.currentRow())

    def _aplicarTodos(self):
        """Carpetas viejas: aplica lo marcado en TODOS los convenios revisados de una vez."""
        actual = self._actual()
        if actual is not None:
            self._leerMarcas(actual)
        conv = [inv for inv in self.inventarios
                if any(a.marcada and a.tipo != cc.YA_ESTA for a in getattr(inv, "propuesta", []))]
        if not conv:
            return
        cuenta: dict[str, int] = {}
        for inv in conv:
            for a in inv.propuesta:
                if a.marcada and a.tipo != cc.YA_ESTA:
                    cuenta[a.tipo] = cuenta.get(a.tipo, 0) + 1
        detalle = "\n".join(f"  • {t}: {n}" for t, n in sorted(cuenta.items()))
        if QMessageBox.question(
                self, "Aplicar en todos los convenios",
                f"Se aplicará lo marcado en {len(conv)} convenio(s):\n{detalle}\n\n"
                "En los convenios que no abrió se usa lo que viene marcado por defecto. Nada se borra: "
                "lo repetido se aparta en una carpeta de cada convenio y cada convenio se puede deshacer.\n\n¿Aplicar?"
        ) != QMessageBox.Yes:
            return
        hechas = cuar = 0
        fallas: list[str] = []
        for inv in conv:
            r = self._aplicarInv(inv)
            if r:
                hechas += len(r["hechas"])
                cuar += len(r["cuarentena"])
                fallas += [f"{inv.convenio}: {m}" for _, m in r["fallas"]]
        self.lbl.setText(f"Hecho en {len(conv)} convenio(s): {hechas} cosa(s) ordenadas y {cuar} archivo(s) a "
                         "apartados. Pulse Revisar para actualizar los inventarios."
                         + (" No se pudo: " + "; ".join(fallas[:4]) if fallas else ""))
        self._llenarConvenios(self.t_conv.currentRow())

    def _deshacer(self):
        inv = self._actual()
        if not inv:
            return
        n, fallas = cc.deshacerUltimoOrden(inv.carpeta)
        self.lbl.setText(f"Deshecho: {n} archivo(s) vuelven a como estaban (lo apartado se devuelve con «Más opciones»)."
                         + (" No se pudo: " + "; ".join(fallas[:4]) + ". Eso quedó guardado: quite "
                            "lo que estorba y pulse «Deshacer el último orden» otra vez." if fallas else "")
                         + " Pulse Revisar para actualizar.")
        self._mostrarPropuesta()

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
                f"Se borrarán PARA SIEMPRE {n} archivo(s) ({_kb(b)}) apartados del convenio "
                f"{inv.convenio}. No van a la Papelera y no se pueden recuperar.\n\n¿Borrar?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        borrados = cc.borrarCuarentena(inv.carpeta)
        self.lbl.setText(f"{borrados} archivo(s) apartados de {inv.convenio} borrados para siempre.")
        self._llenarConvenios(self.t_conv.currentRow())
