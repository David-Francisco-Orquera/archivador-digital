"""Pantalla "Carpeta de entrega": arma una carpeta lista para grabar en USB o CD
con los documentos que pide un indice (.docx/.xlsx), del mas reciente al mas
antiguo. Solo COPIA archivos; los originales no se tocan (salida/entrega.py)."""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QComboBox, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QListWidget, QMessageBox, QPushButton, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget,
)

from config.cargador import cargarConfig
from ocr.memoria_ocr import rutaCache
from gui.herramientas_comun import guardar_json, leer_json, ponerTexto, rutaPaso

from salida.entrega import (SIN_TEXTO, SOLO_CITADO, CITA_INDIRECTA, ESTADOS_ORDEN, EXTRAIDO, EXTRAIDO_REVISAR, FISICO, NO_ADENTRO, NO_APLICA,
                            NO_COINCIDE,
                            EntregaDetenida, crearEntrega, leerIndice, nombreSugerido, resumenFinal, revisionAnterior,
                            textoAvance)

COLOR = {"Copiado": "#2E7D32", "Copiado - revisar": "#EF6C00", "No encontrado": "#C62828",
         FISICO: "#1565C0", EXTRAIDO: "#2E7D32", EXTRAIDO_REVISAR: "#EF6C00",
         NO_ADENTRO: "#C62828", NO_COINCIDE: "#C62828", SOLO_CITADO: "#C62828", SIN_TEXTO: "#C62828", CITA_INDIRECTA: "#616161", NO_APLICA: "#616161"}


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    if principal:
        b.setObjectName("principal")
    return b


def _memoria():
    """Lo que David decidió en la revisión (salida/memoria_entrega.py); None si no se puede leer."""
    try:
        from salida.memoria_entrega import MemoriaEntrega
        return MemoriaEntrega()
    except Exception:
        return None


# Qué hacer con los PDF escaneados que aún no tienen texto (David 2026-12-15)
OPCIONES_OCR = (  # (texto, esperar el OCR, leerlos de fondo después)
    ("Seguir con lo ya leído y leerlos de fondo (recomendado)", False, True),
    ("Saltarlos (no leerlos)", False, False),
    ("Leerlos ahora, antes de armar la entrega (más lento)", True, False),
)
PREFS = "entrega.json"


class _TrabajoFondo(QObject):
    """Lee con OCR, de fondo, los escaneados que la entrega no esperó (salida/ocr_fondo.py)."""
    avance = Signal(str)
    terminado = Signal(object)

    def __init__(self, sin_leer: dict, carpetas: list, excluir: list):
        super().__init__()
        import threading
        self.args = (sin_leer, carpetas, excluir)
        self.parar = threading.Event()

    def ejecutar(self):
        from salida.ocr_fondo import leerDeFondo, pdfsParaFondo
        try:
            sin_leer, carpetas, excluir = self.args
            pdfs = pdfsParaFondo(sin_leer, carpetas, excluir)
            r = leerDeFondo(pdfs, cargarConfig(), str(rutaCache()), self.avance.emit,
                            self.parar.is_set)
        except Exception as e:   # nunca tumbar el programa por la lectura de fondo
            r = {"pdfs": 0, "total": 0, "errores": [str(e)]}
        r["detenido"] = self.parar.is_set()
        self.terminado.emit(r)


class _Trabajo(QObject):
    avance = Signal(str)
    terminado = Signal(object)
    fallo = Signal(str)
    detenido = Signal(str)

    def __init__(self, indice, carpetas, destino, incluir, escaneos, informe_final=None,
                 esperar_ocr=True):
        super().__init__()
        self.args = (indice, carpetas, destino, incluir, escaneos, informe_final)
        self.esperar_ocr = esperar_ocr
        self.parar = threading.Event()

    def ejecutar(self):
        try:
            indice, carpetas, destino, incluir, escaneos, informe_final = self.args
            r = crearEntrega(indice, carpetas, destino, incluir_indice=incluir,
                             avance=self.avance.emit, incluir_escaneos_fisicos=escaneos,
                             config=cargarConfig(),
                             cache_ruta=str(rutaCache()),
                             informe_final=informe_final,
                             memoria=_memoria(), esperar_ocr=self.esperar_ocr,
                             cancelado=self.parar.is_set)
            self.terminado.emit(r)
        except EntregaDetenida as e:
            self.detenido.emit(str(e))
        except Exception as e:  # se muestra al usuario
            self.fallo.emit(str(e))


class _TrabajoIndice(QObject):
    """Arma el índice de documentos de respaldo a partir del informe final (en otro hilo)."""
    avance = Signal(str)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, informe, carpetas, actualizar=None):
        super().__init__()
        self.informe, self.carpetas, self.actualizar = informe, carpetas, actualizar

    def ejecutar(self):
        try:
            from salida.indice_informe import crearIndice
            r = crearIndice(self.informe, self.carpetas, config=cargarConfig(),
                            cache_ruta=str(rutaCache()), avance=self.avance.emit, memoria=_memoria(),
                            actualizar=self.actualizar)
            self.terminado.emit(r)
        except Exception as e:  # se muestra al usuario
            self.fallo.emit(str(e))


class PantallaEntrega(QWidget):
    def __init__(self):
        super().__init__()
        self.hilo: QThread | None = None
        self.ultimo: dict | None = None
        self._sin_aplicar: dict[int, str] = {}   # decidido en la revisión y aún no aplicado
        v = QVBoxLayout(self)
        titulo = QLabel("Índice y carpeta de entrega")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel("Elija el índice de documentos del convenio y las carpetas donde están los "
                       "archivos. Se crea una carpeta nueva con COPIAS de esos archivos, del más "
                       "reciente al más antiguo, lista para grabar en USB o CD. Los originales no "
                       "se mueven ni se borran. ¿Todavía no tiene el índice? Elija el informe final y "
                       "las carpetas, y pulse «Crear índice desde el informe».")
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        g = QGroupBox("Datos")
        f = QFormLayout(g)
        fila = QHBoxLayout()
        self.e_indice = QLineEdit()
        self.e_indice.setPlaceholderText("índice .docx o .xlsx con una columna ARCHIVO")
        b = QPushButton("Elegir…")
        b.clicked.connect(self._elegirIndice)
        fila.addWidget(self.e_indice, 1)
        fila.addWidget(b)
        f.addRow("Índice de documentos:", fila)

        fila_inf = QHBoxLayout()
        self.e_informe = QLineEdit()
        self.e_informe.setPlaceholderText("opcional: informe final .docx, para marcar en cada PDF "
                                          "lo que el informe toma de él")
        b_inf = QPushButton("Elegir…")
        b_inf.clicked.connect(self._elegirInforme)
        self.b_crear_indice = QPushButton("Crear índice desde el informe")
        self.b_crear_indice.setToolTip(
            "Lee el informe final, busca cada documento que cita en las carpetas de abajo "
            "(archivo y hojas) y arma el ÍNDICE DE DOCUMENTOS DE RESPALDO (.docx) y un Excel de "
            "revisión, junto al informe. Lo dudoso queda en amarillo. Si el convenio ya tiene "
            "índice (el de arriba), se ACTUALIZA ese mismo archivo y se conserva lo que usted "
            "cambió a mano; la versión anterior va a la Papelera.")
        self.b_crear_indice.clicked.connect(self._crearIndice)
        fila_inf.addWidget(self.e_informe, 1)
        fila_inf.addWidget(b_inf)
        fila_inf.addWidget(self.b_crear_indice)
        f.addRow("Informe final:", fila_inf)

        self.l_carpetas = QListWidget()
        self.l_carpetas.setMaximumHeight(90)
        self.l_carpetas.setSelectionMode(QAbstractItemView.ExtendedSelection)
        col = QVBoxLayout()
        b_add, b_del = QPushButton("Agregar carpeta…"), QPushButton("Quitar")
        b_add.clicked.connect(self._agregarCarpeta)
        b_del.clicked.connect(lambda: [self.l_carpetas.takeItem(self.l_carpetas.row(i))
                                       for i in self.l_carpetas.selectedItems()])
        col.addWidget(b_add)
        col.addWidget(b_del)
        col.addStretch()
        fila2 = QHBoxLayout()
        fila2.addWidget(self.l_carpetas, 1)
        fila2.addLayout(col)
        f.addRow("Buscar en (con subcarpetas):", fila2)

        fila3 = QHBoxLayout()
        self.e_destino = QLineEdit()
        self.e_destino.setPlaceholderText("dónde crear la carpeta de entrega")
        b3 = QPushButton("Elegir…")
        b3.clicked.connect(self._elegirDestino)
        fila3.addWidget(self.e_destino, 1)
        fila3.addWidget(b3)
        f.addRow("Crear dentro de:", fila3)
        self.e_nombre = QLineEdit()
        f.addRow("Nombre de la carpeta:", self.e_nombre)
        self.c_indice = QCheckBox("Incluir también el índice dentro de la carpeta de entrega")
        f.addRow(self.c_indice)
        self.c_escaneos = QCheckBox("Si un documento FÍSICO ya tiene su escaneo en las carpetas, "
                                    "copiarlo también")
        f.addRow(self.c_escaneos)
        self.c_ocr = QComboBox()
        for texto, _e, _f in OPCIONES_OCR:
            self.c_ocr.addItem(texto)
        self.c_ocr.setToolTip("Los PDF escaneados que nunca se leyeron necesitan OCR, que es lento. "
                              "De fondo: la entrega se arma ya con lo leído y el resto se lee "
                              "mientras usted sigue; luego pulse «Actualizar carpeta de entrega».")
        self.c_ocr.setCurrentIndex(min(max(int(leer_json(PREFS).get("ocr", 0) or 0), 0),
                                       len(OPCIONES_OCR) - 1))
        self.c_ocr.currentIndexChanged.connect(
            lambda i: guardar_json(PREFS, {**leer_json(PREFS), "ocr": i}))
        f.addRow("Escaneados sin leer:", self.c_ocr)
        v.addWidget(g)

        fila4 = QHBoxLayout()
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        self.lbl.setObjectName("resumen")
        fila4.addWidget(self.lbl, 1)
        self.b_crear = _boton("Crear carpeta de entrega", principal=True)
        self.b_crear.setToolTip("Si la carpeta ya existe, se ACTUALIZA (no se crea otra): lo que no "
                                "cambió se deja, lo que ya no va se manda a la Papelera, y lo que "
                                "usted puso a mano no se toca.")
        self.b_crear.clicked.connect(self._crear)
        self.e_nombre.textChanged.connect(lambda _: self._revisarAnterior())
        self.e_destino.textChanged.connect(lambda _: self._revisarAnterior())
        # Detener (revisión 2026-12-22, error 11): para en el documento siguiente y no deja nada a medias
        self.b_detener = _boton("Detener")
        self.b_detener.setToolTip("Para en el documento siguiente. No se cambia nada: la carpeta a "
                                  "medio armar se borra y la de antes queda como estaba.")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self._detener)
        fila4.addWidget(self.b_detener)
        fila4.addWidget(self.b_crear)
        v.addLayout(fila4)

        # lectura de fondo (OCR) de lo que la entrega no esperó
        self.hilo_fondo: QThread | None = None
        self.fondo: _TrabajoFondo | None = None
        fila_fondo = QHBoxLayout()
        self.lbl_fondo = QLabel("")
        self.lbl_fondo.setWordWrap(True)
        self.lbl_fondo.setStyleSheet("color:#1565C0")
        fila_fondo.addWidget(self.lbl_fondo, 1)
        self.b_parar_fondo = QPushButton("Detener lectura de fondo")
        self.b_parar_fondo.setVisible(False)
        self.b_parar_fondo.clicked.connect(lambda: self.detenerFondo(esperar=False))
        fila_fondo.addWidget(self.b_parar_fondo)
        v.addLayout(fila_fondo)

        self.tabla = QTableWidget(0, 5)
        self.tabla.setHorizontalHeaderLabels(["N.º", "Documento", "Estado", "Nombre en la entrega",
                                              "Observación"])
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        h.setSectionResizeMode(3, QHeaderView.Stretch)
        h.setSectionResizeMode(4, QHeaderView.Stretch)
        self.tabla.setColumnWidth(0, 50)
        self.tabla.setColumnWidth(2, 200)
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setToolTip("Doble clic en una fila: se abre la revisión con vista previa.")
        self.tabla.cellDoubleClicked.connect(lambda f, _c: self._vistaPrevia(f))
        self._filas: list = []
        v.addWidget(self.tabla, 1)

        fila5 = QHBoxLayout()
        self.b_vista = _boton("Revisar con vista previa")
        self.b_vista.setToolTip("Ventana grande: lista del índice + las hojas de cada archivo "
                                "entregado, con «Mostrar en carpeta» y «Copiar observación».")
        self.b_vista.setEnabled(False)
        self.b_vista.clicked.connect(lambda: self._vistaPrevia(-1))   # abre en lo pendiente
        fila5.addWidget(self.b_vista)
        fila5.addStretch()
        self.b_carpeta = _boton("Abrir carpeta de entrega")
        self.b_informe = _boton("Abrir informe")
        for x in (self.b_carpeta, self.b_informe):
            x.setEnabled(False)
            fila5.addWidget(x)
        self.b_carpeta.clicked.connect(lambda: self.ultimo and self._abrir(self.ultimo["carpeta"]))
        self.b_informe.clicked.connect(lambda: self.ultimo and self._abrir(self.ultimo["informe"]))
        v.addLayout(fila5)

    # -------------------------------------------------------------- acciones
    @staticmethod
    def _abrir(ruta):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def _carpetas(self) -> list[str]:
        return [self.l_carpetas.item(i).text() for i in range(self.l_carpetas.count())]

    def _elegirIndice(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Elegir índice de documentos",
                                              self._carpetas()[0] if self._carpetas() else "",
                                              "Índice (*.docx *.xlsx)")
        if not ruta:
            return
        self.e_indice.setText(ruta)
        try:
            entradas, convenio = leerIndice(ruta)
        except Exception as e:
            QMessageBox.warning(self, "Índice", f"No se pudo leer el índice:\n{e}")
            return
        self.e_nombre.setText(nombreSugerido(convenio, self.e_destino.text().strip() or None))
        n = sum(len(x.pedidos) for x in entradas)
        fis = sum(x.soporte == "fisico" for x in entradas)
        self.lbl.setText(f"Índice leído: {len(entradas)} documento(s), {n} archivo(s)"
                         + (f", convenio {convenio}" if convenio else "")
                         + (f". {fis} documento(s) marcados como FÍSICO en la columna ORIGEN." if fis else "."))
        # sugerencias: buscar en la carpeta del convenio (sobre la del indice)
        if not self._carpetas():
            p = Path(ruta).parent
            if p.parent.name and any(k in p.name.upper() for k in ("INFORME", "CIERRE", "CONTROL")):
                p = p.parent
            self.l_carpetas.addItem(str(p))
        if not self.e_destino.text():  # por defecto, dentro de la carpeta del convenio
            self.e_destino.setText(self._carpetas()[0])
        # si ya hay una carpeta de entrega de este convenio, se sugiere esa (se actualiza)
        self.e_nombre.setText(nombreSugerido(convenio, self.e_destino.text().strip() or None))

    def _elegirInforme(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Elegir el informe final",
                                              str(Path(self.e_indice.text()).parent)
                                              if self.e_indice.text() else "",
                                              "Informe Word (*.docx)")
        if ruta:
            self.e_informe.setText(ruta)
            if not self._carpetas():   # la carpeta del convenio (sobre 09_INFORME_CIERRE)
                p = Path(ruta).parent
                if p.parent.name and any(k in p.name.upper() for k in ("INFORME", "CIERRE", "CONTROL")):
                    p = p.parent
                self.l_carpetas.addItem(str(p))
            if not self.e_destino.text() and self._carpetas():
                self.e_destino.setText(self._carpetas()[0])

    # ------------------------------------------------- índice desde el informe
    def _crearIndice(self):
        informe = self.e_informe.text().strip()
        if not informe:
            self._elegirInforme()
            informe = self.e_informe.text().strip()
            if not informe:
                return
        if not (Path(informe).is_file() and informe.lower().endswith(".docx")):
            QMessageBox.information(self, "Informe final", "Elija el informe final en Word (.docx).")
            return
        if not self._carpetas():
            QMessageBox.information(self, "Faltan carpetas",
                                    "Agregue la carpeta del convenio (con sus subcarpetas) para buscar "
                                    "dónde está cada documento.")
            return
        if self.ocupado():
            return
        self.b_crear_indice.setEnabled(False)
        self.b_crear.setEnabled(False)
        self.hilo = QThread(self)
        # el índice que ya tiene (el de arriba) se ACTUALIZA, no se crea otro (David 2026-12-30)
        self.trabajo = _TrabajoIndice(informe, self._carpetas(), self.e_indice.text().strip() or None)
        self.trabajo.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajo.ejecutar)
        self.trabajo.avance.connect(self.lbl.setText)
        self.trabajo.terminado.connect(self._indiceListo)
        self.trabajo.fallo.connect(self._indiceFallo)
        self.trabajo.terminado.connect(self.hilo.quit)
        self.trabajo.fallo.connect(self.hilo.quit)
        self.hilo.finished.connect(self.trabajo.deleteLater)
        self.hilo.start()

    def _indiceFallo(self, msg: str):
        self.b_crear_indice.setEnabled(True)
        self.b_crear.setEnabled(True)
        self.lbl.setText("")
        QMessageBox.critical(self, "No se pudo crear el índice", msg)

    def _indiceListo(self, r: dict):
        self.b_crear_indice.setEnabled(True)
        self.b_crear.setEnabled(True)
        self.e_indice.setText(str(r["docx"]))
        try:
            entradas, convenio = leerIndice(r["docx"])
            if convenio and not self.e_nombre.text():
                self.e_nombre.setText(nombreSugerido(convenio, self.e_destino.text().strip() or None))
        except Exception:
            pass
        hecho = "Índice ACTUALIZADO (el mismo archivo)" if r.get("actualizado") else "Índice creado"
        texto = (f"{hecho}: «{Path(r['docx']).name}» con {r['documentos']} documentos; "
                 f"{r['ubicados']} ubicados en las carpetas"
                 + (f", {r['revisar']} para revisar (en amarillo)" if r["revisar"] else "") + ". "
                 "Ya quedó elegido arriba: revíselo y pulse «Crear carpeta de entrega».")
        if r.get("actualizado"):
            donde = r.get("retirado") or ""
            texto += (" La versión anterior se guardó en " + ("la Papelera" if donde == "Papelera" else
                                                               f"«{donde}»") + "." if donde else "")
            m = r.get("a_mano") or {}
            partes = [f"{m[k]} {t}" for k, t in (("cambiados", "fila(s) que usted cambió"),
                                                 ("agregados", "fila(s) que usted agregó"),
                                                 ("quitados", "fila(s) que usted quitó")) if m.get(k)]
            if partes:
                texto += " Se respetó lo que hizo a mano en el índice anterior: " + ", ".join(partes) + "."
        if r.get("aviso"):
            texto += "\n\nOJO: " + r["aviso"]
        sin_fila = r.get("sin_fila") or []
        if sin_fila:   # frases que parecen documentos y no tienen fila (revisión 2026-12-22)
            texto += (f"\n\nOJO: {len(sin_fila)} frase(s) del informe parecen citar un documento "
                      "que NO quedó en el índice. Están en la hoja «REVISAR - SIN FILA» del Excel de "
                      "revisión; si son documentos, agréguelos al índice a mano.")
        self.lbl.setText(texto)
        caja = QMessageBox(self)
        caja.setWindowTitle(hecho.split(" (")[0])
        caja.setText(texto)
        b_word = caja.addButton("Abrir el índice (Word)", QMessageBox.AcceptRole)
        b_xlsx = caja.addButton("Abrir el Excel de revisión", QMessageBox.ActionRole)
        caja.addButton("Cerrar", QMessageBox.RejectRole)
        caja.exec()
        if caja.clickedButton() is b_word:
            self._abrir(r["docx"])
        elif caja.clickedButton() is b_xlsx:
            self._abrir(r["xlsx"])

    def _agregarCarpeta(self):
        ruta = QFileDialog.getExistingDirectory(self, "Carpeta donde buscar los archivos")
        if ruta and ruta not in self._carpetas():
            self.l_carpetas.addItem(str(Path(ruta)))
            if not self.e_destino.text():
                self.e_destino.setText(str(Path(ruta)))

    def _elegirDestino(self):
        ruta = QFileDialog.getExistingDirectory(self, "Dónde crear la carpeta de entrega",
                                                self.e_destino.text())
        if ruta:
            self.e_destino.setText(str(Path(ruta)))

    def _crear(self):
        indice, carpetas = self.e_indice.text().strip(), self._carpetas()
        padre, nombre = self.e_destino.text().strip(), self.e_nombre.text().strip()
        if not indice or not Path(indice).is_file():
            QMessageBox.information(self, "Falta el índice", "Elija el índice de documentos.")
            return
        if not carpetas:
            QMessageBox.information(self, "Faltan carpetas", "Agregue al menos una carpeta donde buscar.")
            return
        if not padre or not nombre:
            QMessageBox.information(self, "Falta el destino",
                                    "Indique dónde crear la carpeta y su nombre.")
            return
        informe_final = self.e_informe.text().strip() or None
        if informe_final and not (Path(informe_final).is_file()
                                  and informe_final.lower().endswith(".docx")):
            QMessageBox.information(self, "Informe final",
                                    "El informe final debe ser un archivo Word (.docx) que exista. "
                                    "Déjelo vacío si no quiere marcar los PDF.")
            return
        if any(c in nombre for c in '\\/:*?"<>|'):
            QMessageBox.information(self, "Nombre", 'El nombre no puede llevar \\ / : * ? " < > |')
            return
        if self.fondoOcupado():   # la lectura de fondo y la entrega no escriben a la vez
            self.detenerFondo(esperar=True)
        self.b_crear.setEnabled(False)
        self.b_crear_indice.setEnabled(False)
        self.tabla.setRowCount(0)
        self.hilo = QThread(self)
        _t, esperar, _f = OPCIONES_OCR[self.c_ocr.currentIndex()]
        self.trabajo = _Trabajo(indice, carpetas, str(Path(padre) / nombre),
                              self.c_indice.isChecked(), self.c_escaneos.isChecked(),
                              informe_final, esperar_ocr=esperar)
        self.trabajo.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajo.ejecutar)
        self.trabajo.avance.connect(self.lbl.setText)
        self.trabajo.terminado.connect(self._alTerminar)
        self.trabajo.fallo.connect(self._alFallar)
        self.trabajo.detenido.connect(self._alDetener)
        self.trabajo.terminado.connect(self.hilo.quit)
        self.trabajo.fallo.connect(self.hilo.quit)
        self.trabajo.detenido.connect(self.hilo.quit)
        self.hilo.finished.connect(self.trabajo.deleteLater)
        self.b_detener.setEnabled(True)
        self.hilo.start()

    def _detener(self):
        if self.ocupado() and getattr(self, "trabajo", None) is not None:
            self.trabajo.parar.set()
            self.b_detener.setEnabled(False)
            self.lbl.setText("Deteniendo… (termina el documento que está copiando)")

    def _alDetener(self, msg: str):
        self.b_detener.setEnabled(False)
        self.b_crear.setEnabled(True)
        self.b_crear_indice.setEnabled(True)
        self.lbl.setText(msg)

    def _alFallar(self, msg: str):
        self.b_detener.setEnabled(False)
        self.b_crear.setEnabled(True)
        self.b_crear_indice.setEnabled(True)
        self.lbl.setText("")
        QMessageBox.critical(self, "No se pudo crear la entrega", msg)

    def _alTerminar(self, r: dict):
        self.b_detener.setEnabled(False)
        self.b_crear.setEnabled(True)
        self.b_crear_indice.setEnabled(True)
        self.ultimo = r
        s = r["resumen"]
        texto = (f"Listo: «{Path(r['carpeta']).name}»"
                 + (f" ({s['Carpeta existente']})" if s.get("Carpeta existente") else "")
                 + f". Copiados {s['Copiados']}, "
                 f"para revisar {s['Copiados para revisar'] + s['Extraídos para revisar']}, "
                 f"no encontrados {s['No encontrados'] + s['No hallados dentro del PDF']}"
                 + (f", físicos sin escanear {s['Físicos (falta escanear)']}"
                    if s["Físicos (falta escanear)"] else "")
                 + f" (de {s['Archivos pedidos']} archivos del índice)."
                 + (f" {s['Extraídos de un PDF grande']} documento(s) se sacaron de un PDF grande "
                    "(solo sus hojas)." if s["Extraídos de un PDF grande"] else "")
                 + (f" {s['Hojas con texto buscable (OCR guardado)']} hoja(s) escaneadas quedaron "
                    "con su texto (se puede buscar con Ctrl+F)."
                    if s.get("Hojas con texto buscable (OCR guardado)") else "")
                 + (f" {s['Citados en el informe (marcados en el PDF)']} PDF(s) llevan marcado en "
                    "amarillo lo que cita el informe final." if s.get("Informe final") else "")
                 + (f" Índice con enlaces: «{r['indice_pdf'].name}» (clic en un documento y se "
                    "abre)." if r.get("indice_pdf") else ""))
        if s.get("Puestos a mano y renombrados"):
            texto += (f" Lo que usted puso a mano quedó con su nombre correcto: "
                      f"{s['Puestos a mano y renombrados']}.")
        if s.get("Puestos a mano que no son de ninguna fila del índice"):
            texto += (" Puestos a mano que no corresponden a ninguna fila (no se tocaron): "
                      f"{s['Puestos a mano que no son de ninguna fila del índice']}.")
        if str(s.get("Nombres con formato «N.º - fecha - documento»", "todos")) != "todos":
            texto += f" Nombres sin el formato: {s['Nombres con formato «N.º - fecha - documento»']}."
        if (s["No encontrados"] or s["Copiados para revisar"] or s["Físicos (falta escanear)"]
                or s["Extraídos para revisar"] or s["No hallados dentro del PDF"]):
            texto += " Vea el informe."
        prog = r.get("progreso")
        if prog:   # ¿quedó completo? ¿qué se encontró ahora que antes faltaba?
            texto = textoAvance(prog) + "\n" + texto
        self.lbl.setText(texto)
        self._actualizarBoton()
        nuevos = {id(x) for x in (prog or {}).get("hallados_ahora", [])}
        filas = sorted(r["resultados"], key=lambda x: (ESTADOS_ORDEN[x.estado],
                                                        x.destino.name if x.destino else ""))
        self._filas = filas
        self._sin_aplicar = {}
        for x in filas:
            i = self.tabla.rowCount()
            self.tabla.insertRow(i)
            valores = [x.entrada.numero, x.entrada.documento, x.estadoTexto,
                       x.destino.name if x.destino else x.pedido.nombre,
                       " ".join(y for y in ("NUEVO: antes faltaba, se encontró ahora."
                                            if id(x) in nuevos else "", x.observacion, f"Citado en el informe: {x.citado}."
                                            if x.citado else "", f"AVISO sobre el índice: {x.aviso}" if x.aviso else "") if y)]
            for c, val in enumerate(valores):
                it = QTableWidgetItem(val)
                it.setToolTip(val if c != 3 or not x.origen else f"Copiado desde: {x.origen}")
                if c == 2:
                    it.setForeground(QColor(COLOR[x.estado]))
                    fnt = it.font()
                    fnt.setBold(True)
                    it.setFont(fnt)
                self.tabla.setItem(i, c, it)
        self.b_carpeta.setEnabled(True)
        self.b_informe.setEnabled(True)
        self.b_vista.setEnabled(bool(filas))
        sin_leer = r.get("sin_leer") or {}
        if sin_leer:
            _t, _e, de_fondo = OPCIONES_OCR[self.c_ocr.currentIndex()]
            if de_fondo:
                self._empezarFondo(sin_leer, r)
            else:
                self.lbl_fondo.setText(f"Se saltaron {len(sin_leer)} PDF escaneado(s) sin leer. "
                                       "Para usarlos, elija «leerlos de fondo» o «leerlos ahora».")
        from gui.vista_entrega import PENDIENTES
        pend = sum(any(k in x.estado for k in PENDIENTES) for x in filas)
        self.b_vista.setText(f"Revisar lo pendiente ({pend})" if pend else "Revisar con vista previa")
        volver, self._reabrir = getattr(self, "_reabrir", None), None
        if volver is None:   # resumen al terminar (revisión 2026-12-22)
            self._mostrarResumen(r, pend)
        if volver is not None:   # viene de «Aplicar mis decisiones»: vuelve a la revisión
            from PySide6.QtCore import QTimer
            igual = next((x for x in filas if x.entrada.numero == volver[0]
                          and volver[1] in (x.entrada.documento, x.entrada.original)), None) \
                or next((x for x in filas if x.entrada.numero == volver[0]), None)   # cambió de clase
            QTimer.singleShot(0, lambda: self._vistaPrevia(filas.index(igual) if igual else -1))

    def _mostrarResumen(self, r: dict, pendientes: int = 0):
        """Al terminar: qué salió bien, qué debe revisar y un botón para abrir la carpeta. No bloquea
        la pantalla (se puede cerrar y seguir)."""
        d = resumenFinal(r)
        partes = []
        if d["bien"]:
            partes.append("Salió bien:\n" + "\n".join("✓ " + x for x in d["bien"]))
        if d["revisar"]:
            partes.append("Revise usted:\n" + "\n".join("• " + x for x in d["revisar"]))
        else:
            partes.append("No hay nada pendiente de revisar.")
        caja = QMessageBox(self)
        caja.setWindowTitle("Carpeta de entrega lista")
        caja.setIcon(QMessageBox.Warning if d["revisar"] else QMessageBox.Information)
        caja.setText(f"Listo: «{Path(r['carpeta']).name}»")
        caja.setInformativeText("\n\n".join(partes))
        b_abrir = caja.addButton("Abrir la carpeta de entrega", QMessageBox.AcceptRole)
        b_rev = caja.addButton(f"Revisar lo pendiente ({pendientes})", QMessageBox.ActionRole) \
            if pendientes else None
        caja.addButton("Cerrar", QMessageBox.RejectRole)
        caja.setDefaultButton(b_abrir)

        def _elegido(b):
            if b is b_abrir:
                self._abrir(r["carpeta"])
            elif b_rev is not None and b is b_rev:
                self._vistaPrevia(0)
        caja.buttonClicked.connect(_elegido)
        self._caja_resumen = caja
        caja.open()

    def _vistaPrevia(self, fila: int = 0):
        """Revisión rápida con vista previa (pedido de David, 2026-12-07)."""
        if not self._filas:
            return
        from gui.vista_entrega import VistaEntrega
        dlg = VistaEntrega(self._filas, COLOR, Path(self.ultimo["carpeta"]) if self.ultimo else None,
                           self, convenio=(self.ultimo or {}).get("convenio", ""), memoria=_memoria(),
                           decididos=self._sin_aplicar)
        if 0 <= fila < len(self._filas):
            dlg.irADocumento(self._filas[fila])
        dlg.showMaximized()
        dlg.exec()
        if dlg.aplicar:   # «Aplicar mis decisiones»: rehacer la entrega y volver al mismo documento
            x = dlg.documento_actual
            self._reabrir = (x.entrada.numero, x.entrada.documento) if x else ("", "")
            self._crear()
            if not self.ocupado():   # no arrancó (falta algo): no volver a abrir después
                self._reabrir = None

    def _carpetaEntrega(self) -> Path | None:
        padre, nombre = self.e_destino.text().strip(), self.e_nombre.text().strip()
        return Path(padre) / nombre if padre and nombre else None

    def _actualizarBoton(self):
        c = self._carpetaEntrega()
        self.b_crear.setText("Actualizar carpeta de entrega" if c and c.is_dir()
                             else "Crear carpeta de entrega")

    def _revisarAnterior(self):
        """Si esa carpeta de entrega ya se hizo: qué faltaba y en qué carpetas se buscó, para
        seguir completándola de a poco (agregar carpetas o archivos y volver a pulsar)."""
        self._actualizarBoton()
        if self.ocupado():
            return
        c = self._carpetaEntrega()
        antes = revisionAnterior(c) if c else None
        if not antes:
            return
        for carpeta in antes["carpetas"]:   # se vuelve a buscar donde ya se buscó
            if carpeta not in self._carpetas() and Path(carpeta).is_dir():
                self.l_carpetas.addItem(carpeta)
        n = len(antes["faltan"])
        if not n:
            self.lbl.setText(f"«{c.name}» ya se revisó ({antes['fecha']}) y el índice quedó COMPLETO. "
                             "Si cambió el índice o los archivos, pulse «Actualizar carpeta de entrega».")
            return
        self.lbl.setText(f"«{c.name}» ya se revisó ({antes['fecha']}): faltan {n} documento(s) del "
                         "índice (abajo). Agregue la carpeta donde puedan estar, o ponga los "
                         "archivos en las carpetas de la lista, y pulse «Actualizar carpeta de "
                         "entrega»: se busca de nuevo y le digo cuáles aparecieron.")
        self.tabla.setRowCount(0)
        self._filas = []
        self.b_vista.setEnabled(False)
        for f in antes["faltan"]:
            i = self.tabla.rowCount()
            self.tabla.insertRow(i)
            for col, val in enumerate([f["numero"], f["documento"], f["estado"], f["archivo"],
                                       "Faltaba la vez anterior."]):
                it = QTableWidgetItem(val)
                if col == 2:
                    it.setForeground(QColor(COLOR.get(f["estado"], "#C62828")))
                self.tabla.setItem(i, col, it)

    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: dónde buscar, dónde crear la entrega, índice e informe."""
        if forzar:
            self.l_carpetas.clear()
        if not self._carpetas():
            self.l_carpetas.addItem(carpeta)
        ponerTexto(self.e_destino, carpeta, forzar)
        ponerTexto(self.e_indice, rutaPaso(estado, "indice"), forzar)
        ponerTexto(self.e_informe, rutaPaso(estado, "informe"), forzar)
        if forzar or not self.e_nombre.text().strip():
            self.e_nombre.setText(nombreSugerido(getattr(estado, "numero", "") or "",
                                                 self.e_destino.text().strip() or None))

    def ocupado(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()

    # ------------------------------------------------------- lectura de fondo
    def fondoOcupado(self) -> bool:
        return self.hilo_fondo is not None and self.hilo_fondo.isRunning()

    def _empezarFondo(self, sin_leer: dict, r: dict):
        if self.fondoOcupado():
            return
        self.hilo_fondo = QThread(self)
        self.fondo = _TrabajoFondo(sin_leer, self._carpetas(), [r["carpeta"]])
        self.fondo.moveToThread(self.hilo_fondo)
        self.hilo_fondo.started.connect(self.fondo.ejecutar)
        self.fondo.avance.connect(lambda t: self.lbl_fondo.setText(
            f"Leyendo de fondo {len(sin_leer)} PDF escaneado(s) y luego el resto de la carpeta; "
            f"puede seguir trabajando. {t}"))
        self.fondo.terminado.connect(lambda res: self._fondoListo(res, len(sin_leer)))
        self.fondo.terminado.connect(self.hilo_fondo.quit)
        self.hilo_fondo.finished.connect(self.fondo.deleteLater)
        self.lbl_fondo.setText(f"Leyendo de fondo {len(sin_leer)} PDF escaneado(s); puede seguir "
                               "trabajando.")
        self.b_parar_fondo.setVisible(True)
        self.hilo_fondo.start()

    def _fondoListo(self, res: dict, pendientes: int):
        self.b_parar_fondo.setVisible(False)
        if res.get("detenido"):
            self.lbl_fondo.setText(f"Lectura de fondo detenida: {res['pdfs']} de {res['total']} PDF "
                                   "quedaron leídos (lo leído no se pierde).")
            return
        err = f" No se pudieron leer: {'; '.join(res['errores'][:3])}." if res["errores"] else ""
        self.lbl_fondo.setText(f"Listo: ya se leyeron de fondo los {pendientes} PDF escaneado(s) que "
                               "faltaban y el resto de la carpeta. Pulse «Actualizar carpeta de "
                               "entrega» para que los use." + err)

    def detenerFondo(self, esperar: bool = True):
        """Para la lectura de fondo (al cerrar el programa o al volver a crear la entrega)."""
        if self.fondo is not None and self.fondoOcupado():
            self.fondo.parar.set()
            if esperar:
                self.hilo_fondo.quit()
                self.hilo_fondo.wait(120000)
