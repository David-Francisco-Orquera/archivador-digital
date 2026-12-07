"""Pantalla "Buscar en el índice" (antes el programa Buscador de Indice v1.3).

1. Elija el indice (.docx o .xlsx).  2. Agregue las carpetas donde estan los documentos.
3. BUSCAR: dice donde esta cada documento y con que nombre (por el nombre y por lo que dice
dentro del PDF).  4. Seleccione y pulse IMPRIMIR, o JUNTAR EN UN SOLO PDF.
El motor es herramientas/buscador_motor.py (sin cambios de logica)."""
from __future__ import annotations

import csv
import datetime
import os
import shutil
import time
import traceback

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QGuiApplication
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QDialog, QFileDialog, QHBoxLayout, QHeaderView, QLabel,
    QLineEdit, QMenu, QMessageBox, QPlainTextEdit, QSplitter, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget,
)

from gui.herramientas_comun import ponerCarpetas, ponerTexto, rutaPaso
from gui.herramientas_comun import (ListaCarpetas, Puente, abrir, boton, guardar_json, leer_json,
                                    log_error, mandar_a_imprimir, mostrar_en_carpeta, ruta_datos)
from herramientas import buscador_motor as motor
from herramientas.xlsx_simple import escribir_xlsx
from utilidades.comunes import carpeta_base

CONFIG = "buscador_indice.json"
CACHE = "buscador_cache_textos.json"
COLORES = {
    "Verificado": "#c8ecc8",
    "Encontrado": "#e4f5e4",
    "Elegido a mano": "#d6e9ff",
    "Revisar": "#fff0b8",
    "No encontrado": "#f8d0d0",
}
BUENOS = ("Verificado", "Encontrado", "Elegido a mano")
COLUMNAS = ("N°", "Documento del índice", "Estado", "Nombre del archivo",
            "Por qué (lo que coincide)", "Dónde está (carpeta)")


def _celda(texto, color=None):
    it = QTableWidgetItem(str(texto))
    it.setFlags(it.flags() & ~Qt.ItemIsEditable)
    if color:
        it.setBackground(QColor(color))
    return it


class PantallaBuscador(QWidget):
    def __init__(self):
        super().__init__()
        self.cfg = leer_json(CONFIG)
        self.renglones = []
        self.biblio = None
        self._ocupado = False
        self.puente = Puente()
        self.puente.aviso.connect(lambda t, f: self.lbl_estado.setText(t))
        self.puente.fin.connect(lambda fn: fn())

        v = QVBoxLayout(self)
        titulo = QLabel("Buscar en el índice")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel("Elija el índice del convenio y las carpetas donde están los documentos. "
                       "El programa dice dónde está cada documento y con qué nombre, revisando también "
                       "lo que dice dentro de los PDF. Después puede abrirlos, imprimirlos o juntarlos en un solo PDF.")
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        # ---- indice y carpetas
        fila = QHBoxLayout()
        fila.addWidget(QLabel("1. Índice:"))
        self.e_indice = QLineEdit(self.cfg.get("indice", ""))
        self.e_indice.setPlaceholderText("índice .docx o .xlsx")
        fila.addWidget(self.e_indice, 1)
        b_ind = boton("Elegir índice…")
        b_ind.clicked.connect(self._elegirIndice)
        fila.addWidget(b_ind)
        self.b_buscar = boton("3. BUSCAR", principal=True)
        self.b_buscar.setMinimumWidth(150)
        self.b_buscar.clicked.connect(self.buscar)
        fila.addWidget(self.b_buscar)
        v.addLayout(fila)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("2. Carpetas\ndonde buscar:"), 0, Qt.AlignTop)
        self.carpetas = ListaCarpetas(self.cfg.get("carpetas", []), self._carpetasCambiaron,
                                      titulo_dialogo="Carpeta donde están los documentos")
        fila.addWidget(self.carpetas, 1)
        v.addLayout(fila)

        fila = QHBoxLayout()
        self.c_contenido = QCheckBox("Revisar dentro de los PDF (más seguro)")
        self.c_contenido.setChecked(self.cfg.get("revisar_contenido", True))
        self.c_sin_carpeta = QCheckBox("No buscar en la carpeta del índice (ahí está su informe de cierre)")
        self.c_sin_carpeta.setChecked(self.cfg.get("sin_carpeta_indice", True))
        fila.addWidget(self.c_contenido)
        fila.addWidget(self.c_sin_carpeta)
        fila.addStretch()
        self.lbl_descartados = QLabel("")
        self.lbl_descartados.setStyleSheet("color: #7a4b00;")
        fila.addWidget(self.lbl_descartados)
        v.addLayout(fila)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("Filtrar lista:"))
        self.e_filtro = QLineEdit()
        self.e_filtro.setMaximumWidth(300)
        self.e_filtro.textChanged.connect(lambda _: self.llenarTabla())
        fila.addWidget(self.e_filtro)
        self.c_faltan = QCheckBox("Ver solo los que faltan o hay que revisar")
        self.c_faltan.toggled.connect(lambda _: self.llenarTabla())
        fila.addWidget(self.c_faltan)
        fila.addStretch()
        b_libre = boton("Buscar un archivo por nombre o número…")
        b_libre.clicked.connect(self.busquedaLibre)
        fila.addWidget(b_libre)
        v.addLayout(fila)

        # ---- tabla
        self.tabla = QTableWidget(0, len(COLUMNAS))
        self.tabla.setHorizontalHeaderLabels(COLUMNAS)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.tabla.verticalHeader().setVisible(False)
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.Interactive)
        for c, w in enumerate((50, 360, 110, 280, 300, 280)):
            self.tabla.setColumnWidth(c, w)
        h.setStretchLastSection(True)
        self.tabla.cellDoubleClicked.connect(lambda *_: self.abrirSel())
        self.tabla.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tabla.customContextMenuRequested.connect(self._menu)
        v.addWidget(self.tabla, 1)

        fila = QHBoxLayout()
        for texto, fn in (("Abrir", self.abrirSel), ("Mostrar en la carpeta", self.carpetaSel),
                          ("Elegir otro archivo…", self.elegirOtro),
                          ("Seleccionar encontrados", self.selEncontrados),
                          ("Guardar informe (Excel)", self.guardarInforme),
                          ("Copiar a una carpeta…", self.copiarACarpeta)):
            b = boton(texto)
            b.clicked.connect(fn)
            fila.addWidget(b)
        fila.addStretch()
        v.addLayout(fila)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("4. Seleccione los documentos y:"))
        b_imp = boton("IMPRIMIR SELECCIONADOS", principal=True)
        b_imp.clicked.connect(self.imprimirSel)
        b_jun = boton("JUNTAR EN UN SOLO PDF E IMPRIMIR", principal=True)
        b_jun.clicked.connect(self.juntarPdf)
        fila.addWidget(b_imp)
        fila.addWidget(b_jun)
        fila.addStretch()
        v.addLayout(fila)

        self.lbl_estado = QLabel("Elija el índice y las carpetas, luego pulse BUSCAR.")
        self.lbl_estado.setObjectName("resumen")
        self.lbl_estado.setWordWrap(True)
        v.addWidget(self.lbl_estado)
        self._mostrarDescartados()

    # ------------------------------------------------------------ preferencias
    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: su índice y su carpeta."""
        cambio = ponerCarpetas(self.carpetas, carpeta, forzar)
        antes = self.e_indice.text()
        ponerTexto(self.e_indice, rutaPaso(estado, "indice"), forzar)
        if cambio or antes != self.e_indice.text():
            self._carpetasCambiaron()

    def ocupado(self) -> bool:
        return self._ocupado

    def guardarPreferencias(self):
        self.cfg["indice"] = self.e_indice.text().strip()
        self.cfg["carpetas"] = self.carpetas.carpetas()
        self.cfg["revisar_contenido"] = self.c_contenido.isChecked()
        self.cfg["sin_carpeta_indice"] = self.c_sin_carpeta.isChecked()
        guardar_json(CONFIG, self.cfg)

    def _carpetasCambiaron(self):
        self.biblio = None
        self.guardarPreferencias()

    def _elegirIndice(self):
        inicial = os.path.dirname(self.e_indice.text()) or os.path.expanduser("~")
        ruta, _ = QFileDialog.getOpenFileName(self, "Elija el índice", inicial,
                                              "Índice (*.docx *.xlsx *.xlsm *.csv *.txt);;Todos (*.*)")
        if ruta:
            self.e_indice.setText(os.path.normpath(ruta))
            self.guardarPreferencias()

    # ------------------------------------------------------------ buscar
    def buscar(self):
        if self._ocupado:
            return
        indice = self.e_indice.text().strip().strip('"')
        carpetas = self.carpetas.carpetas()
        if not indice or not os.path.isfile(indice):
            QMessageBox.warning(self, "Falta el índice", "Elija primero el archivo del índice (.docx o .xlsx).")
            return
        if not carpetas:
            QMessageBox.warning(self, "Faltan carpetas", "Agregue al menos una carpeta donde buscar.")
            return
        faltan = [c for c in carpetas if not os.path.isdir(c)]
        if faltan:
            QMessageBox.warning(self, "Carpeta no disponible",
                                "No se encuentra:\n\n" + "\n".join(faltan) +
                                "\n\n¿Está conectada la flash o la red? Se buscará en las demás.")
            carpetas = [c for c in carpetas if os.path.isdir(c)]
            if not carpetas:
                return
        try:
            self.renglones = motor.leer_indice(indice)
        except Exception as e:
            log_error(traceback.format_exc())
            QMessageBox.critical(self, "No se pudo leer el índice", str(e))
            return
        if not self.renglones:
            QMessageBox.warning(self, "Índice vacío", "No se encontraron renglones en el índice.")
            return
        self.guardarPreferencias()
        self._ocupado = True
        self.b_buscar.setEnabled(False)
        self.lbl_estado.setText("Revisando carpetas…")
        leer = self.c_contenido.isChecked()
        excluir_c = []
        carpeta_indice = os.path.dirname(os.path.abspath(indice))
        if self.c_sin_carpeta.isChecked():
            ci = os.path.normcase(carpeta_indice)
            # solo si la carpeta del indice no es (ni contiene) una de las carpetas elegidas
            if not any(os.path.normcase(os.path.abspath(c)) == ci or
                       os.path.normcase(os.path.abspath(c)).startswith(ci + os.sep) for c in carpetas):
                excluir_c.append(carpeta_indice)
        base_indice = os.path.splitext(os.path.abspath(indice))[0]
        excluir_a = [indice] + [base_indice + e for e in (".pdf", ".docx", ".xlsx", ".doc", ".xls")]
        descartados = set(self.cfg.get("excluidos", []))
        renglones = self.renglones

        def trabajo():
            try:
                aviso = lambda t: self.puente.aviso.emit(t, -1)
                b = motor.Biblioteca()
                b.escanear(carpetas, aviso=aviso, excluir_carpetas=excluir_c, excluir_archivos=excluir_a)
                for a in b.archivos:
                    if a.ruta in descartados:
                        a.descartado = True
                if leer:
                    b.leer_contenido(motor.CacheTextos(ruta_datos(CACHE)), aviso=aviso)
                aviso("Comparando con el índice…")
                motor.emparejar(renglones, b)
                self.puente.fin.emit(lambda: self._finBusqueda(b, None))
            except Exception:
                err = traceback.format_exc()
                log_error(err)
                self.puente.fin.emit(lambda: self._finBusqueda(None, err))

        self.puente.correr(trabajo)

    def _finBusqueda(self, biblio, error):
        self._ocupado = False
        self.b_buscar.setEnabled(True)
        if error:
            QMessageBox.critical(self, "Error", "Ocurrió un error al buscar:\n\n" + error.strip().splitlines()[-1])
            self.lbl_estado.setText("Error. Detalle en logs\\herramientas_errores.log")
            return
        self.biblio = biblio
        self.llenarTabla()
        self.actualizarResumen()
        self._mostrarDescartados()

    # ------------------------------------------------------------ descartados
    def _mostrarDescartados(self):
        n = len(self.cfg.get("excluidos", []))
        self.lbl_descartados.setText(("Descartados por usted: %d (clic derecho para permitirlos)" % n) if n else "")

    def descartar(self, a):
        lista = self.cfg.setdefault("excluidos", [])
        if a.ruta not in lista:
            lista.append(a.ruta)
        guardar_json(CONFIG, self.cfg)
        a.descartado = True
        self.reemparejar()

    def permitirDescartados(self):
        n = len(self.cfg.get("excluidos", []))
        if not n:
            QMessageBox.information(self, "Descartados", "No hay archivos descartados.")
            return
        if QMessageBox.question(self, "Descartados", "¿Volver a permitir los %d archivos que descartó?" % n) \
                != QMessageBox.Yes:
            return
        self.cfg["excluidos"] = []
        guardar_json(CONFIG, self.cfg)
        if self.biblio:
            for a in self.biblio.archivos:
                a.descartado = False
            self.reemparejar()
        self._mostrarDescartados()

    def reemparejar(self):
        if not self.biblio:
            return
        manuales = {r.orden: r.elegido for r in self.renglones if r.manual}
        motor.emparejar(self.renglones, self.biblio)
        for r in self.renglones:
            if r.orden in manuales:
                r.elegido = manuales[r.orden]
                r.manual = r.elegido is not None
        self.llenarTabla()
        self.actualizarResumen()
        self._mostrarDescartados()

    def descartarSel(self):
        r = self.uno()
        if not r or not r.elegido:
            return
        a = r.elegido
        if QMessageBox.question(self, "No proponer este archivo",
                                "¿No volver a proponer este archivo para ningún documento del índice?\n\n%s\n\n"
                                "(Útil para su propio informe de cierre o listas que solo mencionan los documentos.)"
                                % a.nombre) == QMessageBox.Yes:
            r.manual = False
            self.descartar(a)

    # ------------------------------------------------------------ tabla
    def actualizarResumen(self):
        estados = [r.estado for r in self.renglones]
        ok = sum(1 for e in estados if e in BUENOS)
        n_arch = len(self.biblio.archivos) if self.biblio else 0
        self.lbl_estado.setText("Índice: %d documentos  |  Verificados/encontrados: %d  |  Revisar (amarillo): %d  |  "
                                "No encontrados: %d  |  Archivos revisados: %d"
                                % (len(estados), ok, estados.count("Revisar"), estados.count("No encontrado"), n_arch))

    @staticmethod
    def _valores(r):
        a = r.elegido
        return (r.numero or r.orden, r.texto, r.estado, a.nombre if a else "", r.motivo, a.carpeta if a else "")

    def llenarTabla(self):
        elegidos = {r.orden for r in self.seleccionados(avisar=False)}
        filtro = motor.norm(self.e_filtro.text().strip())
        self.tabla.setRowCount(0)
        for r in self.renglones:
            if self.c_faltan.isChecked() and r.estado in BUENOS:
                continue
            vals = self._valores(r)
            if filtro and filtro not in motor.norm(" ".join(str(x) for x in vals)):
                continue
            f = self.tabla.rowCount()
            self.tabla.insertRow(f)
            color = COLORES.get(r.estado.split(" (")[0])
            for c, x in enumerate(vals):
                it = _celda(x, color)
                if c == 0:
                    it.setData(Qt.UserRole, r.orden)
                self.tabla.setItem(f, c, it)
            if r.orden in elegidos:
                self.tabla.selectRow(f)

    def refrescarFila(self, r):
        for f in range(self.tabla.rowCount()):
            if self.tabla.item(f, 0).data(Qt.UserRole) == r.orden:
                color = COLORES.get(r.estado.split(" (")[0])
                for c, x in enumerate(self._valores(r)):
                    self.tabla.setItem(f, c, _celda(x, color))
                self.tabla.item(f, 0).setData(Qt.UserRole, r.orden)
        self.actualizarResumen()

    def seleccionados(self, avisar=True):
        por_orden = {r.orden: r for r in self.renglones}
        filas = sorted({i.row() for i in self.tabla.selectedIndexes()})
        rs = [por_orden[self.tabla.item(f, 0).data(Qt.UserRole)] for f in filas
              if self.tabla.item(f, 0) and self.tabla.item(f, 0).data(Qt.UserRole) in por_orden]
        rs.sort(key=lambda r: r.orden)
        if not rs and avisar:
            QMessageBox.information(self, "Nada seleccionado", "Seleccione uno o varios renglones de la lista.\n"
                                    "(Ctrl o Mayús + clic para varios; Ctrl+A para todos)")
        return rs

    def uno(self):
        rs = self.seleccionados()
        return rs[0] if rs else None

    def _menu(self, pos):
        if self.tabla.itemAt(pos) is None:
            return
        m = QMenu(self)
        for texto, fn in (("Abrir", self.abrirSel), ("Mostrar en la carpeta", self.carpetaSel),
                          ("Elegir otro archivo…", self.elegirOtro), ("Copiar ruta del archivo", self.copiarNombre),
                          None, ("Este archivo no es: no proponerlo nunca", self.descartarSel),
                          ("Volver a permitir archivos descartados", self.permitirDescartados),
                          None, ("Imprimir", self.imprimirSel)):
            if texto is None:
                m.addSeparator()
            else:
                m.addAction(texto[0]).triggered.connect(texto[1])
        m.exec(self.tabla.viewport().mapToGlobal(pos))

    # ------------------------------------------------------------ acciones
    def abrirSel(self):
        rs = self.seleccionados()
        for r in rs[:10]:
            if r.elegido:
                try:
                    abrir(r.elegido.ruta)
                except OSError as e:
                    QMessageBox.critical(self, "No se pudo abrir", "%s\n\n%s" % (r.elegido.ruta, e))
        if rs and not any(r.elegido for r in rs):
            QMessageBox.information(self, "Sin archivo", "Ese documento no fue encontrado. Use 'Elegir otro archivo…'.")

    def carpetaSel(self):
        r = self.uno()
        if r and r.elegido:
            mostrar_en_carpeta(r.elegido.ruta)

    def copiarNombre(self):
        r = self.uno()
        if r and r.elegido:
            QGuiApplication.clipboard().setText(r.elegido.ruta)
            self.lbl_estado.setText("Copiado: " + r.elegido.ruta)

    def selEncontrados(self):
        con = {r.orden for r in self.renglones if r.elegido is not None}
        self.tabla.clearSelection()
        n = 0
        modo = self.tabla.selectionMode()
        self.tabla.setSelectionMode(QAbstractItemView.MultiSelection)
        for f in range(self.tabla.rowCount()):
            if self.tabla.item(f, 0).data(Qt.UserRole) in con:
                self.tabla.selectRow(f)
                n += 1
        self.tabla.setSelectionMode(modo)
        self.lbl_estado.setText("Seleccionados %d documentos con archivo." % n)

    def elegirOtro(self):
        r = self.uno()
        if r:
            DialogoElegir(self, r).exec()

    def busquedaLibre(self):
        if not self.biblio:
            carpetas = [c for c in self.carpetas.carpetas() if os.path.isdir(c)]
            if not carpetas:
                QMessageBox.information(self, "Faltan carpetas", "Agregue primero las carpetas donde buscar.")
                return
            self.lbl_estado.setText("Revisando carpetas…")
            QGuiApplication.processEvents()
            self.biblio = motor.Biblioteca()
            self.biblio.escanear(carpetas)
            self.lbl_estado.setText("Archivos revisados: %d" % len(self.biblio.archivos))
        DialogoElegir(self, None).exec()

    def imprimirSel(self):
        rs = self.seleccionados()
        if not rs:
            return
        con = [r for r in rs if r.elegido]
        sin = [r for r in rs if not r.elegido]
        if not con:
            QMessageBox.information(self, "Sin archivos", "Ninguno de los seleccionados tiene archivo encontrado.")
            return
        msg = "Se enviarán %d documentos a la impresora predeterminada, en el orden del índice." % len(con)
        if sin:
            msg += "\n\n%d seleccionados no tienen archivo y se saltarán." % len(sin)
        if len(con) > 1:
            msg += ("\n\nConsejo: con 'JUNTAR EN UN SOLO PDF E IMPRIMIR' sale todo como un solo trabajo "
                    "y no se mezcla el orden.")
        if QMessageBox.question(self, "Imprimir", msg, QMessageBox.Ok | QMessageBox.Cancel) != QMessageBox.Ok:
            return

        def trabajo():
            fallidos = []
            for i, r in enumerate(con, 1):
                self.puente.aviso.emit("Enviando a imprimir %d de %d: %s" % (i, len(con), r.elegido.nombre), -1)
                try:
                    mandar_a_imprimir(r.elegido.ruta)
                except OSError as e:
                    fallidos.append(r)
                    log_error("imprimir %s: %s" % (r.elegido.ruta, e))
                time.sleep(2.5)  # para que la cola de la impresora respete el orden
            self.puente.fin.emit(lambda: self._finImpresion(len(con) - len(fallidos), fallidos))

        self.puente.correr(trabajo)

    def _finImpresion(self, enviados, fallidos):
        self.lbl_estado.setText("Enviados a la impresora: %d" % enviados)
        if fallidos:
            nombres = "\n".join(" - " + r.elegido.nombre for r in fallidos[:15])
            if QMessageBox.question(self, "No se pudo imprimir directo",
                                    "Windows no tiene un programa para imprimir directo estos archivos:\n\n%s\n\n"
                                    "¿Abrirlos para imprimirlos con Ctrl+P?" % nombres) == QMessageBox.Yes:
                for r in fallidos[:10]:
                    try:
                        abrir(r.elegido.ruta)
                    except OSError:
                        pass

    def juntarPdf(self):
        rs = self.seleccionados()
        if not rs:
            return
        con = [r for r in rs if r.elegido]
        pdfs = [r for r in con if r.elegido.ext == ".pdf"]
        otros = [r for r in con if r.elegido.ext != ".pdf"]
        if not pdfs:
            QMessageBox.information(self, "Sin PDF", "Ninguno de los seleccionados es PDF. Use 'IMPRIMIR SELECCIONADOS'.")
            return
        from pypdf import PdfReader, PdfWriter
        salidas = carpeta_base() / "salida" / "Para imprimir"
        salidas.mkdir(parents=True, exist_ok=True)
        destino = str(salidas / ("IMPRIMIR_%s.pdf" % datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S")))
        self.lbl_estado.setText("Juntando %d PDF…" % len(pdfs))
        QGuiApplication.processEvents()
        malos, paginas = [], 0
        w = PdfWriter()
        for r in pdfs:
            try:
                lector = PdfReader(r.elegido.ruta, strict=False)
                if lector.is_encrypted:
                    try:
                        lector.decrypt("")
                    except Exception:
                        pass
                for p in lector.pages:
                    w.add_page(p)
                    paginas += 1
            except Exception as e:
                malos.append(r)
                log_error("juntar %s: %s" % (r.elegido.ruta, e))
        if paginas == 0:
            QMessageBox.critical(self, "No se pudo", "No se pudo leer ninguno de los PDF.")
            return
        with open(destino, "wb") as f:
            w.write(f)
        texto = "Se creó un solo PDF con %d documentos (%d páginas):\n\n%s" % (len(pdfs) - len(malos), paginas, destino)
        if otros:
            texto += "\n\nNo son PDF y quedaron fuera (imprímalos aparte):\n" + "\n".join(
                " - " + r.elegido.nombre for r in otros[:10])
        if malos:
            texto += "\n\nNo se pudieron leer:\n" + "\n".join(" - " + r.elegido.nombre for r in malos[:10])
        texto += "\n\nSí = mandarlo a imprimir ya\nNo = solo abrirlo (para revisar e imprimir con Ctrl+P)"
        resp = QMessageBox.question(self, "PDF listo", texto,
                                    QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel)
        self.lbl_estado.setText("PDF listo: " + destino)
        try:
            if resp == QMessageBox.Yes:
                try:
                    mandar_a_imprimir(destino)
                except OSError:
                    QMessageBox.information(self, "Imprimir", "No se pudo imprimir directo. Se abrirá el PDF: use Ctrl+P.")
                    abrir(destino)
            elif resp == QMessageBox.No:
                abrir(destino)
        except OSError as e:
            QMessageBox.critical(self, "Error", str(e))

    def guardarInforme(self):
        if not self.renglones:
            QMessageBox.information(self, "Sin datos", "Primero pulse BUSCAR.")
            return
        base = os.path.splitext(os.path.basename(self.e_indice.text()))[0]
        inicial = os.path.join(os.path.dirname(self.e_indice.text()) or os.path.expanduser("~"),
                               "UBICACION_%s.xlsx" % base)
        ruta, _ = QFileDialog.getSaveFileName(self, "Guardar informe", inicial, "Excel (*.xlsx);;CSV (*.csv)")
        if not ruta:
            return
        filas = [["N°", "Documento del índice", "Estado", "Nombre del archivo", "Por qué", "Carpeta", "Ruta completa"]]
        for r in self.renglones:
            a = r.elegido
            filas.append([str(r.numero or r.orden), r.texto, r.estado, a.nombre if a else "", r.motivo,
                          a.carpeta if a else "", a.ruta if a else ""])
        try:
            if ruta.lower().endswith(".csv"):
                with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
                    csv.writer(f, delimiter=";").writerows(filas)
            else:
                escribir_xlsx(ruta, filas, [8, 60, 16, 50, 60, 60, 90], "Ubicacion")
        except OSError as e:
            QMessageBox.critical(self, "No se pudo guardar", "%s\n\n¿Está abierto en Excel?" % e)
            return
        if QMessageBox.question(self, "Informe guardado", "Guardado en:\n%s\n\n¿Abrirlo?" % ruta) == QMessageBox.Yes:
            abrir(ruta)

    def copiarACarpeta(self):
        rs = [r for r in self.seleccionados() if r.elegido]
        if not rs:
            return
        destino = QFileDialog.getExistingDirectory(self, "Carpeta donde copiar los documentos")
        if not destino:
            return
        copiados = 0
        for r in rs:
            n = "%02d - %s" % (int(r.numero) if str(r.numero).isdigit() else r.orden, r.elegido.nombre)
            try:
                shutil.copy2(r.elegido.ruta, os.path.join(destino, n))
                copiados += 1
            except OSError as e:
                log_error("copiar %s: %s" % (r.elegido.ruta, e))
        QMessageBox.information(self, "Copiado", "Se copiaron %d de %d documentos (numerados como en el índice) a:\n%s"
                                % (copiados, len(rs), destino))


class DialogoElegir(QDialog):
    """Elegir el archivo de un renglon (o buscar libremente por nombre o numero)."""

    def __init__(self, pantalla: PantallaBuscador, renglon):
        super().__init__(pantalla)
        self.p = pantalla
        self.r = renglon
        self.items = []
        self.setWindowTitle("Elegir archivo" if renglon else "Buscar archivo por nombre")
        self.resize(1150, 640)
        v = QVBoxLayout(self)
        if renglon:
            t = QLabel("Documento: " + renglon.texto)
            t.setWordWrap(True)
            t.setStyleSheet("font-weight: bold;")
            v.addWidget(t)
        fila = QHBoxLayout()
        fila.addWidget(QLabel("Buscar por nombre o por lo que dice el PDF (número, palabras):"))
        self.e = QLineEdit()
        self.e.returnPressed.connect(self.buscar)
        fila.addWidget(self.e, 1)
        b = QPushButtonLocal("Buscar", self.buscar)
        fila.addWidget(b)
        if renglon:
            fila.addWidget(QPushButtonLocal("Elegir de la PC…", self.desdePc))
        v.addLayout(fila)

        div = QSplitter(Qt.Vertical)
        self.t = QTableWidget(0, 4)
        self.t.setHorizontalHeaderLabels(("Puntos", "Nombre del archivo", "Por qué (lo que coincide)", "Carpeta"))
        self.t.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t.setSelectionMode(QAbstractItemView.SingleSelection)
        self.t.verticalHeader().setVisible(False)
        for c, w in enumerate((60, 320, 380, 300)):
            self.t.setColumnWidth(c, w)
        self.t.horizontalHeader().setStretchLastSection(True)
        self.t.itemSelectionChanged.connect(self.verPrevia)
        self.t.cellDoubleClicked.connect(lambda *_: self.usar() if self.r else self.abrir())
        div.addWidget(self.t)
        abajo = QWidget()
        va = QVBoxLayout(abajo)
        va.setContentsMargins(0, 0, 0, 0)
        va.addWidget(QLabel("Vista previa: lo que dice el PDF al inicio (para comprobar sin abrirlo)"))
        self.previa = QPlainTextEdit()
        self.previa.setReadOnly(True)
        self.previa.setStyleSheet("font-family: Consolas; font-size: 9pt;")
        va.addWidget(self.previa)
        div.addWidget(abajo)
        div.setSizes([380, 220])
        v.addWidget(div, 1)

        fila = QHBoxLayout()
        fila.addWidget(QPushButtonLocal("Abrir para ver", self.abrir))
        fila.addWidget(QPushButtonLocal("Mostrar en la carpeta", self.carpeta))
        fila.addWidget(QPushButtonLocal("Imprimir", self.imprimir))
        fila.addWidget(QPushButtonLocal("Este no es: no proponerlo nunca", self.descartar))
        fila.addStretch()
        if renglon:
            fila.addWidget(QPushButtonLocal("Quitar archivo (no está)", self.quitar))
            u = boton("USAR ESTE ARCHIVO", principal=True)
            u.clicked.connect(self.usar)
            fila.addWidget(u)
        v.addLayout(fila)
        if renglon:
            self.mostrar(list(renglon.candidatos))
        self.e.setFocus()

    def mostrar(self, lista):
        self.items = []
        self.t.setRowCount(0)
        for p, a, m in lista:
            f = self.t.rowCount()
            self.t.insertRow(f)
            for c, x in enumerate((p, a.nombre, m, a.carpeta)):
                self.t.setItem(f, c, _celda(x))
            self.items.append(a)
        if lista:
            self.t.selectRow(0)
        self.verPrevia()

    def actual(self):
        filas = self.t.selectionModel().selectedRows()
        return self.items[filas[0].row()] if filas else None

    def verPrevia(self):
        a = self.actual()
        self.previa.clear()
        if not a:
            return
        if a.texto is None and a.ext == ".pdf":
            try:
                dato = motor.extraer_texto_pdf(a.ruta)
                a.paginas = dato.get("p", 0)
                a.poner_texto(dato.get("t", ""))
            except Exception:
                a.poner_texto("")
        if a.tiene_texto:
            cab = "(%d páginas)\n" % a.paginas if a.paginas else ""
            self.previa.setPlainText(cab + a.texto[:3000])
        elif a.ext == ".pdf":
            self.previa.setPlainText("Este PDF no tiene texto (es solo imagen escaneada sin OCR).\n"
                                     "Páselo por el Archivador (pantalla 1) para que se pueda revisar por dentro, "
                                     "o ábralo para verlo.")
        else:
            self.previa.setPlainText("(Solo se muestra vista previa de los PDF)")

    def buscar(self):
        if not self.p.biblio:
            return
        self.mostrar([("", a, m) for a, m in self.p.biblio.buscar_texto(self.e.text())])

    def abrir(self):
        a = self.actual()
        if a:
            abrir(a.ruta)

    def carpeta(self):
        a = self.actual()
        if a:
            mostrar_en_carpeta(a.ruta)

    def imprimir(self):
        a = self.actual()
        if a:
            try:
                mandar_a_imprimir(a.ruta)
            except OSError:
                QMessageBox.information(self, "Imprimir", "No se pudo imprimir directo. Se abrirá: use Ctrl+P.")
                abrir(a.ruta)

    def usar(self):
        a = self.actual()
        if a and self.r:
            self.r.elegido = a
            self.r.manual = True
            self.p.refrescarFila(self.r)
            self.accept()

    def descartar(self):
        a = self.actual()
        if not a:
            return
        self.p.descartar(a)
        if self.r:
            self.mostrar(list(self.r.candidatos))
        else:
            f = self.t.currentRow()
            self.t.removeRow(f)
            del self.items[f]

    def quitar(self):
        self.r.elegido = None
        self.r.manual = False
        self.p.refrescarFila(self.r)
        self.accept()

    def desdePc(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Elija el archivo")
        if ruta:
            self.r.elegido = motor.Archivo(os.path.normpath(ruta))
            self.r.manual = True
            self.p.refrescarFila(self.r)
            self.accept()


def QPushButtonLocal(texto, fn):
    b = boton(texto)
    b.clicked.connect(fn)
    return b
