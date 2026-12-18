"""Pantalla de Revision (Fase 6): ver, corregir, unir, dividir y mover paginas.

Izquierda: documentos del lote (los pendientes en naranja).
Centro: miniaturas de las paginas del documento y vista grande de la elegida.
Derecha: datos editables (tipo, numero, fecha), motivos y texto de origen,
y los botones de cada operacion. La logica vive en salida/revision.py.
Arriba: cuántos van revisados, «Continuar donde me quedé» (último lote y documento mirado,
guardados en datos/revision_reciente.json) y «Siguiente sin revisar». Mientras el lote se
sigue analizando, los documentos nuevos se suman solos a la lista (refrescarNuevos).
"""
from __future__ import annotations

from pathlib import Path

import pymupdf as fitz
from PySide6.QtCore import QSize, Qt, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QImage, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QComboBox, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout,
    QHeaderView, QInputDialog, QLabel, QLineEdit, QListView, QListWidget, QListWidgetItem,
    QMessageBox, QSizePolicy,
    QPushButton, QScrollArea, QSplitter, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from salida.revision import ErrorRevision, LoteRevision, guardarPosicion, posicionGuardada

FONDO_PENDIENTE = QColor("#FFE0B2")
FONDO_REVISADO = QColor("#D6E4F5")


def _imagenPagina(doc: "fitz.Document", indice: int, dpi: int) -> QPixmap:
    pix = doc[indice].get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
    img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
    return QPixmap.fromImage(img.copy())


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(34)
    if principal:
        b.setObjectName("principal")
    return b


def _sinEnsanchar(etiqueta: QLabel) -> None:
    """Un texto largo (ruta, nombre de PDF, notas) se parte en renglones o se corta, pero
    nunca agranda la ventana."""
    etiqueta.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
    etiqueta.setMinimumWidth(1)


class PantallaRevision(QWidget):
    def __init__(self, carpeta_salida_inicial=None):
        super().__init__()
        self.lote: LoteRevision | None = None
        self._pdfs: dict[str, fitz.Document] = {}
        self._doc_id: str | None = None
        self._carpeta_inicial = carpeta_salida_inicial
        self._refrescando = False

        v = QVBoxLayout(self)
        titulo = QLabel("Revisión y corrección")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        retomar = QHBoxLayout()
        self.lbl_avance = QLabel("")
        self.lbl_avance.setWordWrap(True)
        self.lbl_avance.setObjectName("resumen")
        _sinEnsanchar(self.lbl_avance)
        retomar.addWidget(self.lbl_avance, 1)
        self.b_continuar = _boton("▶ Continuar donde me quedé", principal=True)
        self.b_continuar.setToolTip("Abre el último lote que revisó y lo lleva al documento donde se quedó.")
        self.b_continuar.clicked.connect(self.continuarDondeMeQuede)
        self.b_sig = _boton("Siguiente sin revisar ▶")
        self.b_sig.setToolTip("Salta al próximo documento que todavía no marcó como revisado.")
        self.b_sig.clicked.connect(self._irSiguiente)
        self.c_avanzar = QCheckBox("Al guardar, pasar al siguiente")
        self.c_avanzar.setChecked(True)
        retomar.addWidget(self.c_avanzar)
        retomar.addWidget(self.b_sig)
        retomar.addWidget(self.b_continuar)
        v.addLayout(retomar)
        arriba = QHBoxLayout()
        self.lbl_lote = QLabel("Ningún lote abierto.")
        _sinEnsanchar(self.lbl_lote)
        arriba.addWidget(self.lbl_lote, 1)
        self.solo_pendientes = QCheckBox("Ver solo pendientes")
        self.solo_pendientes.toggled.connect(self._llenarTabla)
        arriba.addWidget(self.solo_pendientes)
        b_indice = _boton("Actualizar índice")
        b_indice.clicked.connect(self._actualizarIndice)
        b_abrir = _boton("Abrir otro lote…")
        b_abrir.clicked.connect(self._elegirLote)
        arriba.addWidget(b_indice)
        arriba.addWidget(b_abrir)
        v.addLayout(arriba)

        divisor = QSplitter(Qt.Horizontal)
        # --- documentos
        self.tabla = QTableWidget(0, 6)
        self.tabla.setHorizontalHeaderLabels(["Tipo", "Número", "Fecha", "Páginas", "Estado", "Archivo"])
        self.tabla.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setStretchLastSection(True)
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.itemSelectionChanged.connect(self._alElegirDocumento)
        divisor.addWidget(self.tabla)
        # --- paginas
        centro = QWidget()
        vc = QVBoxLayout(centro)
        vc.setContentsMargins(0, 0, 0, 0)
        self.miniaturas = QListWidget()
        self.miniaturas.setViewMode(QListView.IconMode)
        self.miniaturas.setFlow(QListView.LeftToRight)
        self.miniaturas.setWrapping(False)
        self.miniaturas.setIconSize(QSize(90, 120))
        self.miniaturas.setFixedHeight(165)
        self.miniaturas.currentRowChanged.connect(self._alElegirPagina)
        vc.addWidget(self.miniaturas)
        self.vista = QLabel("Elija un documento de la lista.")
        self.vista.setAlignment(Qt.AlignCenter)
        self.desplazable = QScrollArea()
        self.desplazable.setWidget(self.vista)
        self.desplazable.setWidgetResizable(True)
        vc.addWidget(self.desplazable, 1)
        divisor.addWidget(centro)
        # --- datos y acciones
        derecha = QWidget()
        vd = QVBoxLayout(derecha)
        vd.setContentsMargins(0, 0, 0, 0)
        g_datos = QGroupBox("Datos del documento")
        f = QFormLayout(g_datos)
        self.e_tipo = QComboBox()
        self.e_tipo.setEditable(True)
        self._llenarTipos()
        self.e_numero = QLineEdit()
        self.e_numero.setPlaceholderText("vacío = SIN_NUMERO")
        self.e_fecha = QLineEdit()
        self.e_fecha.setPlaceholderText("AAAA-MM-DD   (vacío = SIN_FECHA)")
        f.addRow("Tipo:", self.e_tipo)
        f.addRow("Número:", self.e_numero)
        f.addRow("Fecha:", self.e_fecha)
        self.b_guardar = _boton("Guardar y marcar como revisado", principal=True)
        self.b_guardar.clicked.connect(self._guardar)
        f.addRow(self.b_guardar)
        vd.addWidget(g_datos)
        self.lbl_info = QLabel("")
        self.lbl_info.setWordWrap(True)
        self.lbl_info.setTextInteractionFlags(Qt.TextSelectableByMouse)
        _sinEnsanchar(self.lbl_info)
        vd.addWidget(self.lbl_info)
        g_acc = QGroupBox("Separación de documentos")
        va = QVBoxLayout(g_acc)
        self.b_unir = _boton("Unir con otro documento…")
        self.b_unir.setToolTip("Elija cualquier documento de la lista (aunque esté lejos o venga de "
                               "otro PDF): sus páginas pasan al final de este.")
        self.b_separar = _boton("Separar lo unido de otro PDF")
        self.b_separar.clicked.connect(lambda: self._operar("separar"))
        self.b_dividir = _boton("Dividir: la página elegida empieza otro documento")
        self.b_anterior = _boton("Pasar la página elegida al documento anterior")
        self.b_siguiente = _boton("Pasar la página elegida al documento siguiente")
        self.b_pdf = _boton("Abrir el PDF")
        self.b_unir.clicked.connect(lambda: self._operar("unir"))
        self.b_dividir.clicked.connect(lambda: self._operar("dividir"))
        self.b_anterior.clicked.connect(lambda: self._operar("anterior"))
        self.b_siguiente.clicked.connect(lambda: self._operar("siguiente"))
        self.b_pdf.clicked.connect(self._abrirPdf)
        for b in (self.b_unir, self.b_separar, self.b_dividir, self.b_anterior, self.b_siguiente,
                  self.b_pdf):
            va.addWidget(b)
        vd.addWidget(g_acc)
        g_orden = QGroupBox("Orden y páginas repetidas")
        vo = QVBoxLayout(g_orden)
        fila_orden = QHBoxLayout()
        self.b_antes = _boton("◀ Mover la página antes")
        self.b_despues = _boton("Mover la página después ▶")
        fila_orden.addWidget(self.b_antes)
        fila_orden.addWidget(self.b_despues)
        vo.addLayout(fila_orden)
        self.b_quitar = _boton("Quitar la página elegida (repetida)")
        self.b_restaurar = _boton("Restaurar una página quitada…")
        self.b_quitar_doc = _boton("Quitar el documento entero (repetido)")
        self.b_antes.clicked.connect(lambda: self._operar("antes"))
        self.b_despues.clicked.connect(lambda: self._operar("despues"))
        self.b_quitar.clicked.connect(lambda: self._operar("quitar"))
        self.b_restaurar.clicked.connect(lambda: self._operar("restaurar"))
        self.b_quitar_doc.clicked.connect(lambda: self._operar("quitar_doc"))
        for b in (self.b_quitar, self.b_restaurar, self.b_quitar_doc):
            vo.addWidget(b)
        vd.addWidget(g_orden)
        vd.addStretch()
        # la columna de la derecha cambia de texto con cada documento (notas de páginas
        # quitadas, motivos, nombres largos): en un marco con barra, para que la ventana
        # NO cambie de tamaño al quitar páginas o documentos repetidos (David 2026-12-18)
        marco_der = QScrollArea()
        marco_der.setWidget(derecha)
        marco_der.setWidgetResizable(True)
        marco_der.setFrameShape(QScrollArea.NoFrame)
        marco_der.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        marco_der.setMinimumWidth(300)
        divisor.addWidget(marco_der)
        divisor.setSizes([380, 520, 360])
        v.addWidget(divisor, 1)
        self._habilitar(False)
        self._mostrarAvance()

    # ------------------------------------------------------------ carga
    def cargarLote(self, carpeta: Path, doc_id: str | None = None) -> None:
        """Abre un lote. doc_id: documento a mostrar (por ejemplo donde se quedó)."""
        self._cerrarPdfs()
        self.lote = LoteRevision(carpeta)
        self.lbl_lote.setText(f"Lote: {carpeta}")
        self.lbl_lote.setToolTip(str(carpeta))
        self._doc_id = doc_id if doc_id and any(d["id"] == doc_id for d in self.lote.documentos) else None
        self._llenarTabla()
        self._mostrarAvance()

    def carpetaLote(self) -> Path | None:
        return self.lote.carpeta if self.lote else None

    def continuarDondeMeQuede(self) -> bool:
        """Último lote revisado + el documento donde se quedó (o el siguiente sin revisar,
        si ese ya lo terminó). Devuelve False si no hay nada que retomar."""
        carpeta, doc_id = posicionGuardada()
        if carpeta is None:
            QMessageBox.information(self, "Nada que retomar",
                                    "Todavía no hay un lote revisado. Procese un PDF en «Separar y "
                                    "nombrar PDF» o use «Abrir otro lote…».")
            return False
        if self.lote is None or self.lote.carpeta != carpeta:
            self.cargarLote(carpeta, doc_id)
        if doc_id and any(d["id"] == doc_id for d in self.lote.documentos):
            if self.lote.doc(doc_id)["estado"] == "revisado":
                doc_id = self.lote.siguienteSinRevisar(doc_id) or doc_id
        else:
            doc_id = self.lote.siguienteSinRevisar(None)
        self._elegir(doc_id)
        c = self.lote.conteo()
        self.window().statusBar().showMessage(
            f"Siguió donde se quedó: {c['revisados']} de {c['total']} documentos ya revisados.")
        return True

    def refrescarNuevos(self) -> int:
        """Suma los documentos que el análisis terminó mientras usted revisa, sin perder lo que
        está escribiendo en el documento abierto."""
        if not self.lote:
            return 0
        antes = self.lote.enCurso
        n = self.lote.recargar()
        if n or antes != self.lote.enCurso:
            self._refrescando = True
            try:
                self._llenarTabla()
            finally:
                self._refrescando = False
        self._mostrarAvance()
        return n

    def _mostrarAvance(self):
        self.b_sig.setEnabled(bool(self.lote))
        self.b_continuar.setEnabled(posicionGuardada()[0] is not None)
        if not self.lote:
            self.lbl_avance.setText("")
            return
        c = self.lote.conteo()
        faltan = c["total"] - c["revisados"]
        texto = (f"Revisados {c['revisados']} de {c['total']} — faltan {faltan}"
                 + (f" ({c['pendientes']} con dudas, en naranja)" if c["pendientes"] else ""))
        if self.lote.enCurso:
            listos = c.get("pdf_listos") or 0
            total = c.get("pdf_total") or "?"
            texto += (f"<br><span style='color:#1565C0'>⏳ Todavía se está analizando ({listos} de "
                      f"{total} PDF listos): puede ir revisando; lo nuevo aparece solo al final de la "
                      "lista.</span>")
        self.lbl_avance.setText(texto)

    def _elegir(self, doc_id: str | None):
        if not doc_id:
            return
        if self.solo_pendientes.isChecked() and self.lote.doc(doc_id)["estado"] != "pendiente":
            self.solo_pendientes.setChecked(False)   # si no, no se vería en la lista
        for r in range(self.tabla.rowCount()):
            if self.tabla.item(r, 0).data(Qt.UserRole) == doc_id:
                self.tabla.selectRow(r)
                self.tabla.scrollToItem(self.tabla.item(r, 0))
                return

    def _irSiguiente(self):
        if not self.lote:
            return
        sig = self.lote.siguienteSinRevisar(self._doc_id, self.solo_pendientes.isChecked())
        if sig is None:
            QMessageBox.information(self, "Todo revisado",
                                    "No queda ningún documento sin revisar en este lote."
                                    + (" Siguen llegando documentos del análisis." if self.lote.enCurso else ""))
            return
        self._elegir(sig)

    def _elegirLote(self):
        ruta = QFileDialog.getExistingDirectory(self, "Elegir la carpeta de un lote",
                                                str(self._carpeta_inicial or ""))
        if not ruta:
            return
        if not (Path(ruta) / "lote.json").exists():
            QMessageBox.warning(self, "No es un lote", "Esa carpeta no tiene lote.json.")
            return
        self.cargarLote(Path(ruta))

    def _llenarTabla(self):
        self.tabla.blockSignals(True)
        self.tabla.setRowCount(0)
        fila_elegida = None
        if self.lote:
            for d in self.lote.documentos:
                if self.solo_pendientes.isChecked() and d["estado"] != "pendiente":
                    continue
                r = self.tabla.rowCount()
                self.tabla.insertRow(r)
                valores = [d["tipo"], d["numero"], d["fecha"], f"{d['paginas']}", d["estado"], d["archivo"]]
                for c, val in enumerate(valores):
                    item = QTableWidgetItem(str(val))
                    item.setData(Qt.UserRole, d["id"])
                    if d["estado"] == "pendiente":
                        item.setBackground(FONDO_PENDIENTE)
                    elif d["estado"] == "revisado":
                        item.setBackground(FONDO_REVISADO)
                    item.setForeground(QColor("#1A1A1A"))
                    self.tabla.setItem(r, c, item)
                if d["id"] == self._doc_id:
                    fila_elegida = r
        self.tabla.blockSignals(False)
        if fila_elegida is not None:
            self.tabla.selectRow(fila_elegida)
        elif self.tabla.rowCount():
            self.tabla.selectRow(0)
        else:
            self._mostrarDocumento(None)

    def _alElegirDocumento(self):
        filas = self.tabla.selectionModel().selectedRows() if self.tabla.selectionModel() else []
        doc_id = self.tabla.item(filas[0].row(), 0).data(Qt.UserRole) if filas else None
        if self._refrescando and doc_id == self._doc_id:
            return   # solo llegaron documentos nuevos: no borrar lo que está escribiendo
        self._mostrarDocumento(doc_id)
        if doc_id and self.lote:
            guardarPosicion(self.lote.carpeta, doc_id)

    def _pdf(self, d: dict) -> "fitz.Document":
        clave = d["pdf_buscable"]
        if clave not in self._pdfs:
            self._pdfs[clave] = fitz.open(str(self.lote.rutaBuscable(d)))
        return self._pdfs[clave]

    def _mostrarDocumento(self, doc_id: str | None):
        self._doc_id = doc_id
        self.miniaturas.clear()
        if not doc_id or not self.lote:
            self.vista.setText("Elija un documento de la lista.")
            self.vista.setPixmap(QPixmap())
            self._habilitar(False)
            return
        d = self.lote.doc(doc_id)
        pdf = self._pdf(d)
        for p in d["paginas_lista"]:
            item = QListWidgetItem(_imagenPagina(pdf, p, 22), f"pág. {p + 1}")
            item.setData(Qt.UserRole, p)
            self.miniaturas.addItem(item)
        for k, a in enumerate(d.get("anexos", [])):   # unido de otro PDF: va al final
            for p in a["paginas_lista"]:
                item = QListWidgetItem(_imagenPagina(self._pdf(a), p, 22), f"unida · pág. {p + 1}")
                item.setData(Qt.UserRole, None)
                item.setData(Qt.UserRole + 1, (k, p))
                item.setToolTip(f"Viene de {a['pdf_origen']}, página {p + 1}")
                self.miniaturas.addItem(item)
        self.miniaturas.setCurrentRow(0)
        self.e_tipo.setCurrentText(d["tipo"])
        self.e_numero.setText("" if d["numero"] == "SIN_NUMERO" else d["numero"])
        self.e_fecha.setText("" if d["fecha"] == "SIN_FECHA" else d["fecha"])
        partes = [f"<b>Estado:</b> {d['estado']} &nbsp; <b>Confianza:</b> {d['confianza']}",
                  f"<b>Origen:</b> {d['pdf_origen']}, páginas {d['paginas']}"]
        for a in d.get("anexos", []):
            partes.append(f"<b>Unido con:</b> {a['pdf_origen']}, páginas "
                          f"{', '.join(str(p + 1) for p in a['paginas_lista'])}")
        if d["motivos"]:
            partes.append("<b>Por qué revisar:</b><br>• " + "<br>• ".join(d["motivos"]))
        if d.get("notas"):
            partes.append("<b>Orden y repetidas (hecho automáticamente):</b><br>• "
                          + "<br>• ".join(d["notas"]))
        n_quitadas = len(self.lote.quitadasDe(d))
        if n_quitadas:
            partes.append(f"<b>Páginas quitadas de este PDF:</b> {n_quitadas} "
                          "(se pueden restaurar)")
        if d.get("fragmento_numero"):
            partes.append(f"<b>Texto del número:</b> «{d['fragmento_numero']}»")
        if d.get("fragmento_fecha"):
            partes.append(f"<b>Texto de la fecha:</b> «{d['fragmento_fecha']}»")
        self.lbl_info.setText("<br>".join(partes))
        self._habilitar(True)

    def _alElegirPagina(self, fila: int):
        if fila < 0 or not self._doc_id:
            return
        d = self.lote.doc(self._doc_id)
        item = self.miniaturas.item(fila)
        pagina = item.data(Qt.UserRole)
        if pagina is None:   # hoja unida de otro PDF
            k, p = item.data(Qt.UserRole + 1)
            imagen = _imagenPagina(self._pdf(d["anexos"][k]), p, 110)
        else:
            imagen = _imagenPagina(self._pdf(d), pagina, 110)
        ancho = self.desplazable.viewport().width() - 12
        if ancho > 150:  # la pagina entra a lo ancho; se desplaza hacia abajo
            imagen = imagen.scaledToWidth(ancho, Qt.SmoothTransformation)
        self.vista.setPixmap(imagen)

    def _paginaElegida(self) -> int | None:
        item = self.miniaturas.currentItem()
        return item.data(Qt.UserRole) if item else None

    def _habilitar(self, si: bool):
        for w in (self.b_guardar, self.b_unir, self.b_separar, self.b_dividir, self.b_anterior, self.b_siguiente,
                  self.b_pdf, self.e_tipo, self.e_numero, self.e_fecha, self.b_antes,
                  self.b_despues, self.b_quitar, self.b_restaurar, self.b_quitar_doc):
            w.setEnabled(si)

    # ------------------------------------------------------------ acciones
    def _ejecutar(self, funcion, *args, mensaje: str):
        try:
            resultado = funcion(*args)
        except ErrorRevision as e:
            QMessageBox.warning(self, "No se pudo", str(e))
            self._llenarTabla()
            self._mostrarAvance()
            return None
        self._llenarTabla()
        self._mostrarAvance()
        self.window().statusBar().showMessage(mensaje)
        return resultado

    def _guardar(self):
        if not self._doc_id:
            return
        hecho = self._ejecutar(self.lote.corregir, self._doc_id, self.e_tipo.currentText(),
                               self.e_numero.text(), self.e_fecha.text(),
                               mensaje="Datos guardados: el PDF se renombró y el índice se actualizó.")
        if hecho and self.c_avanzar.isChecked():
            sig = self.lote.siguienteSinRevisar(self._doc_id, self.solo_pendientes.isChecked())
            if sig:
                self._elegir(sig)
        if hecho and self.lote.tipo_aprendido:
            self._llenarTipos()
            self.window().statusBar().showMessage(
                f"Datos guardados. Aprendí el tipo «{self.lote.tipo_aprendido}»: en los próximos "
                "lotes se reconocerá solo.")

    def _llenarTipos(self):
        """Lista de tipos: aprendidos + catalogo de config/reglas/extraccion.json."""
        from extraccion.metadatos import ExtractorMetadatos
        actual = self.e_tipo.currentText()
        self.e_tipo.blockSignals(True)
        self.e_tipo.clear()
        self.e_tipo.addItems(sorted(ExtractorMetadatos().tipos) + ["Otro"])
        self.e_tipo.setCurrentText(actual)
        self.e_tipo.blockSignals(False)

    def _operar(self, accion: str):
        if not self._doc_id:
            return
        pagina = self._paginaElegida()
        if pagina is None and self.miniaturas.currentItem() is not None and accion in (
                "dividir", "anterior", "siguiente", "antes", "despues", "quitar"):
            QMessageBox.information(
                self, "Página unida", "Esa página viene de otro PDF que uniste a este documento. "
                "Para cambiarla, use «Separar lo unido de otro PDF».")
            return
        if accion == "unir":
            otro = self._elegirParaUnir()
            if otro:
                self._ejecutar(self.lote.unirCon, self._doc_id, otro,
                               mensaje="Documentos unidos. Revise y guarde los datos.")
        elif accion == "separar":
            res = self._ejecutar(self.lote.separarAnexos, self._doc_id,
                                 mensaje="Separado: lo unido vuelve a ser otro documento (pendiente).")
            if res:
                self._mostrarDocumento(self._doc_id)
        elif accion == "dividir":
            res = self._ejecutar(self.lote.dividir, self._doc_id, pagina,
                                 mensaje="Documento dividido. El nuevo documento queda pendiente.")
            if res:
                self._doc_id = res[1]["id"]
                self._llenarTabla()
        elif accion in ("anterior", "siguiente"):
            self._ejecutar(self.lote.moverPagina, self._doc_id, pagina, accion,
                           mensaje=f"Página {pagina + 1} pasada al documento {accion}.")
        elif accion in ("antes", "despues"):
            fila = self.miniaturas.currentRow()
            if self._ejecutar(self.lote.moverDentro, self._doc_id, pagina,
                              -1 if accion == "antes" else 1,
                              mensaje=f"Página {pagina + 1} movida {accion}."):
                # la miniatura sigue elegida en su nuevo lugar (para moverla varias veces)
                nueva = fila + (-1 if accion == "antes" else 1)
                if 0 <= nueva < self.miniaturas.count():
                    self.miniaturas.setCurrentRow(nueva)
        elif accion == "quitar":
            if QMessageBox.question(
                    self, "Quitar página",
                    f"¿Quitar la página {pagina + 1} de este documento?\n\nNo se borra: queda en la "
                    "hoja «Páginas quitadas» del índice y se puede restaurar.") != QMessageBox.Yes:
                return
            self._ejecutar(self.lote.quitarPagina, self._doc_id, pagina,
                           mensaje=f"Página {pagina + 1} quitada (se puede restaurar).")
        elif accion == "restaurar":
            d = self.lote.doc(self._doc_id)
            opciones = {f"Página {q['pagina'] + 1} ({q.get('motivo', '')})": q["pagina"]
                        for q in self.lote.quitadasDe(d)}
            if not opciones:
                QMessageBox.information(self, "Restaurar", "No hay páginas quitadas de este PDF.")
                return
            elegida, ok = QInputDialog.getItem(self, "Restaurar una página quitada",
                                               "Página que vuelve a este documento:",
                                               list(opciones), 0, False)
            if ok and elegida:
                self._ejecutar(self.lote.restaurarPagina, self._doc_id, opciones[elegida],
                               mensaje="Página restaurada. Revise el orden y guarde los datos.")
        elif accion == "quitar_doc":
            d = self.lote.doc(self._doc_id)
            if QMessageBox.question(
                    self, "Quitar documento",
                    f"¿Quitar el documento «{d['archivo']}» del lote?\n\nSe borra su PDF de salida, "
                    "pero sus páginas quedan en «Páginas quitadas» y se pueden restaurar en otro "
                    "documento del mismo PDF.") != QMessageBox.Yes:
                return
            self._doc_id = None
            self._ejecutar(self.lote.quitarDocumento, d["id"], mensaje="Documento quitado.")

    def _elegirParaUnir(self) -> str | None:
        """Lista de todos los documentos del lote para elegir cuál se une a este; viene
        marcado el siguiente (lo de siempre), pero se puede elegir cualquiera."""
        docs = self.lote.documentos
        i = self.lote.indice(self._doc_id)
        opciones, ids = [], []
        for n, x in enumerate(docs, start=1):
            if x["id"] == self._doc_id:
                continue
            otro = "" if x["pdf_buscable"] == docs[i]["pdf_buscable"] else "  [otro PDF]"
            opciones.append(f"{n}. {x['tipo']} {x['numero']} — {x['fecha']} — {x['archivo']}{otro}")
            ids.append(x["id"])
        if not ids:
            QMessageBox.information(self, "Unir", "No hay otro documento en el lote.")
            return None
        pre = min(i, len(ids) - 1)   # el siguiente de la lista
        elegida, ok = QInputDialog.getItem(
            self, "Unir con otro documento",
            "Documento que se une al final de este (sus páginas pasan a este):",
            opciones, pre, False)
        return ids[opciones.index(elegida)] if ok and elegida else None

    def _abrirPdf(self):
        if self._doc_id:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.lote.rutaDocumento(self.lote.doc(self._doc_id)))))

    def _actualizarIndice(self):
        if self.lote:
            self._ejecutar(self.lote.guardar, mensaje="Índice actualizado.")

    def _cerrarPdfs(self):
        for d in self._pdfs.values():
            d.close()
        self._pdfs.clear()
