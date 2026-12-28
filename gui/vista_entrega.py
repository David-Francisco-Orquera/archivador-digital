"""Revisar la carpeta de entrega con vista previa (pedido de David, 2026-12-07).

Ventana grande: a la izquierda la lista del índice (N.º, documento, estado); a la derecha lo que
dice el índice, la observación del programa y las hojas del archivo entregado, para ver de un
vistazo si es el documento correcto. Botones: Abrir, Mostrar en carpeta (para mandar el archivo a
Claude) y Copiar observación (texto listo para pegar en el chat con su comentario).

Desde 2026-12-15 el programa APRENDE de la revisión (salida/memoria_entrega.py): «Es este»,
«No es este», «Usar otro archivo…» y, en lo que falta, los archivos más parecidos con «Ver» y
«Usar este». Lo decidido se aplica con «Aplicar mis decisiones» (rehace la entrega y vuelve aquí).

Más intuitiva (David 2026-12-15): abre en lo pendiente, avanza sola al decidir, atajos Alt+S / Alt+N
/ Alt+U y el botón «Aplicar mis decisiones» sin salir de la revisión.

Qué es cada fila (David 2026-12-28): «Es una cita» o la clase de documento, para no tener que
reprogramar las reglas. Lo elegido manda en el índice, en los estados y en la carpeta de entrega."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QGuiApplication, QImage, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QDialog, QFileDialog, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
    QPushButton, QScrollArea, QSizePolicy, QSplitter, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from gui.herramientas_comun import abrir, mostrar_en_carpeta

MAX_HOJAS_VISTA = 25          # hojas que se dibujan (el resto: botón Abrir)
_IMAGENES = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif")

PENDIENTES = ("revisar", "No es", "No encontrado", "No hallado", "Solo citado")
AUTOMATICO = "Automático (lo decide el programa)"
CON_AVISO = "aviso"       # no es un estado: filas del índice cuyo monto o tipo parece mal
FILTROS = (
    ("Pendientes: para revisar y no encontrados", PENDIENTES),
    ("Todos", None),
    ("Para revisar (amarillo)", ("revisar",)),
    ("No es el documento / no encontrados", ("No es", "No encontrado", "No hallado", "Solo citado", "Sin texto")),
    ("Físicos", ("Físico",)),
    ("Entregados sin observación", ("Copiado", "Extraído")),
    ("Con aviso: la fila del índice parece mal", CON_AVISO),
)


def hojasComoImagen(ruta: Path, ancho: int, maximo: int = MAX_HOJAS_VISTA) -> tuple[list[QImage], int]:
    """Dibuja las primeras hojas de un PDF (o la imagen) al ancho pedido. (imágenes, total de hojas)."""
    ruta = Path(ruta)
    if ruta.suffix.lower() in _IMAGENES:
        img = QImage(str(ruta))
        if img.isNull():
            return [], 0
        return [img.scaledToWidth(max(200, ancho), Qt.SmoothTransformation)], 1
    if ruta.suffix.lower() != ".pdf":
        return [], 0
    import fitz
    imagenes = []
    with fitz.open(str(ruta)) as doc:
        total = doc.page_count
        for i in range(min(total, maximo)):
            pag = doc[i]
            escala = max(0.3, min(3.0, ancho / max(1.0, pag.rect.width)))
            pm = pag.get_pixmap(matrix=fitz.Matrix(escala, escala), alpha=False)
            img = QImage(pm.samples, pm.width, pm.height, pm.stride, QImage.Format_RGB888).copy()
            imagenes.append(img)
    return imagenes, total


def textoParaClaude(x, comentario: str = "") -> str:
    """Lo que David copia y pega en el chat junto con el archivo."""
    partes = [f"Fila {x.entrada.numero} del índice: «{x.entrada.documento}»",
              f"Estado: {x.estadoTexto}"]
    if x.motivo:
        partes.append(x.motivo)
    if x.aviso:
        partes.append(f"Aviso sobre el índice: {x.aviso}")
    if x.destino:
        partes.append(f"Archivo entregado: {x.destino.name}")
    if x.origen:
        partes.append(f"Sacado de: {x.origen}")
    if x.observacion:
        partes.append(f"Observación del programa: {x.observacion}")
    if comentario.strip():
        partes.append(f"Mi observación: {comentario.strip()}")
    return "\n".join(partes)


class _ListaSinRueda(QComboBox):
    """La rueda del ratón no cambia lo elegido: solo un clic o el teclado."""

    def wheelEvent(self, e):
        e.ignore()


class VistaEntrega(QDialog):
    def __init__(self, resultados: list, colores: dict, carpeta: Path | None = None, parent=None,
                 convenio: str = "", memoria=None, decididos: dict | None = None):
        super().__init__(parent)
        self.convenio = convenio or ""
        self.memoria = memoria
        # id(resultado) -> lo decidido y aún no aplicado; quien abre la ventana lo conserva, así al
        # cerrarla y volverla a abrir se sigue viendo que falta «Aplicar mis decisiones»
        self._decididos: dict[int, str] = decididos if decididos is not None else {}
        self.setWindowTitle("Revisar entrega con vista previa")
        self.setWindowFlag(Qt.WindowMaximizeButtonHint, True)
        self.resize(1400, 900)
        self.todos = list(resultados)
        self.visibles: list = []
        self.colores = colores
        self.carpeta = carpeta
        if memoria is not None:
            memoria.usarIndice(self.convenio, list(dict.fromkeys(x.entrada.documento for x in self.todos)))
        self._comentarios: dict[int, str] = {}
        self.aplicar = False            # True: cerrar y rehacer la entrega con lo decidido
        self.documento_actual = None    # el resultado que se veía al cerrar

        v = QVBoxLayout(self)
        arriba = QHBoxLayout()
        arriba.addWidget(QLabel("Mostrar:"))
        self.filtro = QComboBox()
        for texto, _ in FILTROS:
            self.filtro.addItem(texto)
        # abre en lo pendiente; si no hay nada pendiente, en todos
        if not any(any(k in x.estado for k in PENDIENTES) for x in self.todos):
            self.filtro.setCurrentIndex(1)
        self.filtro.currentIndexChanged.connect(self._llenar)
        arriba.addWidget(self.filtro)
        self.lbl_cuenta = QLabel("")
        arriba.addWidget(self.lbl_cuenta)
        ayuda = QLabel("↑ ↓ cambia de documento · Alt+S es este · Alt+N no es este · "
                       "Alt+C es una cita · Alt+U usar el parecido")
        ayuda.setStyleSheet("color:#666")
        ayuda.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        # en una pantalla chica se corta este texto, no la ventana (antes pedía 1565 px de ancho)
        ayuda.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        ayuda.setToolTip(ayuda.text())
        arriba.addWidget(ayuda, 3)
        # «Agregar documento» (David 2026-12-24): una fila que el programa no detectó, con su archivo;
        # se guarda en la memoria y sigue en la entrega al «Actualizar carpeta de entrega»
        self.b_agregar = QPushButton("Agregar documento…")
        self.b_agregar.setToolTip("Añade a mano un documento que el programa no detectó, con su archivo. "
                                  "Se conserva al actualizar la carpeta de entrega.")
        self.b_agregar.setEnabled(memoria is not None)
        self.b_agregar.clicked.connect(self._agregarDocumento)
        arriba.addWidget(self.b_agregar)
        self.b_aplicar = QPushButton("Aplicar mis decisiones")
        self.b_aplicar.setObjectName("principal")
        self.b_aplicar.setMinimumHeight(34)
        self.b_aplicar.setToolTip("Rehace la carpeta de entrega con lo que decidió y vuelve a esta "
                                  "revisión, en el mismo documento.")
        self.b_aplicar.setEnabled(bool(self._decididos))
        self.b_aplicar.clicked.connect(self._aplicar)
        arriba.addWidget(self.b_aplicar)
        v.addLayout(arriba)

        div = QSplitter(Qt.Horizontal)
        self.lista = QTableWidget(0, 3)
        self.lista.setHorizontalHeaderLabels(["N.º", "Documento del índice", "Estado"])
        h = self.lista.horizontalHeader()
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        self.lista.setColumnWidth(0, 45)
        self.lista.setColumnWidth(2, 150)
        self.lista.verticalHeader().setVisible(False)
        self.lista.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.lista.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.lista.setSelectionMode(QAbstractItemView.SingleSelection)
        self.lista.setWordWrap(True)
        self.lista.currentCellChanged.connect(lambda f, *_: self._mostrar(f))
        self.lista.cellDoubleClicked.connect(lambda *_: self._abrirActual())
        div.addWidget(self.lista)

        der = QWidget()
        dv = QVBoxLayout(der)
        dv.setContentsMargins(6, 0, 0, 0)
        self.lbl_doc = QLabel("")
        self.lbl_doc.setWordWrap(True)
        self.lbl_doc.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.lbl_doc.setStyleSheet("font-size:15px")
        dv.addWidget(self.lbl_doc)
        self.lbl_obs = QLabel("")
        self.lbl_obs.setWordWrap(True)
        self.lbl_obs.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.lbl_obs.setStyleSheet("background:#FFF8E1;padding:6px;border-radius:4px")
        dv.addWidget(self.lbl_obs)

        botones = QHBoxLayout()
        self.b_abrir = QPushButton("Abrir")
        self.b_carpeta = QPushButton("Mostrar en carpeta")
        self.b_carpeta.setToolTip("Abre la carpeta con el archivo ya marcado, para mandárselo a Claude.")
        self.b_origen = QPushButton("Ver de dónde se sacó")
        self.b_origen.setToolTip("Muestra en su carpeta el archivo original del que salió este documento.")
        self.b_copiar = QPushButton("Copiar observación")
        self.b_copiar.setToolTip("Copia la fila, el archivo y su comentario: péguelo en el chat de Claude.")
        self.b_abrir.clicked.connect(self._abrirActual)
        self.b_carpeta.clicked.connect(self._mostrarEnCarpeta)
        self.b_origen.clicked.connect(self._mostrarOrigen)
        self.b_copiar.clicked.connect(self._copiar)
        for b in (self.b_abrir, self.b_carpeta, self.b_origen, self.b_copiar):
            botones.addWidget(b)
        botones.addStretch()
        self.b_ant = QPushButton("◀ Anterior")
        self.b_sig = QPushButton("Siguiente ▶")
        self.b_ant.clicked.connect(lambda: self._mover(-1))
        self.b_sig.clicked.connect(lambda: self._mover(1))
        botones.addWidget(self.b_ant)
        botones.addWidget(self.b_sig)
        dv.addLayout(botones)

        fila_com = QHBoxLayout()
        fila_com.addWidget(QLabel("Su observación:"))
        self.e_comentario = QLineEdit()
        self.e_comentario.setPlaceholderText("Ej.: dice Contrato pero es un memorando que lo cita")
        self.e_comentario.textEdited.connect(self._guardarComentario)
        fila_com.addWidget(self.e_comentario, 1)
        dv.addLayout(fila_com)

        # qué es la fila: una cita o una clase de documento (David 2026-12-28)
        fila_que = QHBoxLayout()
        fila_que.addWidget(QLabel("Qué es:"))
        self.b_cita = QPushButton("Es una &cita")
        self.b_cita.setToolTip("Solo lo nombra otro documento: no hay que conseguirlo ni se entrega aparte. "
                               "Púlselo otra vez para quitarlo.")
        self.b_cita.clicked.connect(self._esCita)
        fila_que.addWidget(self.b_cita)
        fila_que.addWidget(QLabel("o es un documento de clase:"))
        self.c_clase = _ListaSinRueda()
        self.c_clase.setToolTip("Lo que usted elija manda sobre las reglas del programa: así se busca, así "
                                "se llama en la entrega y, si no está, sale como faltante y no como cita.")
        self.c_clase.setMinimumWidth(280)
        self.c_clase.setMaxVisibleItems(20)
        from salida.memoria_entrega import clasesDeDocumento
        self.c_clase.addItem(AUTOMATICO, "")
        self.c_clase.insertSeparator(1)
        for c in clasesDeDocumento():
            self.c_clase.addItem(c, c)
        self.c_clase.activated.connect(lambda _i: self._elegirClase(self.c_clase.currentData() or ""))
        fila_que.addWidget(self.c_clase)
        fila_que.addStretch()
        dv.addLayout(fila_que)

        # lo que el programa aprende: es este / no es este / usar otro (David 2026-12-15)
        fila_dec = QHBoxLayout()
        self.b_si = QPushButton("✓ E&s este")
        self.b_si.setToolTip("El archivo entregado es el documento correcto: ya no saldrá «para revisar».")
        self.b_no = QPushButton("✗ &No es este")
        self.b_no.setToolTip("Ese archivo no se volverá a usar para esta fila del índice.")
        self.b_otro = QPushButton("Usar &otro archivo…")
        self.b_otro.setToolTip("Elija usted el archivo que es este documento. Si está partido, marque varios.")
        self.b_si.clicked.connect(lambda: self._decidir("si"))
        self.b_no.clicked.connect(lambda: self._decidir("no"))
        self.b_otro.clicked.connect(self._usarOtro)
        self.b_parte = QPushButton("+ Otra &parte…")
        self.b_parte.setToolTip("El documento está partido: suma otro archivo a esta fila "
                                "(p. ej. la hoja de firmas).")
        self.b_parte.clicked.connect(self._sumarParte)
        # «No aplica» (David 2026-12-22): el convenio no prevé ese documento; no pide archivo y
        # guarda «Su observación» junto con el estado. Pulsarlo otra vez lo quita.
        self.b_na = QPushButton("No &aplica")
        self.b_na.setToolTip("Este convenio no prevé ese documento: deja de contar como pendiente "
                             "y como faltante. Lo que escriba en «Su observación» se guarda con él.")
        self.b_na.clicked.connect(self._noAplica)
        for b in (self.b_si, self.b_no, self.b_na, self.b_otro, self.b_parte):
            fila_dec.addWidget(b)
        fila_dec.addSpacing(16)
        self.lbl_cand = QLabel("Parecidos:")
        self.c_cand = QComboBox()
        self.c_cand.setMinimumWidth(320)
        self.c_cand.currentIndexChanged.connect(lambda _i: self._verCandidato())
        self.b_ver_cand = QPushButton("Ver")
        self.b_ver_cand.clicked.connect(self._verCandidato)
        self.b_usar_cand = QPushButton("&Usar este")
        self.b_usar_cand.setToolTip("Este archivo es el documento de la fila.")
        self.b_usar_cand.clicked.connect(self._usarCandidato)
        for w in (self.lbl_cand, self.c_cand, self.b_ver_cand, self.b_usar_cand):
            fila_dec.addWidget(w)
        fila_dec.addStretch()
        dv.addLayout(fila_dec)
        self.lbl_decidido = QLabel("")
        self.lbl_decidido.setWordWrap(True)
        self.lbl_decidido.setStyleSheet("color:#1E6B34")
        dv.addWidget(self.lbl_decidido)

        self.lbl_archivo = QLabel("")
        self.lbl_archivo.setStyleSheet("color:#555")
        self.lbl_archivo.setWordWrap(True)
        dv.addWidget(self.lbl_archivo)
        self.area = QScrollArea()
        self.area.setWidgetResizable(True)
        self.area.setStyleSheet("QScrollArea{background:#5f6368}")
        self.hojas = QWidget()
        self.hojas.setStyleSheet("background:#5f6368")
        self.hojas_v = QVBoxLayout(self.hojas)
        self.hojas_v.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self.area.setWidget(self.hojas)
        dv.addWidget(self.area, 1)
        div.addWidget(der)
        div.setSizes([430, 970])
        v.addWidget(div, 1)

        QShortcut(QKeySequence(Qt.Key_PageDown), self, activated=lambda: self._mover(1))
        QShortcut(QKeySequence(Qt.Key_PageUp), self, activated=lambda: self._mover(-1))
        self._llenar()

    def irADocumento(self, resultado) -> None:
        """Se para en ese documento; si el filtro lo esconde, muestra todos."""
        if resultado not in self.visibles:
            self.filtro.setCurrentIndex(1)
        if resultado in self.visibles:
            self.lista.setCurrentCell(self.visibles.index(resultado), 1)

    def _aplicar(self):
        self.aplicar = True
        self.documento_actual = self._actual()
        self.accept()

    # ------------------------------------------------------------------ lista
    def _llenar(self):
        claves = FILTROS[self.filtro.currentIndex()][1]
        self.visibles = [x for x in self.todos if (bool(x.aviso) if claves == CON_AVISO else
                         claves is None or any(k in x.estado for k in claves))]
        if claves == ("Copiado", "Extraído"):
            self.visibles = [x for x in self.visibles if "revisar" not in x.estado]
        self.lista.setRowCount(0)
        for x in self.visibles:
            i = self.lista.rowCount()
            self.lista.insertRow(i)
            estado = (("⚠ " if x.aviso else "") + x.estadoTexto
                      + (" · " + self._decididos[id(x)] if id(x) in self._decididos else ""))
            for c, val in enumerate([x.entrada.numero, x.entrada.documento, estado]):
                it = QTableWidgetItem(str(val))
                it.setToolTip(str(val))
                if c == 2:
                    it.setForeground(QColor(self.colores.get(x.estado, "#333")))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                self.lista.setItem(i, c, it)
        self.lista.resizeRowsToContents()
        self.lbl_cuenta.setText(f"  {len(self.visibles)} de {len(self.todos)} documentos")
        if self.visibles:
            self.lista.setCurrentCell(0, 1)
        else:
            self._mostrar(-1)

    def _actual(self):
        f = self.lista.currentRow()
        return self.visibles[f] if 0 <= f < len(self.visibles) else None

    def _mover(self, paso: int):
        f = self.lista.currentRow() + paso
        if 0 <= f < len(self.visibles):
            self.lista.setCurrentCell(f, 1)

    # ------------------------------------------------------------- vista
    def _limpiarHojas(self):
        while self.hojas_v.count():
            w = self.hojas_v.takeAt(0).widget()
            if w:
                w.hide()
                w.setParent(None)
                w.deleteLater()

    def _mostrar(self, fila: int):
        self._limpiarHojas()
        x = self.visibles[fila] if 0 <= fila < len(self.visibles) else None
        for b in (self.b_abrir, self.b_carpeta, self.b_copiar):
            b.setEnabled(x is not None)
        self.b_origen.setEnabled(bool(x and x.origen))
        self.b_ant.setEnabled(fila > 0)
        self.b_sig.setEnabled(0 <= fila < len(self.visibles) - 1)
        self._mostrarDecision(x)
        if x is None:
            self.lbl_doc.setText("")
            self.lbl_obs.setText("")
            self.lbl_archivo.setText("")
            self.e_comentario.setText("")
            return
        color = self.colores.get(x.estado, "#333")
        self.lbl_doc.setText(f"<b>{x.entrada.numero}.</b> {x.entrada.documento}"
                             f"<br><span style='color:{color}'><b>{x.estadoTexto}</b></span>"
                             + (f" · citado en el informe: {x.citado}" if x.citado else ""))
        self.lbl_obs.setText("\n".join(t for t in (
            f"⚠ La fila del índice parece mal: {x.aviso}" if x.aviso else "", x.motivo, x.observacion) if t)
            or "Sin observaciones del programa.")
        self.e_comentario.setText(self._comentarios.get(id(x), ""))
        if not x.destino or not Path(x.destino).exists():
            self.lbl_archivo.setText("No hay archivo en la entrega para este documento."
                                     + (f" Se buscó: {x.pedido.nombre}" if x.pedido.nombre else ""))
            self.b_abrir.setEnabled(False)
            self.b_carpeta.setEnabled(bool(self.carpeta))
            if getattr(x, "candidatos", None):
                self._verCandidato()
            return
        self._dibujar(Path(x.destino))

    def _dibujar(self, ruta: Path, titulo: str = ""):
        self._limpiarHojas()
        ancho = max(400, self.area.viewport().width() - 40)
        try:
            imagenes, total = hojasComoImagen(ruta, ancho)
        except Exception as e:  # PDF dañado o bloqueado: igual se puede abrir
            imagenes, total = [], 0
            self.lbl_archivo.setText(f"{titulo}{ruta.name} · no se pudo dibujar ({e}). Use «Abrir».")
        else:
            extra = (f" · se muestran las primeras {len(imagenes)}, use «Abrir» para ver todo"
                     if total > len(imagenes) else "")
            self.lbl_archivo.setText(f"{titulo}{ruta.name} · {total} hoja(s){extra}" if imagenes else
                                     f"{titulo}{ruta.name} · sin vista previa para este tipo de "
                                     "archivo. Use «Abrir».")
        for n, img in enumerate(imagenes, 1):
            et = QLabel(f"Hoja {n}")
            et.setStyleSheet("color:white")
            self.hojas_v.addWidget(et, 0, Qt.AlignHCenter)
            lbl = QLabel()
            lbl.setPixmap(QPixmap.fromImage(img))
            self.hojas_v.addWidget(lbl, 0, Qt.AlignHCenter)
        self.area.verticalScrollBar().setValue(0)

    # ------------------------------------------------------------ botones
    def _abrirActual(self):
        x = self._actual()
        if x and x.destino and Path(x.destino).exists():
            abrir(str(x.destino))

    def _mostrarEnCarpeta(self):
        x = self._actual()
        if x and x.destino and Path(x.destino).exists():
            mostrar_en_carpeta(str(x.destino))
        elif self.carpeta:
            mostrar_en_carpeta(str(self.carpeta))

    def _mostrarOrigen(self):
        x = self._actual()
        if x and x.origen and Path(x.origen).exists():
            mostrar_en_carpeta(str(x.origen))

    def _guardarComentario(self, texto: str):
        x = self._actual()
        if x is not None:
            self._comentarios[id(x)] = texto
            # en una fila «No aplica» la observación va guardada con el estado
            if self.memoria is not None and self.memoria.noAplica(self.convenio, x.entrada.documento):
                self.memoria.marcarNoAplica(self.convenio, x.entrada.documento, texto)
                self.memoria.guardar()

    def _copiar(self):
        x = self._actual()
        if x is None:
            return
        QGuiApplication.clipboard().setText(textoParaClaude(x, self.e_comentario.text()))
        self.b_copiar.setText("✓ Copiado")
        from PySide6.QtCore import QTimer
        QTimer.singleShot(1500, lambda: self.b_copiar.setText("Copiar observación"))

    # ------------------------------------------------ lo que el programa aprende
    def _mostrarDecision(self, x):
        hay = x is not None and self.memoria is not None
        es_falta = hay and x.estado.startswith(("No encontrado", "No hallado", "No es", "Solo citado", "Sin texto"))
        clase = self.memoria.clase(self.convenio, x.entrada.documento) if hay else ""
        cita = clase == "cita"
        self.b_si.setEnabled(bool(hay and x.origen and not es_falta and not cita))
        self.b_no.setEnabled(bool(hay and x.origen and not cita))
        self.b_cita.setEnabled(bool(hay))
        self.b_cita.setText("Quitar «Es una &cita»" if cita else "Es una &cita")
        self.c_clase.setEnabled(bool(hay))
        self.c_clase.setCurrentIndex(max(0, self.c_clase.findData(clase)) if clase and not cita else 0)
        self.b_otro.setEnabled(bool(hay))
        self.b_parte.setEnabled(bool(hay))
        self.b_na.setEnabled(bool(hay))
        self.b_na.setText("Quitar «No &aplica»" if hay and self.memoria.noAplica(
            self.convenio, x.entrada.documento) else "No &aplica")
        cands = list(getattr(x, "candidatos", None) or []) if hay else []
        self.c_cand.blockSignals(True)
        self.c_cand.clear()
        for c in cands:
            self.c_cand.addItem(f"{c.ruta.name} ({c.puntaje} %)", c)
            self.c_cand.setItemData(self.c_cand.count() - 1, "; ".join(c.motivos), Qt.ToolTipRole)
        self.c_cand.blockSignals(False)
        for w in (self.lbl_cand, self.c_cand, self.b_ver_cand, self.b_usar_cand):
            w.setVisible(bool(cands))
        if not hay:
            self.lbl_decidido.setText("" if x is None else
                                      "No se pudo abrir la memoria de decisiones: los botones no están.")
            return
        ahora = self._decididos.get(id(x), "")
        antes = self.memoria.texto(self.convenio, x.entrada.documento)
        self.lbl_decidido.setText(
            (f"Decidido ahora: {ahora}. Pulse «Aplicar mis decisiones» (arriba) para verlo en "
             "la entrega. "
             if ahora else "") + (f"Lo que recuerdo de esta fila: {antes}" if antes else ""))

    def _candidato(self):
        return self.c_cand.currentData() if self.c_cand.count() else None

    def _verCandidato(self):
        c = self._candidato()
        if c is not None and Path(c.ruta).exists():
            self._dibujar(Path(c.ruta), f"Parecido {self.c_cand.currentIndex() + 1}: ")
            self.lbl_archivo.setText(self.lbl_archivo.text() + " · " + "; ".join(c.motivos))

    def _guardar(self, x, accion: str, archivo: Path, texto: str) -> bool:
        from salida.entrega import _huella
        from salida.extraer_documento import preparar
        try:
            codigos = preparar(x.entrada.documento, x.entrada.fecha, excluir=[self.convenio]).codigos
            self.memoria.decidir(self.convenio, x.entrada.documento, accion, Path(archivo),
                                 _huella(Path(archivo), {}), codigos)
            ok = self.memoria.guardar()
        except OSError as e:
            self.lbl_decidido.setText(f"No se pudo guardar: {e}")
            return False
        if not ok:
            self.lbl_decidido.setText("No se pudo guardar la decisión (¿carpeta datos protegida?).")
            return False
        self._anotar(x, texto)
        otra = self._filaConEseArchivo(x, Path(archivo)) if accion in ("usar", "parte") else None
        if otra is not None:    # caso 013-PSM-2023: la fila 2 quedó con el Kardex de la fila 16
            self.lbl_decidido.setText(
                f"⚠ Ojo: «{Path(archivo).name}» tiene el mismo contenido que el documento de la fila "
                f"{otra.entrada.numero} ({otra.entrada.documento}). Si no era ese, elija otro archivo. "
                + self.lbl_decidido.text())
        else:
            self._seguir(x)
        return True

    def _anotar(self, x, texto: str) -> None:
        """Deja a la vista lo decidido en SU fila (la lista pudo avanzar mientras se elegía el archivo)."""
        self._decididos[id(x)] = texto
        it = self.lista.item(self.visibles.index(x), 2) if x in self.visibles else None
        if it is not None:
            it.setText(f"{x.estadoTexto} · {texto}")
        if x in self.visibles and self._actual() is not x:
            self.lista.setCurrentCell(self.visibles.index(x), 1)
        self._mostrarDecision(x)
        self.b_aplicar.setEnabled(True)

    def _seguir(self, x) -> None:
        """Sigue solo con el próximo documento (deja ver el ✓ un momento)."""
        from PySide6.QtCore import QTimer
        QTimer.singleShot(500, lambda: self._actual() is x and self._mover(1))

    def _filaConEseArchivo(self, x, archivo: Path):
        """Otra fila de la entrega cuyo documento es ese mismo archivo (aunque se llame distinto)."""
        from salida.entrega import _huella
        try:
            tam, huella = archivo.stat().st_size, None
            for y in self.todos:
                if y.entrada is x.entrada or not y.origen or not y.destino or \
                        not y.estado.startswith(("Copiado", "Extraído")) or y.hojas is not None or \
                        y.entrada.numero == x.entrada.numero or \
                        Path(y.origen).stat().st_size != tam:
                    continue
                huella = huella or _huella(archivo, {})
                if _huella(Path(y.origen), {}) == huella:
                    return y
        except OSError:
            pass
        return None

    def _elegirClase(self, clase: str, seguir: bool = False) -> None:
        """«Es una cita», una clase de documento o '' (volver a lo automático)."""
        x = self._actual()
        if x is None or self.memoria is None:
            return
        doc = x.entrada.documento
        if clase == self.memoria.clase(self.convenio, doc):
            return
        if clase:
            self.memoria.marcarClase(self.convenio, doc, clase)
        else:
            self.memoria.quitarClase(self.convenio, doc)
        if not self.memoria.guardar():
            self.lbl_decidido.setText("No se pudo guardar la decisión (¿carpeta datos protegida?).")
            return
        self._anotar(x, "es una cita" if clase == "cita" else f"es {clase}" if clase else "automático")
        if seguir:
            self._seguir(x)

    def _esCita(self):
        x = self._actual()
        if x is None or self.memoria is None:
            return
        quitar = self.memoria.clase(self.convenio, x.entrada.documento) == "cita"
        self._elegirClase("" if quitar else "cita", seguir=not quitar)

    def _noAplica(self):
        x = self._actual()
        if x is None or self.memoria is None:
            return
        doc = x.entrada.documento
        quitar = self.memoria.noAplica(self.convenio, doc) is not None
        if quitar:
            self.memoria.quitarNoAplica(self.convenio, doc)
        else:
            self.memoria.marcarNoAplica(self.convenio, doc, self.e_comentario.text())
        if not self.memoria.guardar():
            self.lbl_decidido.setText("No se pudo guardar la decisión (¿carpeta datos protegida?).")
            return
        texto = "se quitó «No aplica»" if quitar else "no aplica"
        self._anotar(x, texto)
        if not quitar:
            self._seguir(x)

    def _decidir(self, accion: str):
        x = self._actual()
        if x is None or not x.origen or not Path(x.origen).exists():
            return
        self._guardar(x, accion, Path(x.origen),
                      "es este" if accion == "si" else f"no es «{Path(x.origen).name}»")

    def _usarCandidato(self):
        x, c = self._actual(), self._candidato()
        if x is not None and c is not None and Path(c.ruta).exists():
            self._guardar(x, "usar", Path(c.ruta), f"usar «{Path(c.ruta).name}»")

    def _usarOtro(self):
        x = self._actual()
        if x is None:
            return
        inicio = str(self.carpeta.parent) if self.carpeta else ""
        rutas, _ = QFileDialog.getOpenFileNames(self, f"Archivo para: {x.entrada.documento[:80]}", inicio,
                                                "Documentos (*.pdf *.docx *.xlsx *.jpg *.png);;Todos (*.*)")
        if rutas and self._guardar(x, "usar", Path(rutas[0]), f"usar «{Path(rutas[0]).name}»"):
            for r in rutas[1:]:
                self._guardar(x, "parte", Path(r), f"usar {len(rutas)} archivos")

    def _sumarParte(self):
        """Otro archivo del MISMO documento: se queda el que ya tiene la fila y se suma este."""
        x = self._actual()
        if x is None or self.memoria is None:
            return
        rutas, _ = QFileDialog.getOpenFileNames(
            self, f"Otra parte de: {x.entrada.documento[:80]}", str(self.carpeta.parent) if self.carpeta else "",
            "Documentos (*.pdf *.docx *.xlsx *.jpg *.png);;Todos (*.*)")
        if rutas:
            self._guardarPartes(x, [Path(r) for r in rutas])

    def _agregarDocumento(self):
        """Pide el documento, su fecha y su archivo, y lo guarda como fila agregada a mano."""
        if self.memoria is None:
            return
        dlg = QDialog(self)
        dlg.setWindowTitle("Agregar documento")
        dv = QVBoxLayout(dlg)
        dv.addWidget(QLabel("Documento (como debe salir en la entrega):"))
        e_doc = QLineEdit()
        e_doc.setPlaceholderText("Ej.: Kardex de Cuentas por Cobrar del GAD Parroquial La Esperanza")
        e_doc.setMinimumWidth(520)
        dv.addWidget(e_doc)
        dv.addWidget(QLabel("Fecha (opcional, dd/mm/aaaa):"))
        e_fecha = QLineEdit()
        e_fecha.setPlaceholderText("Ej.: 14/12/2026")
        dv.addWidget(e_fecha)
        fila_b = QHBoxLayout()
        fila_b.addStretch()
        b_ok, b_cancelar = QPushButton("Elegir archivo…"), QPushButton("Cancelar")
        b_ok.setObjectName("principal")
        b_ok.clicked.connect(lambda: dlg.accept() if e_doc.text().strip() else e_doc.setFocus())
        b_cancelar.clicked.connect(dlg.reject)
        fila_b.addWidget(b_ok)
        fila_b.addWidget(b_cancelar)
        dv.addLayout(fila_b)
        if dlg.exec() != QDialog.Accepted or not e_doc.text().strip():
            return
        documento = e_doc.text().strip()
        inicio = str(self.carpeta.parent) if self.carpeta else ""
        ruta, _ = QFileDialog.getOpenFileName(self, f"Archivo para: {documento[:80]}", inicio,
                                              "Documentos (*.pdf *.docx *.xlsx *.jpg *.png);;Todos (*.*)")
        if not ruta:
            return
        from salida.entrega import _huella
        try:
            self.memoria.agregarFila(self.convenio, documento, e_fecha.text(), Path(ruta),
                                     _huella(Path(ruta), {}))
            ok = self.memoria.guardar()
        except OSError as e:
            self.lbl_decidido.setText(f"No se pudo guardar: {e}")
            return
        if not ok:
            self.lbl_decidido.setText("No se pudo guardar (¿carpeta datos protegida?).")
            return
        self.lbl_decidido.setText(f"Agregado «{documento}» con «{Path(ruta).name}». Pulse «Aplicar mis "
                                  "decisiones» para ponerlo en la carpeta de entrega.")
        self.b_aplicar.setEnabled(True)

    def _guardarPartes(self, x, rutas: list[Path]) -> None:
        nuevas = list(rutas)
        if not self.memoria.elegido(self.convenio, x.entrada.documento):
            # lo que el programa ya entregó en la fila es la primera parte
            nuevas = [Path(y.origen) for y in self.todos if y.entrada is x.entrada and y.destino
                      and y.origen and Path(y.origen).exists()
                      and y.estado.startswith(("Copiado", "Extraído"))] + nuevas
        for r in dict.fromkeys(nuevas):
            if not self._guardar(x, "parte", r, f"+ {', '.join(p.name for p in rutas)}"):
                return
