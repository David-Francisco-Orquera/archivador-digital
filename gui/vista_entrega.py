"""Revisar la carpeta de entrega con vista previa (pedido de David, 2026-12-07).

Ventana grande: a la izquierda la lista del índice (N.º, documento, estado); a la derecha lo que
dice el índice, la observación del programa y las hojas del archivo entregado, para ver de un
vistazo si es el documento correcto. Botones: Abrir, Mostrar en carpeta (para mandar el archivo a
Claude) y Copiar observación (texto listo para pegar en el chat con su comentario)."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QGuiApplication, QImage, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QDialog, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
    QPushButton, QScrollArea, QSplitter, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from gui.herramientas_comun import abrir, mostrar_en_carpeta

MAX_HOJAS_VISTA = 25          # hojas que se dibujan (el resto: botón Abrir)
_IMAGENES = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif")

FILTROS = (
    ("Todos", None),
    ("Para revisar (amarillo)", ("revisar",)),
    ("No es el documento / no encontrados", ("No es", "No encontrado", "No hallado")),
    ("Físicos", ("Físico",)),
    ("Entregados sin observación", ("Copiado", "Extraído")),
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
              f"Estado: {x.estado}"]
    if x.destino:
        partes.append(f"Archivo entregado: {x.destino.name}")
    if x.origen:
        partes.append(f"Sacado de: {x.origen}")
    if x.observacion:
        partes.append(f"Observación del programa: {x.observacion}")
    if comentario.strip():
        partes.append(f"Mi observación: {comentario.strip()}")
    return "\n".join(partes)


class VistaEntrega(QDialog):
    def __init__(self, resultados: list, colores: dict, carpeta: Path | None = None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Revisar entrega con vista previa")
        self.setWindowFlag(Qt.WindowMaximizeButtonHint, True)
        self.resize(1400, 900)
        self.todos = list(resultados)
        self.visibles: list = []
        self.colores = colores
        self.carpeta = carpeta
        self._comentarios: dict[int, str] = {}

        v = QVBoxLayout(self)
        arriba = QHBoxLayout()
        arriba.addWidget(QLabel("Mostrar:"))
        self.filtro = QComboBox()
        for texto, _ in FILTROS:
            self.filtro.addItem(texto)
        self.filtro.currentIndexChanged.connect(self._llenar)
        arriba.addWidget(self.filtro)
        self.lbl_cuenta = QLabel("")
        arriba.addWidget(self.lbl_cuenta, 1)
        ayuda = QLabel("↑ ↓ cambia de documento · doble clic en la lista = abrir el archivo")
        ayuda.setStyleSheet("color:#666")
        arriba.addWidget(ayuda)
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

    # ------------------------------------------------------------------ lista
    def _llenar(self):
        claves = FILTROS[self.filtro.currentIndex()][1]
        self.visibles = [x for x in self.todos
                         if claves is None or any(k in x.estado for k in claves)]
        if claves == ("Copiado", "Extraído"):
            self.visibles = [x for x in self.visibles if "revisar" not in x.estado]
        self.lista.setRowCount(0)
        for x in self.visibles:
            i = self.lista.rowCount()
            self.lista.insertRow(i)
            for c, val in enumerate([x.entrada.numero, x.entrada.documento, x.estado]):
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
        if x is None:
            self.lbl_doc.setText("")
            self.lbl_obs.setText("")
            self.lbl_archivo.setText("")
            self.e_comentario.setText("")
            return
        color = self.colores.get(x.estado, "#333")
        self.lbl_doc.setText(f"<b>{x.entrada.numero}.</b> {x.entrada.documento}"
                             f"<br><span style='color:{color}'><b>{x.estado}</b></span>"
                             + (f" · citado en el informe: {x.citado}" if x.citado else ""))
        self.lbl_obs.setText(x.observacion or "Sin observaciones del programa.")
        self.e_comentario.setText(self._comentarios.get(id(x), ""))
        if not x.destino or not Path(x.destino).exists():
            self.lbl_archivo.setText("No hay archivo en la entrega para este documento."
                                     + (f" Se buscó: {x.pedido.nombre}" if x.pedido.nombre else ""))
            self.b_abrir.setEnabled(False)
            self.b_carpeta.setEnabled(bool(self.carpeta))
            return
        ancho = max(400, self.area.viewport().width() - 40)
        try:
            imagenes, total = hojasComoImagen(Path(x.destino), ancho)
        except Exception as e:  # PDF dañado o bloqueado: igual se puede abrir
            imagenes, total = [], 0
            self.lbl_archivo.setText(f"{x.destino.name} · no se pudo dibujar ({e}). Use «Abrir».")
        else:
            extra = (f" · se muestran las primeras {len(imagenes)}, use «Abrir» para ver todo"
                     if total > len(imagenes) else "")
            self.lbl_archivo.setText(f"{x.destino.name} · {total} hoja(s){extra}" if imagenes else
                                     f"{x.destino.name} · sin vista previa para este tipo de "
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

    def _copiar(self):
        x = self._actual()
        if x is None:
            return
        QGuiApplication.clipboard().setText(textoParaClaude(x, self.e_comentario.text()))
        self.b_copiar.setText("✓ Copiado")
        from PySide6.QtCore import QTimer
        QTimer.singleShot(1500, lambda: self.b_copiar.setText("Copiar observación"))
