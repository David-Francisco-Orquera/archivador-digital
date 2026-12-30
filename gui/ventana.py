"""Ventana principal del Archivador (Fase 5).

Pantallas en el orden del cierre (ver MENU): Inicio (gui/inicio.py: convenio + que falta);
PREPARAR: Ordenar carpeta (gui/carpetas_convenio.py), Quitar repetidos (gui/repetidos.py),
Separar y nombrar escaneados (Cargar, Progreso, Revision: gui/revision.py); ANALIZAR: Informe
de cierre (gui/paquete.py); ENTREGAR: Indice y carpeta de entrega (gui/entrega.py), Revisar
escaneado (gui/escaneado.py), Quipux (gui/quipux.py); HERRAMIENTAS: Buscar en el indice
(gui/buscador.py), Configuracion. Se navega con irA("clave").
Pensada para personal administrativo: textos en español, botones grandes y sin terminos tecnicos. El procesamiento corre en un hilo
aparte (gui/trabajador.py) para que la ventana no se congele.
"""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QSize, Qt, QThread, QUrl
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QFileDialog, QFormLayout, QFrame, QGroupBox, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMainWindow, QMessageBox, QPlainTextEdit,
    QProgressBar, QPushButton, QScrollArea, QSpinBox, QStackedWidget, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget,
)

from config.cargador import VALORES_DEFECTO, _copiaProfunda, cargarConfig, guardarConfig
from gui.buscador import PantallaBuscador
from gui.carpetas_convenio import PantallaCarpetas
from gui.entrega import PantallaEntrega
from gui.escaneado import PantallaEscaneado
from gui.inicio import PantallaInicio
from gui.paquete import PantallaPaquete
from gui.quipux import PantallaQuipux
from gui.repetidos import PantallaRepetidos
from gui.revision import PantallaRevision
from gui.sercop import PantallaSercop
from gui.trabajador import TrabajadorLote
from salida.lote import listarPdfs
from utilidades.comunes import carpeta_base, resolver_ruta

COLOR_ESTADO = {
    "pendiente": "#9E9E9E", "procesando": "#1565C0", "terminado": "#2E7D32",
    "requiere revisión": "#EF6C00", "error": "#C62828", "cancelado": "#6D4C41",
    "OK": "#2E7D32",
}


# Menú en el orden en que se trabaja un cierre (pedido de David 2026-12-07):
# (texto, clave de la pantalla o None = título de etapa, ayuda al pasar el mouse)
MENU = (
    ("🏠  Inicio (convenio)", "inicio",
     "Elija el convenio una vez: el resto de pantallas se llenan solas y aquí ve qué falta."),
    ("1. PREPARAR LA CARPETA", None, ""),
    ("Ordenar carpeta del convenio", "carpetas",
     "Inventario de la carpeta: qué hay, qué falta, repetidos, y a qué subcarpeta va cada archivo."),
    ("Quitar repetidos", "repetidos", "Aparta los archivos iguales (se pueden devolver)."),
    ("Separar y nombrar PDF", "cargar",
     "Corta un PDF escaneado grande en documentos y les pone tipo, número y fecha."),
    ("      ↳ Avance", "progreso", "Avance de la separación en curso."),
    ("      ↳ Revisar nombres", "revision", "Corrija tipo, número, fecha y páginas de lo separado."),
    ("2. ANALIZAR E INFORME", None, ""),
    ("Informe de cierre", "paquete",
     "Texto corto del expediente para Claude, Excel REGISTRO MAESTRO y luego el informe Word."),
    ("Buscar procesos en el SERCOP", "sercop",
     "Con el Excel maestro y el informe Word busca en compras públicas los procesos del convenio."),
    ("3. ENTREGAR", None, ""),
    ("Índice y carpeta de entrega", "entrega",
     "Índice desde el informe final y carpeta ENTREGA con los documentos numerados."),
    ("Revisar escaneado", "escaneado", "Compara lo impreso y escaneado con la carpeta de entrega."),
    ("Partes para Quipux", "quipux", "Partes de menos de 10 MB para subir a Quipux."),
    ("HERRAMIENTAS", None, ""),
    ("Buscar en el índice", "buscador", "Ubica en las carpetas cada documento de un índice."),
    ("Configuración", "config", "Calidad de la lectura de escaneados y carpeta de resultados."),
)


def _abrir(ruta: Path) -> None:
    QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    if principal:
        b.setObjectName("principal")
    return b


def _conDesplazamiento(pantalla: QWidget) -> QScrollArea:
    """Las pantallas con muchos botones no deben agrandar la ventana en laptops pequeñas:
    si no caben, aparece una barra para desplazarse."""
    marco = QScrollArea()
    marco.setWidget(pantalla)
    marco.setWidgetResizable(True)
    marco.setFrameShape(QScrollArea.NoFrame)
    return marco


class VentanaPrincipal(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Archivador Digital - oficios y memorandos")
        self.resize(1100, 720)
        pantalla = QApplication.primaryScreen()
        if pantalla is not None:   # laptop chica: que no quede nada fuera de la pantalla
            libre = pantalla.availableGeometry()
            self.resize(min(1100, libre.width() - 20), min(720, libre.height() - 40))
        self.setAcceptDrops(True)
        self.config = cargarConfig()
        self.hilo: QThread | None = None
        self.trabajador: TrabajadorLote | None = None
        self.ultimo_lote: Path | None = None

        self.menu = QListWidget()
        self.menu.setObjectName("menu")
        self.menu.setFixedWidth(230)
        self.menu.setWordWrap(True)
        self.menu.setTextElideMode(Qt.ElideNone)   # que no corte «Índice y carpeta de entrega»
        self.menu.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.paginas = QStackedWidget()
        self.inicio = PantallaInicio()
        self.entrega = PantallaEntrega()
        self.buscador = PantallaBuscador()
        self.repetidos = PantallaRepetidos()
        self.escaneado = PantallaEscaneado()
        self.paquete = PantallaPaquete()
        self.carpetas = PantallaCarpetas()
        self.quipux = PantallaQuipux()
        self.sercop = PantallaSercop()
        # pantallas por clave (el orden del menú lo da MENU, no el orden de creación)
        pantallas = {
            "inicio": self.inicio, "cargar": self._pantallaCargar(),
            "progreso": self._pantallaProgreso(), "revision": self._pantallaResultados(),
            "entrega": self.entrega, "buscador": self.buscador,
            "repetidos": self.repetidos, "escaneado": self.escaneado,
            "paquete": self.paquete, "carpetas": self.carpetas,
            "quipux": self.quipux, "config": self._pantallaConfig(),
            "sercop": self.sercop,
        }
        # todas con barra para desplazarse: así la ventana cabe en una laptop de 1366 x 768
        # (revisión 2026-12-22: pedía 1745 px de ancho)
        pantallas = {c: _conDesplazamiento(w) for c, w in pantallas.items()}
        self._indice: dict[str, int] = {}
        self._fila: dict[str, int] = {}
        for clave, w in pantallas.items():
            self._indice[clave] = self.paginas.addWidget(w)
        for texto, clave, ayuda in MENU:
            it = QListWidgetItem(texto)
            if clave is None:   # título de etapa: no se elige
                it.setFlags(Qt.NoItemFlags)
                f = it.font()
                f.setBold(True)
                f.setPointSize(9)
                it.setFont(f)
                it.setForeground(QColor("#0D47A1"))
                it.setSizeHint(QSize(0, 30))
            else:
                it.setData(Qt.UserRole, clave)
                self._fila[clave] = self.menu.count()
                # Qt calcula el alto sin contar el relleno del estilo y a veces corta el nombre con
                # «…»: si no cabe en una línea, se parte antes de la última palabra (aquí la letra aún
                # no tiene el tamaño del estilo: se mide con 1,25 de margen)
                if self.menu.fontMetrics().horizontalAdvance(texto) * 1.25 > 230 - 40 and " " in texto:
                    it.setText("\n".join(texto.rsplit(" ", 1)))
            if ayuda:
                it.setToolTip(ayuda)
            self.menu.addItem(it)
        self.menu.currentItemChanged.connect(self._alElegirMenu)
        self.inicio.irA.connect(self.irA)
        self.inicio.convenioCambiado.connect(lambda c: self._usarConvenio(c, forzar=True))

        # barra de arriba: el convenio con el que se trabaja, siempre a la vista
        barra = QFrame()
        barra.setObjectName("barra_convenio")
        hb = QHBoxLayout(barra)
        hb.setContentsMargins(8, 4, 8, 4)
        self.lbl_convenio = QLabel("")
        self.lbl_convenio.setWordWrap(True)
        hb.addWidget(self.lbl_convenio, 1)
        b_cambiar = QPushButton("Ver qué falta")
        b_cambiar.setToolTip("Inicio: elegir otro convenio y ver los pasos hechos y los que faltan")
        b_cambiar.clicked.connect(lambda: self.irA("inicio"))
        hb.addWidget(b_cambiar)
        # el siguiente paso del convenio, siempre a la vista (revisión 2026-12-22)
        self.b_siguiente = QPushButton("")
        self.b_siguiente.setObjectName("siguiente_barra")
        self.b_siguiente.clicked.connect(self._irSiguiente)
        hb.addWidget(self.b_siguiente)
        # aviso: la pantalla tiene carpetas de OTRO convenio (David 2026-12-30)
        self.marco_ajeno = QFrame()
        self.marco_ajeno.setObjectName("aviso_ajeno")
        self.marco_ajeno.setStyleSheet("#aviso_ajeno { background:#FFF3E0; border:1px solid #FFB74D;"
                                       " border-radius:4px; }")
        ha = QHBoxLayout(self.marco_ajeno)
        ha.setContentsMargins(8, 4, 8, 4)
        self.lbl_ajeno = QLabel("")
        self.lbl_ajeno.setWordWrap(True)
        ha.addWidget(self.lbl_ajeno, 1)
        self.b_ajeno = QPushButton("")
        self.b_ajeno.clicked.connect(self._corregirAjenas)
        ha.addWidget(self.b_ajeno)
        self.marco_ajeno.hide()
        derecha = QWidget()
        vd = QVBoxLayout(derecha)
        vd.setContentsMargins(0, 0, 0, 0)
        vd.addWidget(barra)
        vd.addWidget(self.marco_ajeno)
        vd.addWidget(self.paginas, 1)

        central = QWidget()
        capa = QHBoxLayout(central)
        capa.addWidget(self.menu)
        capa.addWidget(derecha, 1)
        self.setCentralWidget(central)
        self.irA("inicio")
        if self.inicio.carpeta():
            self._usarConvenio(self.inicio.carpeta(), forzar=False)
        else:
            self._mostrarConvenio()
        self.statusBar().showMessage("Listo. Arrastre PDFs o carpetas a la ventana.")
        self._prepararRetomar()

    def _prepararRetomar(self) -> None:
        """Al abrir: deja listo el último lote revisado en el documento donde se quedó."""
        try:
            from salida.revision import posicionGuardada
            carpeta, doc_id = posicionGuardada()
            if carpeta is None:
                return
            self.revision.cargarLote(carpeta, doc_id)
            self.ultimo_lote = carpeta
            c = self.revision.lote.conteo()
            faltan = c["total"] - c["revisados"]
            if faltan:
                self.statusBar().showMessage(
                    f"Tiene el lote «{carpeta.name}» a medio revisar ({c['revisados']} de {c['total']} "
                    "revisados). Entre a «Revisar nombres»: está en el documento donde se quedó.")
        except Exception as e:   # nunca impedir que el programa abra
            from gui.herramientas_comun import log_error
            log_error(f"retomar revisión: {type(e).__name__}: {e}")

    # ================================================================ navegación
    def irA(self, clave: str) -> None:
        """Muestra la pantalla `clave` (y marca su fila en el menú)."""
        if clave not in self._indice:
            return
        fila = self._fila.get(clave)
        if fila is not None and self.menu.currentRow() != fila:
            self.menu.setCurrentRow(fila)   # llama a _alElegirMenu
        else:
            self._mostrarPantalla(clave)

    def _alElegirMenu(self, actual, _anterior=None):
        if actual is None:
            return
        clave = actual.data(Qt.UserRole)
        if clave:
            self._mostrarPantalla(clave)

    def _mostrarPantalla(self, clave: str) -> None:
        if clave == "inicio":
            self.inicio.refrescar()   # puede haber cambiado algo en otra pantalla
        self.paginas.setCurrentIndex(self._indice[clave])
        self._mostrarConvenio()
        self._revisarAjenas(clave)

    def _revisarAjenas(self, clave: str | None = None) -> None:
        """Si la pantalla que se ve tiene carpetas de OTRO convenio (usted las eligió a mano, o
        estaba trabajando cuando cambió el convenio), lo dice arriba con un botón para corregirlo."""
        clave = clave or self.pantallaActual()
        pantalla = self._pantallasConvenio().get(clave)
        e = self.inicio.estado
        ajenas = self._ajenas(pantalla) if pantalla is not None else []
        if not ajenas or e is None:
            self.marco_ajeno.hide()
            return
        from salida.estado_convenio import numeroConvenio
        otros = sorted({numeroConvenio(r) for r in ajenas} - {""})
        self.lbl_ajeno.setText(
            f"⚠ <b>Ojo:</b> esta pantalla tiene carpetas o archivos del convenio <b>{', '.join(otros)}</b>, "
            f"no del que eligió en Inicio (<b>{e.numero or e.carpeta.name}</b>). Si sigue así, lo que haga "
            "se guarda en el otro convenio.")
        self.lbl_ajeno.setToolTip("\n".join(ajenas[:10]))
        self.b_ajeno.setText(f"Usar las de {e.numero or e.carpeta.name}")
        self.marco_ajeno.show()

    def _corregirAjenas(self) -> None:
        pantalla = self._pantallasConvenio().get(self.pantallaActual())
        e = self.inicio.estado
        if pantalla is None or e is None:
            return
        ocupado = getattr(pantalla, "ocupado", None)
        if callable(ocupado) and ocupado():
            QMessageBox.information(self, "Trabajando", "Espere a que esta pantalla termine lo que está "
                                    "haciendo y vuelva a pulsar el botón.")
            return
        self._usarConvenio(str(e.carpeta), True, solo=[pantalla])
        self._revisarAjenas()
        self.statusBar().showMessage(f"Listo: esta pantalla ya usa las carpetas del convenio "
                                     f"{e.numero or e.carpeta.name}.")

    def pantallaActual(self) -> str:
        i = self.paginas.currentIndex()
        return next((c for c, n in self._indice.items() if n == i), "")

    def _irSiguiente(self) -> None:
        e = self.inicio.estado
        if e is not None and e.siguiente is not None:
            self.irA(e.siguiente.pantalla)

    def _mostrarConvenio(self) -> None:
        e = self.inicio.estado
        if e is None:
            self.lbl_convenio.setText("<b>Sin convenio elegido.</b> Elíjalo en Inicio y las pantallas "
                                      "se llenan solas.")
            self.b_siguiente.hide()
        else:
            nro = e.numero or e.carpeta.name
            self.lbl_convenio.setText(f"Convenio <b>{nro}</b>: {e.hechos} de {e.total} pasos hechos")
            self.lbl_convenio.setToolTip(str(e.carpeta))
            s = e.siguiente
            if s is None or self.pantallaActual() == "inicio":   # Inicio ya tiene su botón grande
                self.b_siguiente.hide()
            else:
                self.b_siguiente.setText(f"Siguiente: {s.titulo} →")
                self.b_siguiente.setToolTip(f"{s.para_que}\nNecesita: {s.necesita}")
                self.b_siguiente.show()

    def _pantallasConvenio(self) -> dict:
        return {"carpetas": self.carpetas, "paquete": self.paquete, "entrega": self.entrega,
                "escaneado": self.escaneado, "quipux": self.quipux, "buscador": self.buscador,
                "repetidos": self.repetidos, "sercop": self.sercop}

    def _ajenas(self, pantalla) -> list[str]:
        """Rutas de OTRO convenio que tiene una pantalla (lo que recordaba de la última vez)."""
        e = self.inicio.estado
        if e is None:
            return []
        from gui.herramientas_comun import rutasAjenas
        try:
            return rutasAjenas(pantalla, str(e.carpeta), e.numero)
        except Exception:
            return []

    def _usarConvenio(self, carpeta: str, forzar: bool, solo=None) -> None:
        """Lleva el convenio elegido a cada pantalla. forzar=True cuando usted lo cambia en
        Inicio (se reemplazan las carpetas del convenio anterior). Al abrir el programa se llenan
        los campos vacíos y, además, se reemplaza lo que la pantalla recordaba de OTRO convenio
        (David 2026-12-30: antes quedaban las carpetas del convenio anterior y se podía guardar
        algo en el convenio equivocado)."""
        estado = self.inicio.estado
        for pantalla in (solo or self._pantallasConvenio().values()):
            usar = getattr(pantalla, "usarConvenio", None)
            ocupado = getattr(pantalla, "ocupado", None)
            if usar is None or (callable(ocupado) and ocupado()):
                continue
            try:
                usar(carpeta, estado, forzar or bool(self._ajenas(pantalla)))
            except Exception as e:   # una pantalla nunca debe impedir abrir el programa
                from gui.herramientas_comun import log_error
                log_error(f"usarConvenio {type(pantalla).__name__}: {type(e).__name__}: {e}")
        self._mostrarConvenio()
        if forzar and estado is not None:
            self.statusBar().showMessage(f"Convenio {estado.numero or estado.carpeta.name}: "
                                         "las pantallas ya tienen sus carpetas.")

    # ================================================================ 1. Cargar
    def _pantallaCargar(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        titulo = QLabel("Separar y nombrar PDF")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        self.zona = QLabel("Arrastre aquí uno o varios PDF, o una carpeta completa\n"
                           "(o use los botones de abajo)")
        self.zona.setAlignment(Qt.AlignCenter)
        self.zona.setObjectName("zona")
        self.zona.setMinimumHeight(110)
        v.addWidget(self.zona)

        botones = QHBoxLayout()
        b_pdf, b_carpeta = _boton("Agregar PDF…"), _boton("Agregar carpeta…")
        b_quitar, b_vaciar = _boton("Quitar seleccionados"), _boton("Vaciar lista")
        b_pdf.clicked.connect(self._elegirPdfs)
        b_carpeta.clicked.connect(self._elegirCarpeta)
        b_quitar.clicked.connect(self._quitarSeleccionados)
        b_vaciar.clicked.connect(lambda: self.cola.setRowCount(0))
        for b in (b_pdf, b_carpeta, b_quitar, b_vaciar):
            botones.addWidget(b)
        botones.addStretch()
        v.addLayout(botones)

        self.cola = QTableWidget(0, 3)
        self.cola.setHorizontalHeaderLabels(["Archivo", "Carpeta", "Estado"])
        self.cola.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.cola.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.cola.setColumnWidth(2, 160)
        self.cola.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.cola.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.cola.verticalHeader().setVisible(False)
        v.addWidget(self.cola, 1)

        abajo = QHBoxLayout()
        abajo.addWidget(QLabel("Nombre del lote:"))
        self.nombre_lote = QLineEdit()
        self.nombre_lote.setPlaceholderText("automático (lote_fecha_hora)")
        abajo.addWidget(self.nombre_lote, 1)
        self.b_procesar = _boton("Procesar", principal=True)
        self.b_procesar.setMinimumWidth(180)
        self.b_procesar.clicked.connect(self._iniciar)
        abajo.addWidget(self.b_procesar)
        v.addLayout(abajo)
        return w

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        rutas = [u.toLocalFile() for u in e.mimeData().urls() if u.isLocalFile()]
        self._agregar(rutas)
        self.irA("cargar")

    def _elegirPdfs(self):
        rutas, _ = QFileDialog.getOpenFileNames(self, "Elegir PDF", "", "Documentos PDF (*.pdf)")
        self._agregar(rutas)

    def _elegirCarpeta(self):
        ruta = QFileDialog.getExistingDirectory(self, "Elegir carpeta con PDF")
        if ruta:
            self._agregar([ruta])

    def _agregar(self, rutas: list[str]):
        if self._procesando():
            QMessageBox.information(self, "Procesando", "Espere a que termine el lote actual.")
            return
        ya = {self.cola.item(r, 0).data(Qt.UserRole).lower() for r in range(self.cola.rowCount())}
        nuevos = 0
        for pdf in listarPdfs(rutas):
            if pdf.suffix.lower() != ".pdf" or str(pdf).lower() in ya:
                continue
            fila = self.cola.rowCount()
            self.cola.insertRow(fila)
            item = QTableWidgetItem(pdf.name)
            item.setData(Qt.UserRole, str(pdf))
            self.cola.setItem(fila, 0, item)
            self.cola.setItem(fila, 1, QTableWidgetItem(str(pdf.parent)))
            self._ponerEstado(fila, "pendiente")
            nuevos += 1
        self.statusBar().showMessage(f"{nuevos} PDF agregado(s). Total en la lista: {self.cola.rowCount()}")

    def _quitarSeleccionados(self):
        for fila in sorted({i.row() for i in self.cola.selectedIndexes()}, reverse=True):
            self.cola.removeRow(fila)

    def _ponerEstado(self, fila: int, estado: str):
        item = QTableWidgetItem(estado)
        item.setForeground(QColor(COLOR_ESTADO.get(estado, "#000000")))
        f = item.font()
        f.setBold(True)
        item.setFont(f)
        self.cola.setItem(fila, 2, item)

    # ================================================================ 2. Progreso
    def _pantallaProgreso(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        titulo = QLabel("Avance")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        self.lbl_archivo = QLabel("Sin procesos en curso.")
        v.addWidget(self.lbl_archivo)
        v.addWidget(QLabel("Archivo actual (páginas):"))
        self.barra_archivo = QProgressBar()
        v.addWidget(self.barra_archivo)
        v.addWidget(QLabel("Lote completo:"))
        self.barra_global = QProgressBar()
        self.barra_global.setRange(0, 1000)
        self.barra_global.setFormat("%p%")
        v.addWidget(self.barra_global)
        self.registro = QPlainTextEdit()
        self.registro.setReadOnly(True)
        self.registro.setMaximumBlockCount(5000)
        v.addWidget(self.registro, 1)
        self.lbl_resumen = QLabel("")
        self.lbl_resumen.setWordWrap(True)
        self.lbl_resumen.setObjectName("resumen")
        v.addWidget(self.lbl_resumen)
        fila = QHBoxLayout()
        self.b_cancelar = _boton("Cancelar")
        self.b_cancelar.setEnabled(False)
        self.b_cancelar.clicked.connect(self._cancelar)
        self.b_abrir_lote = _boton("Abrir carpeta del lote")
        self.b_abrir_indice = _boton("Abrir índice Excel")
        self.b_ver = _boton("Revisar documentos", principal=True)
        for b in (self.b_abrir_lote, self.b_abrir_indice, self.b_ver):
            b.setEnabled(False)
        self.b_abrir_lote.clicked.connect(lambda: self.ultimo_lote and _abrir(self.ultimo_lote))
        self.b_abrir_indice.clicked.connect(
            lambda: self.ultimo_lote and _abrir(self.ultimo_lote / "indice.xlsx"))
        self.b_ver.clicked.connect(self._verRevision)
        self.lbl_mientras = QLabel("")
        self.lbl_mientras.setWordWrap(True)
        v.addWidget(self.lbl_mientras)
        fila.addWidget(self.b_cancelar)
        fila.addStretch()
        for b in (self.b_abrir_lote, self.b_abrir_indice, self.b_ver):
            fila.addWidget(b)
        v.addLayout(fila)
        return w

    def _verRevision(self) -> None:
        """Abre la revisión del lote actual (aunque todavía se esté analizando)."""
        if self.ultimo_lote and self.revision.carpetaLote() != self.ultimo_lote \
                and (self.ultimo_lote / "lote.json").exists():
            self.revision.cargarLote(self.ultimo_lote)
        self.irA("revision")

    def _procesando(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()

    def _iniciar(self):
        if self._procesando():
            return
        archivos = [self.cola.item(r, 0).data(Qt.UserRole) for r in range(self.cola.rowCount())]
        if not archivos:
            QMessageBox.information(self, "Sin archivos", "Agregue primero uno o varios PDF.")
            return
        for r in range(self.cola.rowCount()):
            self._ponerEstado(r, "pendiente")
        self.registro.clear()
        self.lbl_resumen.setText("")
        self.lbl_mientras.setText("")
        self._lote_en_curso = None
        self.barra_archivo.setValue(0)
        self.barra_global.setValue(0)
        for b in (self.b_abrir_lote, self.b_abrir_indice, self.b_ver):
            b.setEnabled(False)
        self.b_procesar.setEnabled(False)
        self.b_cancelar.setEnabled(True)
        self.irA("progreso")

        self.hilo = QThread(self)
        self.trabajador = TrabajadorLote(archivos, cargarConfig(),
                                         self.nombre_lote.text().strip() or None)
        self.trabajador.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajador.ejecutar)
        self.trabajador.progreso.connect(self._alProgresar)
        self.trabajador.mensaje.connect(self.registro.appendPlainText)
        self.trabajador.terminado.connect(self._alTerminar)
        self.trabajador.fallo.connect(self._alFallar)
        self.trabajador.terminado.connect(self.hilo.quit)
        self.trabajador.fallo.connect(self.hilo.quit)
        self.hilo.finished.connect(self.trabajador.deleteLater)
        self.hilo.start()
        self.statusBar().showMessage("Procesando… puede seguir usando la computadora.")

    def _alProgresar(self, ev: dict):
        carpeta = Path(ev["carpeta"]) if ev.get("carpeta") else None
        if carpeta and getattr(self, "_lote_en_curso", None) != carpeta:
            self._lote_en_curso = carpeta
            self.ultimo_lote = carpeta
            self.b_abrir_lote.setEnabled(True)
        if carpeta and ev["estado"] != "procesando":
            # un PDF terminó: sus documentos ya se pueden revisar sin esperar al resto
            if self.revision.carpetaLote() == carpeta:
                self.revision.refrescarNuevos()
            elif self.revision.carpetaLote() is None or self.pantallaActual() != "revision":
                try:
                    self.revision.cargarLote(carpeta)
                except Exception:
                    pass
            if self.revision.carpetaLote() == carpeta and self.revision.lote.documentos:
                self.b_ver.setEnabled(True)
                n = len(self.revision.lote.documentos)
                self.lbl_mientras.setText(
                    f"✔ Ya hay {n} documento(s) listos. Puede pulsar «Revisar documentos» y poner "
                    "los nombres mientras se analiza el resto: lo nuevo se va sumando a la lista.")
        fila = ev["n_archivo"] - 1
        if 0 <= fila < self.cola.rowCount():
            self._ponerEstado(fila, ev["estado"])
        self.lbl_archivo.setText(f"Archivo {ev['n_archivo']} de {ev['total_archivos']}: {ev['archivo']}")
        tot = max(ev.get("total_paginas") or 0, 0)
        if tot:
            self.barra_archivo.setRange(0, tot)
            self.barra_archivo.setValue(ev.get("pagina") or 0)
            self.barra_archivo.setFormat(f"página %v de {tot}")
        fraccion = (ev.get("pagina") or 0) / tot if tot else 0
        if ev["estado"] != "procesando":
            fraccion = 1
        hecho = (ev["n_archivo"] - 1 + fraccion) / max(ev["total_archivos"], 1)
        self.barra_global.setValue(int(hecho * 1000))

    def _cancelar(self):
        if self.trabajador and self._procesando():
            self.trabajador.cancelar()
            self.b_cancelar.setEnabled(False)
            self.statusBar().showMessage("Cancelando: se detiene al terminar la página actual…")

    def _finProceso(self):
        self.b_procesar.setEnabled(True)
        self.b_cancelar.setEnabled(False)

    def _alTerminar(self, r: dict):
        self._finProceso()
        self.ultimo_lote = Path(r["carpeta"])
        s = r["resumen"]
        texto = (f"Lote «{s['Lote']}»: {s['Documentos generados']} documento(s) generados, "
                 f"{s['Documentos OK']} correctos y {s['Documentos para revisión']} para revisión.")
        if r["errores"]:
            texto += f" {len(r['errores'])} PDF no se pudieron leer (ver hoja Errores del índice)."
        if r.get("cancelado"):
            texto = "Proceso CANCELADO. " + texto
        self.lbl_resumen.setText(texto)
        self.barra_global.setValue(1000 if not r.get("cancelado") else self.barra_global.value())
        for b in (self.b_abrir_lote, self.b_abrir_indice, self.b_ver):
            b.setEnabled(True)
        self._cargarResultados(self.ultimo_lote)
        self.statusBar().showMessage("Terminado. " + texto)

    def _alFallar(self, msg: str):
        self._finProceso()
        QMessageBox.critical(self, "Error", "Ocurrió un error inesperado y el lote se detuvo:\n\n"
                             + msg + "\n\nRevise el archivo logs/archivador.log.")

    # ================================================================ 3. Revision
    def _pantallaResultados(self) -> QWidget:
        self.revision = PantallaRevision(resolver_ruta(self.config["salida"]["carpeta"]))
        return self.revision

    def _cargarResultados(self, carpeta: Path):
        self.ultimo_lote = carpeta
        if self.revision.carpetaLote() == carpeta:
            self.revision.refrescarNuevos()   # se estaba revisando: no se pierde dónde iba
        else:
            self.revision.cargarLote(carpeta)
        self.lbl_mientras.setText("")

    # ================================================================ 4. Configuracion
    def _pantallaConfig(self) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        titulo = QLabel("Configuración")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)

        g_ocr = QGroupBox("Calidad de la lectura de los escaneados")
        f = QFormLayout(g_ocr)
        self.c_dpi = QSpinBox()
        self.c_dpi.setRange(300, 400)
        self.c_dpi.setSingleStep(50)
        self.c_dpi.setSuffix(" (normal: 300)")
        self.c_conf_min = QSpinBox()
        self.c_conf_min.setRange(0, 100)
        self.c_conf_min.setSuffix(" %")
        self.c_conf_reint = QSpinBox()
        self.c_conf_reint.setRange(0, 100)
        self.c_conf_reint.setSuffix(" %")
        f.addRow("Resolución de lectura (más = más lento y preciso):", self.c_dpi)
        f.addRow("Marcar para revisión si la página baja de:", self.c_conf_min)
        f.addRow("Reintentar con otros ajustes si baja de:", self.c_conf_reint)
        self.c_rot = QCheckBox("Enderezar páginas giradas (90°, 180°)")
        self.c_desk = QCheckBox("Corregir páginas inclinadas")
        self.c_ruido = QCheckBox("Quitar manchas y ruido del escaneo")
        self.c_bin = QCheckBox("Mejorar contraste del texto")
        for c in (self.c_rot, self.c_desk, self.c_ruido, self.c_bin):
            f.addRow(c)
        v.addWidget(g_ocr)

        g_sal = QGroupBox("Salida")
        f2 = QFormLayout(g_sal)
        fila = QHBoxLayout()
        self.c_salida = QLineEdit()
        b_sal = QPushButton("Elegir…")
        b_sal.clicked.connect(self._elegirSalida)
        fila.addWidget(self.c_salida, 1)
        fila.addWidget(b_sal)
        f2.addRow("Carpeta de resultados:", fila)
        self.c_jpeg = QSpinBox()
        self.c_jpeg.setRange(60, 95)
        f2.addRow("Calidad de imagen de los PDF (60-95):", self.c_jpeg)
        v.addWidget(g_sal)

        g_ia = QGroupBox("IA en la nube (opcional, desactivada)")
        f3 = QFormLayout(g_ia)
        aviso = QLabel("⚠ Si se activa, las páginas de baja calidad SALEN DEL EQUIPO hacia un "
                       "servicio externo por internet. Úselo solo si su institución lo permite.\n"
                       "Por ahora solo se guarda la preferencia: el envío todavía no está "
                       "implementado y nada sale del equipo.")
        aviso.setWordWrap(True)
        aviso.setObjectName("aviso")
        f3.addRow(aviso)
        self.c_ia = QCheckBox("Enviar a la nube solo las páginas de baja confianza")
        self.c_ia.toggled.connect(self._confirmarIa)
        f3.addRow(self.c_ia)
        self.c_clave = QLineEdit()
        self.c_clave.setEchoMode(QLineEdit.Password)
        self.c_clave.setPlaceholderText("clave de API (se guarda en config/clave_api.txt)")
        f3.addRow("Clave de API:", self.c_clave)
        # la «IA en la nube» todavía no envía nada: no se muestra (revisión 2026-12-22); su valor
        # guardado se conserva igual
        g_ia.hide()

        fila_b = QHBoxLayout()
        b_def = _boton("Restaurar valores por defecto")
        b_def.clicked.connect(self._restaurarConfig)
        b_guardar = _boton("Guardar", principal=True)
        b_guardar.clicked.connect(self._guardarConfig)
        fila_b.addStretch()
        fila_b.addWidget(b_def)
        fila_b.addWidget(b_guardar)
        v.addLayout(fila_b)
        v.addStretch()
        self._mostrarConfig(self.config)
        return w

    def _mostrarConfig(self, c: dict):
        pre = c["preprocesado"]
        self.c_dpi.setValue(int(c["dpi_renderizado"]))
        self.c_conf_min.setValue(int(c["confianza_minima_pagina"]))
        self.c_conf_reint.setValue(int(c["confianza_umbral_reintento"]))
        self.c_rot.setChecked(bool(pre["rotacion_osd"]))
        self.c_desk.setChecked(bool(pre["deskew"]))
        self.c_ruido.setChecked(bool(pre["eliminar_ruido"]))
        self.c_bin.setChecked(bool(pre["binarizacion_adaptativa"]))
        self.c_salida.setText(str(c["salida"]["carpeta"]))
        self.c_jpeg.setValue(int(c["salida"].get("calidad_jpeg", 80)))
        self.c_ia.blockSignals(True)
        self.c_ia.setChecked(bool(c.get("ia_nube", {}).get("activada", False)))
        self.c_ia.blockSignals(False)
        ruta_clave = resolver_ruta(c.get("ia_nube", {}).get("archivo_clave", "config/clave_api.txt"))
        self.c_clave.setText(ruta_clave.read_text(encoding="utf-8").strip() if ruta_clave.exists() else "")

    def _confirmarIa(self, activada: bool):
        if not activada:
            return
        r = QMessageBox.warning(
            self, "Los documentos saldrán del equipo",
            "Al activar esta opción, las páginas de baja confianza se enviarán por internet a un "
            "servicio externo de inteligencia artificial.\n\n¿Está seguro de activarla?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if r != QMessageBox.Yes:
            self.c_ia.setChecked(False)

    def _elegirSalida(self):
        ruta = QFileDialog.getExistingDirectory(self, "Carpeta de resultados",
                                                str(resolver_ruta(self.c_salida.text() or "salida")))
        if ruta:
            p = Path(ruta)
            try:  # dentro de la app se guarda relativa (portable en la USB)
                p = p.resolve().relative_to(carpeta_base())
            except ValueError:
                pass
            self.c_salida.setText(str(p))

    def _guardarConfig(self):
        c = cargarConfig()
        c["dpi_renderizado"] = self.c_dpi.value()
        c["confianza_minima_pagina"] = self.c_conf_min.value()
        c["confianza_umbral_reintento"] = self.c_conf_reint.value()
        c["preprocesado"].update(rotacion_osd=self.c_rot.isChecked(), deskew=self.c_desk.isChecked(),
                                 eliminar_ruido=self.c_ruido.isChecked(),
                                 binarizacion_adaptativa=self.c_bin.isChecked())
        c["salida"]["carpeta"] = self.c_salida.text().strip() or "salida"
        c["salida"]["calidad_jpeg"] = self.c_jpeg.value()
        c.setdefault("ia_nube", {})["activada"] = self.c_ia.isChecked()
        ruta_clave = resolver_ruta(c["ia_nube"].get("archivo_clave", "config/clave_api.txt"))
        clave = self.c_clave.text().strip()
        if clave:
            ruta_clave.write_text(clave, encoding="utf-8")
        elif ruta_clave.exists():
            ruta_clave.unlink()
        guardarConfig(c)
        self.config = c
        self.statusBar().showMessage("Configuración guardada.")

    def _restaurarConfig(self):
        defecto = _copiaProfunda(VALORES_DEFECTO)
        self._mostrarConfig(defecto)
        self.statusBar().showMessage("Valores por defecto cargados: pulse Guardar para aplicarlos.")

    # ================================================================ cierre
    def closeEvent(self, e):
        if self.repetidos.ocupado():
            QMessageBox.information(self, "Quitar repetidos trabajando",
                                    "Espere a que termine (o pulse Detener en «Quitar repetidos»).")
            e.ignore()
            return
        self.buscador.guardarPreferencias()
        self.repetidos.guardarPreferencias()
        if self.escaneado.ocupado():
            QMessageBox.information(self, "Revisando el escaneado",
                                    "Espere a que termine (o pulse Detener en «Revisar escaneado»).")
            e.ignore()
            return
        if self.paquete.ocupado():
            QMessageBox.information(self, "Armando el paquete",
                                    "Espere a que termine (o pulse Detener en «Informe de cierre»).")
            e.ignore()
            return
        if self.carpetas.ocupado():
            QMessageBox.information(self, "Revisando carpetas",
                                    "Espere a que termine (o pulse Detener en «Ordenar carpeta del convenio»).")
            e.ignore()
            return
        self.sercop.detener_y_esperar()   # lo ya consultado queda guardado
        self.entrega.detenerFondo()   # la lectura de fondo se para sola (lo leído queda)
        if self.entrega.ocupado():
            QMessageBox.information(self, "Copiando archivos",
                                    "Espere a que termine de crearse la carpeta de entrega.")
            e.ignore()
            return
        if self.quipux.ocupado():
            r = QMessageBox.question(self, "Comprimiendo para Quipux",
                                     "¿Detener la compresión y salir? Los originales no se tocan.")
            if r != QMessageBox.Yes:
                e.ignore()
                return
            self.quipux.detener_y_esperar()
        if self._procesando():
            r = QMessageBox.question(self, "Hay un proceso en curso",
                                     "¿Cancelar el procesamiento y salir?")
            if r != QMessageBox.Yes:
                e.ignore()
                return
            self.trabajador.cancelar()
            self.hilo.quit()
            self.hilo.wait(120000)
        e.accept()


ESTILO = """
QWidget { font-size: 11pt; }
QLabel#titulo { font-size: 17pt; font-weight: bold; color: #1F3864; padding: 4px 0 8px 0; }
QLabel#zona { border: 2px dashed #8EA9DB; border-radius: 10px; background: #F2F6FC;
              color: #305496; font-size: 12pt; }
QLabel#aviso { color: #B71C1C; font-weight: bold; }
QLabel#resumen { font-size: 12pt; font-weight: bold; color: #1F3864; }
QPushButton { padding: 6px 14px; }
QPushButton:disabled { color: #A6A6A6; }
QPushButton#principal { background: #305496; color: white; font-weight: bold; border-radius: 5px; }
QPushButton#principal:disabled { background: #9DB0D3; }
QListWidget { font-size: 12pt; }
QListWidget::item { padding: 12px 8px; }
QListWidget::item:selected { background: #305496; color: white; }
QListWidget#menu::item { padding: 7px 8px; }
QFrame#barra_convenio { background: #F1F8E9; border: 1px solid #C5E1A5; border-radius: 5px; }
QPushButton#siguiente_barra { background: #2E7D32; color: white; font-weight: bold; border-radius: 5px; }
QLabel#ayuda_inicio { background: #FFFDE7; border: 1px solid #FFF59D; border-radius: 5px; padding: 6px; }
"""


def aplicarTema(app) -> None:
    """Tema claro fijo (estilo Fusion), igual en todos los equipos aunque
    Windows este en modo oscuro: asi los colores de estado siempre se leen."""
    from PySide6.QtGui import QPalette

    app.setStyle("Fusion")
    p = QPalette()
    claro = {
        QPalette.Window: "#F3F3F3", QPalette.WindowText: "#1A1A1A", QPalette.Base: "#FFFFFF",
        QPalette.AlternateBase: "#F7F9FC", QPalette.Text: "#1A1A1A", QPalette.Button: "#E9EDF3",
        QPalette.ButtonText: "#1A1A1A", QPalette.Highlight: "#305496",
        QPalette.HighlightedText: "#FFFFFF", QPalette.ToolTipBase: "#FFFFE1",
        QPalette.ToolTipText: "#1A1A1A", QPalette.PlaceholderText: "#7A7A7A",
    }
    for rol, color in claro.items():
        p.setColor(rol, QColor(color))
    app.setPalette(p)
    app.setStyleSheet(ESTILO)
