"""Pantalla 10 "Comprimir y dividir para Quipux". Motor: salida/quipux.py.

Elige un .rar/.zip/.7z o una carpeta con los PDF de respaldo, los ordena, los comprime (gris o color,
150 ppp) y los une en partes de maximo 9,5 MB para subir a Quipux. Los originales no se tocan."""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QCheckBox, QDoubleSpinBox, QFileDialog, QGridLayout, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QMessageBox, QProgressBar, QPushButton, QRadioButton, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

from gui.herramientas_comun import ponerTexto, rutaPaso
from gui.herramientas_comun import guardar_json, leer_json
from salida import quipux

PREFS = "quipux.json"
# cuanto de la barra ocupa cada paso (de 0 a 100)
TRAMOS = {"descomprimir": (0, 15), "comprimir": (15, 90), "dividir": (90, 100), "listo": (100, 100)}


def _boton(texto: str, principal: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setMinimumHeight(38)
    if principal:
        b.setObjectName("principal")
    return b


def _mb(n: int) -> str:
    return f"{n / quipux.MB:,.2f} MB".replace(",", "X").replace(".", ",").replace("X", ".")


class _Trabajo(QObject):
    avance = Signal(str, int, int, str)
    terminado = Signal(object)
    fallo = Signal(str)

    def __init__(self, opciones: quipux.Opciones):
        super().__init__()
        self.opciones = opciones
        self.parar = threading.Event()
        self.procesos: list = []        # 7-Zip, para cerrarlo si se detiene

    def ejecutar(self):
        try:
            r = quipux.procesar(self.opciones, avance=self.avance.emit, cancelado=self.parar.is_set,
                                proceso_7zip=self.procesos)
            self.terminado.emit(r)
        except quipux.Cancelado:
            self.fallo.emit("")
        except quipux.ErrorQuipux as e:
            self.fallo.emit(str(e))
        except MemoryError:
            self.fallo.emit("La computadora se quedó sin memoria. Cierre otros programas e intente de nuevo.")
        except OSError as e:
            if getattr(e, "errno", None) == 28:
                self.fallo.emit("No hay espacio suficiente en el disco. Libere espacio e intente de nuevo.")
            else:
                self.fallo.emit(f"No se pudo leer o escribir un archivo: {getattr(e, 'filename', '') or e}")
        except Exception as e:  # noqa: BLE001 - se muestra al usuario
            self.fallo.emit(f"Error inesperado: {type(e).__name__}: {e}")

    def detener(self):
        self.parar.set()
        from utilidades import cierre
        for p in self.procesos:
            try:
                if p.poll() is None:
                    cierre.terminar_arbol(p.pid)
            except Exception:  # noqa: BLE001
                pass


class PantallaQuipux(QWidget):
    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.hilo: QThread | None = None
        self.trabajo: _Trabajo | None = None
        self.ultimo: dict | None = None
        v = QVBoxLayout(self)
        titulo = QLabel("Partes para Quipux")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        ayuda = QLabel(
            "Quipux acepta archivos de hasta 10 MB. Elija la carpeta de entrega (o un RAR o ZIP) y pulse "
            "«Comprimir y dividir»: salen partes de menos de 10 MB en una carpeta nueva. Los originales "
            "no se tocan.")
        ayuda.setToolTip("Los PDF se ordenan, se pasan a blanco y negro para que pesen menos y se unen "
                         "en partes de máximo 9,5 MB, sin cortar ningún documento salvo que uno solo pase "
                         "del límite.")
        ayuda.setWordWrap(True)
        v.addWidget(ayuda)

        g = QGridLayout()
        g.addWidget(QLabel("Respaldos:"), 0, 0)
        self.e_entrada = QLineEdit()
        self.e_entrada.setPlaceholderText("Arrastre aquí el RAR, ZIP o la carpeta con los PDF")
        self.e_entrada.textChanged.connect(self._alCambiarEntrada)
        g.addWidget(self.e_entrada, 0, 1)
        fila = QHBoxLayout()
        b = QPushButton("Elegir RAR o ZIP…")
        b.clicked.connect(self._elegirComprimido)
        fila.addWidget(b)
        b = QPushButton("Elegir carpeta…")
        b.clicked.connect(self._elegirCarpeta)
        fila.addWidget(b)
        g.addLayout(fila, 0, 2)

        g.addWidget(QLabel("Nombre:"), 1, 0)
        self.e_nombre = QLineEdit()
        self.e_nombre.setPlaceholderText("ej. 179-GPI-PS-2020")
        self.e_nombre.textChanged.connect(self._mostrarEjemplo)
        g.addWidget(self.e_nombre, 1, 1)
        self.lbl_ejemplo = QLabel("")
        self.lbl_ejemplo.setStyleSheet("color:#555")
        g.addWidget(self.lbl_ejemplo, 1, 2)

        g.addWidget(QLabel("Orden:"), 2, 0)
        fila = QHBoxLayout()
        self.r_nombre = QRadioButton("Por nombre (fecha AAAA-MM-DD al inicio)")
        self.r_txt = QRadioButton("Según un .txt (un archivo por línea):")
        grupo = QButtonGroup(self)
        grupo.addButton(self.r_nombre)
        grupo.addButton(self.r_txt)
        self.r_nombre.setChecked(True)
        fila.addWidget(self.r_nombre)
        fila.addSpacing(12)
        fila.addWidget(self.r_txt)
        self.e_txt = QLineEdit()
        self.e_txt.setPlaceholderText("orden del expediente.txt")
        self.e_txt.textChanged.connect(lambda t: t and self.r_txt.setChecked(True))
        fila.addWidget(self.e_txt, 1)
        g.addLayout(fila, 2, 1)
        b = QPushButton("Elegir .txt…")
        b.clicked.connect(self._elegirTxt)
        g.addWidget(b, 2, 2)

        g.addWidget(QLabel("Opciones:"), 3, 0)
        fila = QHBoxLayout()
        self.c_color = QCheckBox("Dejar a color (pesa más; use solo si hace falta)")
        fila.addWidget(self.c_color)
        fila.addSpacing(20)
        fila.addWidget(QLabel("Máximo por parte:"))
        self.s_limite = QDoubleSpinBox()
        self.s_limite.setRange(1.0, 9.9)
        self.s_limite.setSingleStep(0.5)
        self.s_limite.setDecimals(1)
        self.s_limite.setSuffix(" MB")
        self.s_limite.setValue(quipux.LIMITE_MB)
        fila.addWidget(self.s_limite)
        fila.addStretch()
        g.addLayout(fila, 3, 1)

        g.addWidget(QLabel("Guardar en:"), 4, 0)
        self.e_salida = QLineEdit()
        self.e_salida.setPlaceholderText("(vacío = en la misma carpeta donde está el RAR o la carpeta elegida)")
        g.addWidget(self.e_salida, 4, 1)
        b = QPushButton("Elegir…")
        b.clicked.connect(self._elegirSalida)
        g.addWidget(b, 4, 2)
        g.setColumnStretch(1, 1)
        v.addLayout(g)

        fila = QHBoxLayout()
        self.lbl = QLabel("")
        self.lbl.setWordWrap(True)
        self.lbl.setObjectName("resumen")
        fila.addWidget(self.lbl, 1)
        self.b_detener = _boton("Detener")
        self.b_detener.setEnabled(False)
        self.b_detener.clicked.connect(self._detener)
        self.b_iniciar = _boton("Comprimir y dividir", principal=True)
        self.b_iniciar.setMinimumWidth(200)
        self.b_iniciar.clicked.connect(self._iniciar)
        fila.addWidget(self.b_detener)
        fila.addWidget(self.b_iniciar)
        v.addLayout(fila)
        self.barra = QProgressBar()
        self.barra.setRange(0, 100)
        self.barra.setFormat("%p %")
        self.barra.setVisible(False)
        v.addWidget(self.barra)

        self.tabla = QTableWidget(0, 5)
        self.tabla.setHorizontalHeaderLabels(["Parte", "Archivo", "Documentos", "Páginas", "Peso"])
        h = self.tabla.horizontalHeader()
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        h.setSectionResizeMode(2, QHeaderView.Stretch)
        self.tabla.setColumnWidth(0, 55)
        self.tabla.setColumnWidth(3, 70)
        self.tabla.setColumnWidth(4, 90)
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setWordWrap(True)
        v.addWidget(self.tabla, 1)

        fila = QHBoxLayout()
        fila.addStretch()
        self.b_carpeta = _boton("Abrir carpeta de salida")
        self.b_control = _boton("Abrir control (Excel)")
        for x in (self.b_carpeta, self.b_control):
            x.setEnabled(False)
            fila.addWidget(x)
        self.b_carpeta.clicked.connect(lambda: self.ultimo and self._abrir(self.ultimo["carpeta"]))
        self.b_control.clicked.connect(lambda: self.ultimo and self._abrir(self.ultimo["control_xlsx"]))
        v.addLayout(fila)

        prefs = leer_json(PREFS)
        self.c_color.setChecked(bool(prefs.get("color", False)))
        try:
            self.s_limite.setValue(float(prefs.get("limite_mb", quipux.LIMITE_MB)))
        except (TypeError, ValueError):
            pass
        self.e_salida.setText(prefs.get("carpeta_salida", ""))
        self._mostrarEjemplo()

    # ------------------------------------------------------------------ elegir
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            r = u.toLocalFile()
            if r.lower().endswith(".txt"):
                self.e_txt.setText(r)
            elif r:
                self.e_entrada.setText(r)
        e.acceptProposedAction()

    def _inicio(self) -> str:
        t = self.e_entrada.text().strip()
        return str(Path(t).parent) if t else ""

    def _elegirComprimido(self):
        r, _ = QFileDialog.getOpenFileName(self, "RAR o ZIP con los PDF de respaldo", self._inicio(),
                                           "Comprimidos (*.rar *.zip *.7z);;Todos (*.*)")
        if r:
            self.e_entrada.setText(r)

    def _elegirCarpeta(self):
        r = QFileDialog.getExistingDirectory(self, "Carpeta con los PDF de respaldo", self._inicio())
        if r:
            self.e_entrada.setText(r)

    def _elegirTxt(self):
        r, _ = QFileDialog.getOpenFileName(self, "Orden del expediente (.txt)", self._inicio(), "Texto (*.txt)")
        if r:
            self.e_txt.setText(r)
            self.r_txt.setChecked(True)

    def _elegirSalida(self):
        r = QFileDialog.getExistingDirectory(self, "Dónde guardar la carpeta con las partes", self._inicio())
        if r:
            self.e_salida.setText(r)

    def _alCambiarEntrada(self, texto: str):
        p = Path(texto.strip()) if texto.strip() else None
        if p is not None:
            stem = p.stem if p.suffix.lower() in quipux.COMPRIMIDOS else p.name
            self.e_nombre.setText(quipux.nombre_seguro(stem.replace(".part1", "")))
        self._mostrarEjemplo()

    def _mostrarEjemplo(self):
        n = quipux.nombre_seguro(self.e_nombre.text()) if self.e_nombre.text().strip() else "NOMBRE"
        self.lbl_ejemplo.setText(f"→ {n}_ANEXO_parte_1_de_N.pdf")

    # ------------------------------------------------------------------ trabajar
    @staticmethod
    def _abrir(ruta):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def usarConvenio(self, carpeta: str, estado=None, forzar: bool = False):
        """Convenio elegido en Inicio: su carpeta de entrega y su número como nombre."""
        ponerTexto(self.e_entrada, rutaPaso(estado, "entrega"), forzar)
        ponerTexto(self.e_nombre, getattr(estado, "numero", "") or "", forzar)

    def ocupado(self) -> bool:
        return self.hilo is not None and self.hilo.isRunning()

    def detener_y_esperar(self, ms: int = 60000) -> None:
        """Al cerrar la ventana: para el trabajo, cierra 7-Zip y espera que se suelten los archivos."""
        if self.trabajo:
            self.trabajo.detener()
        if self.hilo:
            self.hilo.quit()
            self.hilo.wait(ms)

    def _iniciar(self):
        entrada = self.e_entrada.text().strip().strip('"')
        if not entrada:
            QMessageBox.information(self, "Falta el respaldo", "Elija el RAR, ZIP o la carpeta con los PDF.")
            return
        if not Path(entrada).exists():
            QMessageBox.warning(self, "No se encontró", f"No existe:\n{entrada}")
            return
        txt = self.e_txt.text().strip().strip('"') if self.r_txt.isChecked() else ""
        if self.r_txt.isChecked() and not (txt and Path(txt).is_file()):
            QMessageBox.information(self, "Falta el .txt", "Elija el .txt con el orden, o marque «Por nombre».")
            return
        salida = self.e_salida.text().strip().strip('"')
        guardar_json(PREFS, {"color": self.c_color.isChecked(), "limite_mb": self.s_limite.value(),
                             "carpeta_salida": salida})
        op = quipux.Opciones(entrada=entrada, nombre=self.e_nombre.text().strip(), orden_txt=txt,
                             color=self.c_color.isChecked(), limite_mb=round(self.s_limite.value(), 1),
                             carpeta_salida=salida)
        self.b_iniciar.setEnabled(False)
        self.b_detener.setEnabled(True)
        self.b_carpeta.setEnabled(False)
        self.b_control.setEnabled(False)
        self.tabla.setRowCount(0)
        self.barra.setValue(0)
        self.barra.setVisible(True)
        self.lbl.setText("Empezando…")
        self.desde_carpeta = Path(entrada).is_dir()
        self.hilo = QThread(self)
        self.trabajo = _Trabajo(op)
        self.trabajo.moveToThread(self.hilo)
        self.hilo.started.connect(self.trabajo.ejecutar)
        self.trabajo.avance.connect(self._alAvanzar)
        self.trabajo.terminado.connect(self._alTerminar)
        self.trabajo.fallo.connect(self._alFallar)
        self.trabajo.terminado.connect(self.hilo.quit)
        self.trabajo.fallo.connect(self.hilo.quit)
        self.hilo.finished.connect(self.trabajo.deleteLater)
        self.hilo.start()

    def _alAvanzar(self, fase: str, hecho: int, total: int, texto: str):
        a, b = TRAMOS.get(fase, (0, 100))
        if self.desde_carpeta and fase == "comprimir":
            a = 0
        self.barra.setValue(int(a + (b - a) * min(hecho, total) / max(total, 1)))
        self.lbl.setText(texto)

    def _detener(self):
        if self.trabajo:
            self.trabajo.detener()
            self.b_detener.setEnabled(False)
            self.lbl.setText("Deteniendo…")

    def _fin(self):
        self.b_iniciar.setEnabled(True)
        self.b_detener.setEnabled(False)
        self.barra.setVisible(False)

    def _alFallar(self, msg: str):
        self._fin()
        if not msg:
            self.lbl.setText("Detenido. No se creó nada y los originales están intactos.")
            return
        self.lbl.setText("No se pudo terminar: " + msg)
        QMessageBox.warning(self, "No se pudo comprimir", msg)

    def _alTerminar(self, r: dict):
        self._fin()
        self.ultimo = r
        partes = r["partes"]
        for i, p in enumerate(partes, 1):
            fila = self.tabla.rowCount()
            self.tabla.insertRow(fila)
            nombres = [Path(r["buenos"][t.doc].nombre).name for t in p["trozos"]]
            paginas = sum(t.hasta - t.desde + 1 for t in p["trozos"])
            valores = [str(i), p["nombre"], f"{len(nombres)}: " + "; ".join(nombres), str(paginas), _mb(p["peso"])]
            for col, val in enumerate(valores):
                it = QTableWidgetItem(val)
                it.setToolTip("\n".join(nombres) if col == 2 else val)
                if col in (0, 3, 4):
                    it.setTextAlignment(Qt.AlignCenter)
                self.tabla.setItem(fila, col, it)
        reduccion = 100 - round(100 * r["peso_final"] / max(r["peso_original"], 1))
        texto = (f"Listo: {len(partes)} parte(s) en «{r['carpeta'].name}». De {_mb(r['peso_original'])} "
                 f"a {_mb(r['peso_final'])} (−{max(reduccion, 0)} %). El control está en «{r['control_xlsx'].name}»."
                 + (f" Índice con enlaces: «{r['indice_pdf'].name}» (clic y se abre la parte en la hoja "
                    "del documento)." if r.get("indice_pdf") else ""))
        if r["avisos"]:
            texto += " Hay avisos: revise la hoja «Avisos» del control."
        self.lbl.setText(texto)
        self.b_carpeta.setEnabled(True)
        self.b_control.setEnabled(True)
        self._abrir(r["carpeta"])
        if r["errores"]:
            QMessageBox.warning(
                self, "Algunos PDF no se incluyeron",
                "Estos PDF NO están en las partes:\n\n" + "\n".join(f"• {e}" for e in r["errores"])
                + "\n\nEl resto se comprimió y dividió bien. Arregle esos PDF y súbalos aparte o vuelva a armar.")
        elif r["avisos"]:
            QMessageBox.information(self, "Listo, con avisos", "\n\n".join(r["avisos"][:8]))
