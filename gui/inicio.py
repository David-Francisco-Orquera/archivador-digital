"""Pantalla Inicio: elegir el convenio UNA vez y ver qué falta (pedido de David 2026-12-07).

- El convenio elegido se recuerda (datos\\inicio.json) y las demás pantallas lo usan para
  llenar solas sus carpetas.
- Tablero: los pasos del cierre en orden (Preparar → Analizar → Entregar), cuáles ya están
  hechos según los archivos de la carpeta, y un botón grande con el SIGUIENTE paso.
- Cada paso dice para qué sirve, qué necesita y qué deja: así no hay que acordarse.
"""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (QComboBox, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLabel,
                               QPushButton, QScrollArea, QVBoxLayout, QWidget)

from gui.herramientas_comun import guardar_json, leer_json
from salida.estado_convenio import EstadoConvenio, Paso, estadoConvenio

PREFS = "inicio.json"
MAX_RECIENTES = 8
ETAPAS = (("PREPARAR", "1. Preparar la carpeta"), ("ANALIZAR", "2. Analizar e informe de cierre"),
          ("ENTREGAR", "3. Entregar los respaldos"))

GUIA = ("<b>Cómo se usa:</b> 1) elija aquí la carpeta del convenio; 2) pulse <b>Siguiente paso</b>; "
        "3) cada pantalla ya trae las carpetas del convenio llenas: revise y pulse el botón azul. "
        "Al volver aquí verá qué quedó hecho. Pase el mouse sobre cada paso para ver qué necesita "
        "y qué deja.")


class PantallaInicio(QWidget):
    irA = Signal(str)                 # clave de la pantalla
    convenioCambiado = Signal(str)    # carpeta del convenio

    def __init__(self):
        super().__init__()
        self.estado: EstadoConvenio | None = None
        v = QVBoxLayout(self)
        titulo = QLabel("Inicio: ¿con qué convenio trabaja?")
        titulo.setObjectName("titulo")
        v.addWidget(titulo)
        guia = QLabel(GUIA)
        guia.setWordWrap(True)
        guia.setObjectName("ayuda_inicio")
        v.addWidget(guia)

        fila = QHBoxLayout()
        fila.addWidget(QLabel("Carpeta del convenio:"))
        self.c_conv = QComboBox()
        self.c_conv.setEditable(False)
        self.c_conv.setMinimumWidth(380)
        self.c_conv.activated.connect(lambda i: self.elegir(self.c_conv.itemData(i), avisar=True))
        fila.addWidget(self.c_conv, 1)
        b = QPushButton("Elegir carpeta…")
        b.setMinimumHeight(34)
        b.clicked.connect(self._elegir)
        fila.addWidget(b)
        b2 = QPushButton("Actualizar")
        b2.setMinimumHeight(34)
        b2.setToolTip("Vuelve a mirar la carpeta (después de trabajar en otra pantalla)")
        b2.clicked.connect(lambda: self.refrescar())
        fila.addWidget(b2)
        v.addLayout(fila)

        self.lbl_resumen = QLabel("")
        self.lbl_resumen.setObjectName("resumen")
        self.lbl_resumen.setWordWrap(True)
        v.addWidget(self.lbl_resumen)

        # --- siguiente paso
        self.marco_sig = QFrame()
        self.marco_sig.setObjectName("siguiente")
        self.marco_sig.setStyleSheet("#siguiente { background:#E3F2FD; border:1px solid #90CAF9;"
                                     " border-radius:6px; }")
        hs = QHBoxLayout(self.marco_sig)
        self.lbl_sig = QLabel("")
        self.lbl_sig.setWordWrap(True)
        hs.addWidget(self.lbl_sig, 1)
        self.b_sig = QPushButton("Siguiente paso →")
        self.b_sig.setObjectName("principal")
        self.b_sig.setMinimumHeight(44)
        self.b_sig.setMinimumWidth(200)
        self.b_sig.clicked.connect(self._irSiguiente)
        hs.addWidget(self.b_sig)
        v.addWidget(self.marco_sig)

        # --- tablero por etapas
        self.tablero = QWidget()
        self.rejilla = QGridLayout(self.tablero)
        self.rejilla.setColumnStretch(1, 1)
        marco = QScrollArea()
        marco.setWidget(self.tablero)
        marco.setWidgetResizable(True)
        marco.setFrameShape(QScrollArea.NoFrame)
        v.addWidget(marco, 1)

        prefs = leer_json(PREFS)
        self._llenarRecientes(prefs.get("recientes", []))
        actual = prefs.get("actual", "")
        if actual and Path(actual).is_dir():
            self.elegir(actual, avisar=False)
        else:
            self._pintar()

    # ------------------------------------------------------------------ convenio
    def carpeta(self) -> str:
        return str(self.estado.carpeta) if self.estado else ""

    def _llenarRecientes(self, recientes: list[str]):
        self.c_conv.blockSignals(True)
        self.c_conv.clear()
        for r in recientes:
            self.c_conv.addItem(Path(r).name + "   —   " + str(Path(r).parent), r)
        self.c_conv.blockSignals(False)

    def _elegir(self):
        inicio = self.carpeta() and str(Path(self.carpeta()).parent)
        r = QFileDialog.getExistingDirectory(self, "Elija la carpeta del convenio", inicio or str(Path.home()))
        if r:
            self.elegir(r, avisar=True)

    def elegir(self, carpeta: str | None, avisar: bool = True):
        if not carpeta:
            return
        carpeta = str(Path(carpeta))
        prefs = leer_json(PREFS)
        recientes = [carpeta] + [r for r in prefs.get("recientes", []) if r != carpeta and Path(r).is_dir()]
        recientes = recientes[:MAX_RECIENTES]
        guardar_json(PREFS, {"actual": carpeta, "recientes": recientes})
        self._llenarRecientes(recientes)
        self.c_conv.setCurrentIndex(0)
        self.refrescar(carpeta)
        if avisar:
            self.convenioCambiado.emit(carpeta)

    def refrescar(self, carpeta: str | None = None):
        c = carpeta or self.carpeta() or (self.c_conv.currentData() or "")
        self.estado = estadoConvenio(c) if c and Path(c).is_dir() else None
        self._pintar()

    # ------------------------------------------------------------------ dibujo
    def _limpiar(self):
        while self.rejilla.count():
            it = self.rejilla.takeAt(0)
            w = it.widget()
            if w:
                w.hide()
                w.setParent(None)
                w.deleteLater()

    def _pintar(self):
        self._limpiar()
        e = self.estado
        if e is None:
            self.lbl_resumen.setText("Elija la carpeta del convenio para empezar.")
            self.lbl_sig.setText("<b>Primero:</b> elija la carpeta del convenio arriba.")
            self.b_sig.setEnabled(False)
            from salida.estado_convenio import pasosBase
            pasos = pasosBase()
        else:
            nro = e.numero or "(sin número en el nombre de la carpeta)"
            self.lbl_resumen.setText(f"<b>Convenio {nro}</b> — {e.hechos} de {e.total} pasos hechos."
                                     "  <span style='color:#555'>(✓ = se encontró el archivo que deja ese paso)</span>")
            s = e.siguiente
            if s is None:
                self.lbl_sig.setText("<b>¡Todo listo!</b> Están todos los pasos del cierre.")
                self.b_sig.setEnabled(False)
            else:
                self.lbl_sig.setText(f"<b>Siguiente paso: {s.titulo}</b><br>{s.para_que}<br>"
                                     f"<span style='color:#555'>Necesita: {s.necesita}</span>")
                self.b_sig.setEnabled(True)
            pasos = e.pasos
        fila = 0
        for etapa, titulo in ETAPAS:
            cab = QLabel(titulo)
            cab.setStyleSheet("font-weight:bold; font-size:11pt; color:#0D47A1; padding-top:8px;")
            self.rejilla.addWidget(cab, fila, 0, 1, 4)
            fila += 1
            for p in [x for x in pasos if x.etapa == etapa]:
                self._filaPaso(p, fila, con_estado=e is not None)
                fila += 1
        self.rejilla.setRowStretch(fila, 1)

    def _filaPaso(self, p: Paso, fila: int, con_estado: bool):
        if not con_estado:
            marca, color = "○", "#9E9E9E"
        elif p.hecho:
            marca, color = "✓", "#2E7D32"
        else:
            marca, color = ("·" if p.opcional else "○"), ("#9E9E9E" if p.opcional else "#EF6C00")
        m = QLabel(marca)
        m.setStyleSheet(f"color:{color}; font-size:14pt; font-weight:bold;")
        m.setAlignment(Qt.AlignCenter)
        m.setFixedWidth(26)
        self.rejilla.addWidget(m, fila, 0)
        texto = f"<b>{p.titulo}</b>" + (" <span style='color:#777'>(opcional)</span>" if p.opcional else "")
        if con_estado:
            texto += f"<br><span style='color:#555'>{p.detalle if p.hecho else p.para_que}</span>"
        else:
            texto += f"<br><span style='color:#555'>{p.para_que}</span>"
        t = QLabel(texto)
        t.setWordWrap(True)
        t.setToolTip(f"Para qué: {p.para_que}\nNecesita: {p.necesita}\nDeja: {p.sale}")
        self.rejilla.addWidget(t, fila, 1)
        b = QPushButton("Ir →")
        b.setToolTip(f"Abrir la pantalla «{p.titulo}»")
        b.clicked.connect(lambda _=False, c=p.pantalla: self.irA.emit(c))
        self.rejilla.addWidget(b, fila, 2)
        if p.ruta:
            a = QPushButton("Abrir")
            a.setToolTip(p.ruta)
            a.clicked.connect(lambda _=False, r=p.ruta: QDesktopServices.openUrl(QUrl.fromLocalFile(r)))
            self.rejilla.addWidget(a, fila, 3)

    def _irSiguiente(self):
        if self.estado and self.estado.siguiente:
            self.irA.emit(self.estado.siguiente.pantalla)
