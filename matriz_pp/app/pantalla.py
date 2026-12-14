"""Piezas visuales de la ventana principal guiada (sin lógica): tarjetas de archivo, accesos grandes y estilos.
Todo con colores fijos (fondo claro) para que se lea igual con el tema claro u oscuro de Windows."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QSizePolicy, QVBoxLayout

AZUL, AZUL_OSC, VERDE, VERDE_SUAVE, GRIS, NARANJA = "#2563eb", "#1d4ed8", "#15803d", "#e7f6ec", "#64748b", "#b45309"

ESTILO = f"""
QWidget#pagina {{ background: #f4f6f9; }}
QWidget#pagina QLabel {{ color: #1c2333; }}
QLabel#titulo {{ font-size: 24px; font-weight: 700; }}
QLabel#subtitulo {{ font-size: 14px; color: #5b6578; }}
QLabel#paso {{ font-size: 17px; font-weight: 700; color: #1c2333; margin-top: 8px; }}
QLabel#paso_ayuda {{ font-size: 13px; color: #5b6578; }}
QFrame#tarjeta {{ background: #ffffff; border: 1px solid #e3e7ee; border-radius: 14px; }}
QFrame#tarjeta[lista="true"] {{ border: 2px solid #16a34a; }}
QFrame#tarjeta[arrastre="true"] {{ border: 2px dashed {AZUL}; background: #f0f5ff; }}
QLabel#numero {{ background: #e8f0fe; color: {AZUL}; border-radius: 16px; font-weight: 700; font-size: 15px;
                min-width: 32px; max-width: 32px; min-height: 32px; max-height: 32px; qproperty-alignment: AlignCenter; }}
QLabel#numero[lista="true"] {{ background: #16a34a; color: white; }}
QLabel#t_titulo {{ font-size: 15px; font-weight: 700; }}
QLabel#t_que {{ font-size: 13px; color: #5b6578; }}
QLabel#t_estado {{ font-size: 13px; font-weight: 600; }}
QPushButton#secundario {{ background: #ffffff; color: #1c2333; border: 1px solid #cfd6e1; border-radius: 9px;
                         padding: 7px 14px; font-size: 13px; }}
QPushButton#secundario:hover {{ border-color: {AZUL}; color: {AZUL}; }}
QPushButton#secundario:disabled {{ color: #a3acbb; border-color: #e3e7ee; }}
QPushButton#grande {{ background: {AZUL}; color: white; border: 0; border-radius: 14px; padding: 16px 30px;
                     font-size: 19px; font-weight: 700; }}
QPushButton#grande:hover {{ background: {AZUL_OSC}; }}
QPushButton#grande:disabled {{ background: #a9c1f5; }}
QFrame#resumen {{ background: #ffffff; border: 1px solid #e3e7ee; border-radius: 14px; }}
QLabel#resumen_txt {{ font-size: 15px; line-height: 150%; }}
QPushButton#acceso {{ background: #ffffff; border: 1px solid #e3e7ee; border-radius: 14px; padding: 14px; text-align: left;
                     font-size: 13px; color: #5b6578; }}
QPushButton#acceso:hover {{ border: 2px solid {AZUL}; padding: 13px; }}
QPushButton#acceso:disabled {{ color: #c0c6d0; }}
QPushButton#enlace {{ background: transparent; border: 0; color: {AZUL}; font-size: 13px; text-decoration: underline; }}
QLabel#estado_abajo {{ font-size: 13px; color: #1c2333; }}
"""


class TarjetaArchivo(QFrame):
    """Un paso de «Sus archivos»: número, qué es, estado (✓ / falta / opcional) y su botón.
    Acepta arrastrar y soltar archivos encima."""
    soltados = Signal(list)

    def __init__(self, numero: int, titulo: str, que_es: str, texto_boton: str, extensiones=(".xlsx", ".xlsm"),
                 opcional: bool = False):
        super().__init__()
        self.setObjectName("tarjeta")
        self.opcional, self.extensiones = opcional, tuple(extensiones)
        self.setAcceptDrops(True)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        lo = QHBoxLayout(self)
        lo.setContentsMargins(16, 14, 16, 14)
        lo.setSpacing(14)
        self.numero = QLabel(str(numero))
        self.numero.setObjectName("numero")
        lo.addWidget(self.numero, 0, Qt.AlignTop)
        texto = QVBoxLayout()
        texto.setSpacing(3)
        t = QLabel(titulo + ("  <span style='color:#8a93a5;font-weight:400;font-size:12px'>(opcional)</span>"
                             if opcional else ""))
        t.setObjectName("t_titulo")
        t.setTextFormat(Qt.RichText)
        q = QLabel(que_es)
        q.setObjectName("t_que")
        q.setWordWrap(True)
        self.estado = QLabel()
        self.estado.setObjectName("t_estado")
        self.estado.setWordWrap(True)
        texto.addWidget(t)
        texto.addWidget(q)
        texto.addWidget(self.estado)
        lo.addLayout(texto, 1)
        self.botones = QVBoxLayout()
        self.boton = QPushButton(texto_boton)
        self.boton.setObjectName("secundario")
        self.boton.setCursor(Qt.PointingHandCursor)
        self.botones.addWidget(self.boton)
        self.botones.addStretch(1)
        lo.addLayout(self.botones)
        self.poner(False, "")

    def agregar_boton(self, texto: str) -> QPushButton:
        b = QPushButton(texto)
        b.setObjectName("secundario")
        b.setCursor(Qt.PointingHandCursor)
        self.botones.insertWidget(self.botones.count() - 1, b)
        return b

    def poner(self, listo: bool, texto: str) -> None:
        """listo=True: borde verde y ✓; si no, «Falta elegir» u «Opcional»."""
        if listo:
            self.estado.setText(f"<span style='color:{VERDE}'>✓ {texto}</span>")
        elif texto:
            self.estado.setText(f"<span style='color:{NARANJA}'>{texto}</span>")
        else:
            self.estado.setText(f"<span style='color:{GRIS}'>"
                                + ("No es obligatorio" if self.opcional else "Falta elegir este archivo") + "</span>")
        self.estado.setTextFormat(Qt.RichText)
        for w in (self, self.numero):
            w.setProperty("lista", "true" if listo else "false")
            w.style().unpolish(w)
            w.style().polish(w)

    # arrastrar y soltar
    def _archivos(self, e) -> list[str]:
        if not e.mimeData().hasUrls():
            return []
        return [u.toLocalFile() for u in e.mimeData().urls()
                if u.isLocalFile() and Path(u.toLocalFile()).suffix.lower() in self.extensiones]

    def _marcar(self, si: bool):
        self.setProperty("arrastre", "true" if si else "false")
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, e):  # noqa: N802
        if self._archivos(e):
            e.acceptProposedAction()
            self._marcar(True)

    def dragLeaveEvent(self, e):  # noqa: N802
        self._marcar(False)

    def dropEvent(self, e):  # noqa: N802
        self._marcar(False)
        archivos = self._archivos(e)
        if archivos:
            self.soltados.emit(archivos)


def acceso(icono: str, titulo: str, que_hace: str) -> QPushButton:
    """Botón grande con icono, título en negrita y una línea que dice qué hace."""
    b = QPushButton()
    b.setObjectName("acceso")
    b.setCursor(Qt.PointingHandCursor)
    b.setMinimumHeight(84)
    b.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    lo = QHBoxLayout(b)
    lo.setContentsMargins(14, 10, 14, 10)
    ic = QLabel(icono)
    ic.setStyleSheet(f"font-size: 26px; color: {AZUL}; background: transparent;")
    txt = QLabel(f"<b style='font-size:15px;color:#1c2333'>{titulo}</b><br>"
                 f"<span style='font-size:12.5px;color:#5b6578'>{que_hace}</span>")
    txt.setTextFormat(Qt.RichText)
    txt.setWordWrap(True)
    txt.setStyleSheet("background: transparent;")
    for w in (ic, txt):
        w.setAttribute(Qt.WA_TransparentForMouseEvents)
    lo.addWidget(ic)
    lo.addWidget(txt, 1)
    return b


def etiqueta(texto: str, nombre: str, envolver: bool = True) -> QLabel:
    lb = QLabel(texto)
    lb.setObjectName(nombre)
    lb.setWordWrap(envolver)
    lb.setTextFormat(Qt.RichText)
    return lb
