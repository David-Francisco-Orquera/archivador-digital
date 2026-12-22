"""Piezas visuales de la ventana principal guiada (sin lógica): tarjetas de archivo, accesos grandes y estilos.
Los colores salen del tema elegido (claro u oscuro): ver poner_tema() y estilo()."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QSizePolicy, QVBoxLayout

from piezas.tema_qt import COLORES

# colores del tema en uso (los cambia poner_tema); las piezas los leen al pintarse
C = dict(COLORES["claro"])


def poner_tema(nombre: str) -> dict:
    C.clear()
    C.update(COLORES.get(nombre, COLORES["claro"]))
    return C


def estilo() -> str:
    """Hoja de estilo de la página guiada con los colores del tema en uso (claro u oscuro)."""
    return f"""
QWidget#pagina {{ background: {C['fondo']}; }}
QWidget#pagina QLabel {{ color: {C['texto']}; }}
QLabel#titulo {{ font-size: 24px; font-weight: 700; }}
QLabel#subtitulo, QLabel#paso_ayuda, QLabel#t_que, QLabel#acc_d {{ color: {C['texto2']}; }}
QLabel#subtitulo {{ font-size: 14px; }}
QLabel#paso {{ font-size: 17px; font-weight: 700; margin-top: 8px; }}
QLabel#paso_ayuda {{ font-size: 13px; }}
QLabel#siguiente {{ background: {C['acento_suave']}; color: {C['acento']}; border-radius: 10px; padding: 10px 14px;
    font-size: 14px; font-weight: 700; }}
QPushButton#acceso:disabled {{ background: {C['fondo']}; }}
QLabel#t_opcional {{ color: {C['texto3']}; font-size: 12px; }}
QFrame#tarjeta, QFrame#resumen, QFrame#fuentes {{ background: {C['tarjeta']}; border: 1px solid {C['borde']};
    border-radius: 14px; }}
QFrame#tarjeta[lista="true"] {{ border: 2px solid {C['ok']}; }}
QFrame#tarjeta[arrastre="true"] {{ border: 2px dashed {C['acento']}; background: {C['acento_suave']}; }}
QLabel#numero {{ background: {C['acento_suave']}; color: {C['acento']}; border-radius: 16px; font-weight: 700;
    font-size: 15px; min-width: 32px; max-width: 32px; min-height: 32px; max-height: 32px;
    qproperty-alignment: AlignCenter; }}
QLabel#numero[lista="true"] {{ background: {C['ok']}; color: {C['sobre_acento']}; }}
QLabel#t_titulo {{ font-size: 15px; font-weight: 700; }}
QLabel#t_que {{ font-size: 13px; }}
QLabel#t_estado {{ font-size: 13px; font-weight: 600; }}
QPushButton#secundario {{ background: {C['tarjeta']}; color: {C['texto']}; border: 1px solid {C['borde2']};
    border-radius: 9px; padding: 7px 14px; font-size: 13px; }}
QPushButton#secundario:hover {{ border-color: {C['acento']}; color: {C['acento']}; }}
QPushButton#secundario:disabled {{ color: {C['desactivado']}; border-color: {C['borde']}; }}
QPushButton#grande {{ background: {C['acento']}; color: {C['sobre_acento']}; border: 0; border-radius: 14px;
    padding: 16px 30px; font-size: 19px; font-weight: 700; }}
QPushButton#grande:hover {{ background: {C['acento_osc']}; }}
QPushButton#grande:disabled {{ background: {C['borde2']}; color: {C['texto3']}; }}
QLabel#resumen_txt {{ font-size: 15px; }}
QLabel#fuentes_txt {{ font-size: 13px; color: {C['texto2']}; }}
QPushButton#acceso {{ background: {C['tarjeta']}; border: 1px solid {C['borde']}; border-radius: 14px;
    padding: 14px; text-align: left; }}
QPushButton#acceso:hover {{ border: 2px solid {C['acento']}; padding: 13px; }}
QLabel#acc_i {{ font-size: 26px; color: {C['acento']}; background: transparent; }}
QLabel#acc_t {{ font-size: 15px; font-weight: 700; color: {C['texto']}; background: transparent; }}
QLabel#acc_d {{ font-size: 12.5px; background: transparent; }}
QPushButton#enlace {{ background: transparent; border: 0; color: {C['acento']}; font-size: 13px;
    text-decoration: underline; }}
QPushButton#tema {{ background: {C['tarjeta']}; color: {C['texto']}; border: 1px solid {C['borde2']};
    border-radius: 9px; padding: 6px 12px; font-size: 13px; }}
QPushButton#tema:hover {{ border-color: {C['acento']}; }}
QLabel#estado_abajo {{ font-size: 13px; }}
QScrollArea {{ background: {C['fondo']}; border: 0; }}
"""


def span(texto: str, clave: str) -> str:
    """Texto de color (para etiquetas con formato) con un color del tema en uso."""
    return f"<span style='color:{C[clave]}'>{texto}</span>"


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
        t = QLabel(titulo)
        t.setObjectName("t_titulo")
        fila_t = QHBoxLayout()
        fila_t.setSpacing(6)
        fila_t.addWidget(t)
        if opcional:
            op = QLabel("(opcional)")
            op.setObjectName("t_opcional")
            fila_t.addWidget(op)
        fila_t.addStretch(1)
        q = QLabel(que_es)
        q.setObjectName("t_que")
        q.setWordWrap(True)
        self.estado = QLabel()
        self.estado.setObjectName("t_estado")
        self.estado.setWordWrap(True)
        texto.addLayout(fila_t)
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
        self._ultimo = (False, "")
        self.poner(False, "")

    def repintar(self) -> None:
        """Vuelve a pintar el estado con los colores del tema nuevo."""
        self.poner(*self._ultimo)

    def agregar_boton(self, texto: str) -> QPushButton:
        b = QPushButton(texto)
        b.setObjectName("secundario")
        b.setCursor(Qt.PointingHandCursor)
        self.botones.insertWidget(self.botones.count() - 1, b)
        return b

    def poner(self, listo: bool, texto: str) -> None:
        """listo=True: borde verde y ✓; si no, «Falta elegir» u «Opcional»."""
        self._ultimo = (listo, texto)
        if listo:
            self.estado.setText(span(f"✓ {texto}", "ok"))
        elif texto:
            self.estado.setText(span(texto, "aviso"))
        else:
            self.estado.setText(span("No es obligatorio" if self.opcional else "Falta elegir este archivo", "texto3"))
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
    ic.setObjectName("acc_i")
    caja = QVBoxLayout()
    caja.setSpacing(2)
    t = QLabel(titulo)
    t.setObjectName("acc_t")
    d = QLabel(que_hace)
    d.setObjectName("acc_d")
    d.setWordWrap(True)
    for w in (ic, t, d):
        w.setAttribute(Qt.WA_TransparentForMouseEvents)
    caja.addWidget(t)
    caja.addWidget(d)
    lo.addWidget(ic)
    lo.addLayout(caja, 1)
    return b


def etiqueta(texto: str, nombre: str, envolver: bool = True) -> QLabel:
    lb = QLabel(texto)
    lb.setObjectName(nombre)
    lb.setWordWrap(envolver)
    lb.setTextFormat(Qt.RichText)
    return lb
