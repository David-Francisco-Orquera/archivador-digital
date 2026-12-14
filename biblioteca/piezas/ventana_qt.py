"""Ventana tipo de los programas de David (PySide6), con el trabajo pesado en segundo plano y el
cierre completo ya resuelto.

Origen: base_convenios/bc/ventana.py e invitaciones/inv/ventana.py (Lector QThread, closeEvent,
diagnostico, main con --diagnostico). Mejora: todo pasa por piezas.cierre y main() termina con
cierre.salida_final, así el .exe nunca queda en segundo plano.

Uso mínimo (ver plantilla_programa/app/ventana.py):
    from piezas import ventana_qt as vq

    class Ventana(vq.VentanaBase):
        def __init__(self):
            super().__init__("Generador de oficios", "1.0")
            ...  # armar botones; self.cuerpo es un QVBoxLayout listo
        def procesar(self):
            self.en_segundo_plano(trabajo, lista, al_terminar=self.mostrar)   # trabajo(t, lista)
        # dentro de trabajo: t.avisar(i, n, "archivo.pdf"); if t.parar: return

    def main(): return vq.arrancar(Ventana, diagnostico=mi_diagnostico, licencia=LIC, caducidad=CAD)
"""
from __future__ import annotations

import logging
import sys
import traceback

from PySide6.QtCore import QLocale, Qt, QThread, QTimer, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (QApplication, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMainWindow,
                               QMessageBox, QProgressBar, QPushButton, QVBoxLayout, QWidget)

from . import cierre, rutas

AMARILLO, AZUL, GRIS, VERDE, ROJO = (QColor("#FFF2CC"), QColor("#DDEBF7"), QColor("#F2F2F2"),
                                     QColor("#E2EFDA"), QColor("#F8CBAD"))
log = logging.getLogger("ventana")


class Trabajador(QThread):
    """Corre funcion(trabajador, *args) en otro hilo. La función llama a t.avisar(i, n, texto) y
    revisa t.parar en sus bucles para salir rápido si se cierra el programa."""
    progreso = Signal(int, int, str)
    listo = Signal(object)
    fallo = Signal(str)

    def __init__(self, funcion, *args, **kwargs):
        super().__init__()
        self.funcion, self.args, self.kwargs = funcion, args, kwargs
        self.parar = False
        cierre.registrar_hilo(self)

    def avisar(self, i: int, n: int, texto: str = "") -> None:
        self.progreso.emit(i, n, texto)

    def run(self):
        try:
            r = self.funcion(self, *self.args, **self.kwargs)
            if not self.parar:
                self.listo.emit(r)
        except Exception:  # noqa: BLE001
            log.exception("trabajo en segundo plano")
            self.fallo.emit(traceback.format_exc()[-1500:])


class VentanaBase(QMainWindow):
    def __init__(self, nombre: str, version: str, ancho: int = 1200, alto: int = 760):
        super().__init__()
        rutas.NOMBRE = nombre
        self.nombre, self.version = nombre, version
        self.setWindowTitle(f"{nombre} {version}")
        self.resize(ancho, alto)
        self.trabajadores: list[Trabajador] = []
        central = QWidget()
        self.setCentralWidget(central)
        self.cuerpo = QVBoxLayout(central)
        self.barra = QProgressBar()
        self.barra.setVisible(False)
        self.estado = QLabel("")
        abajo = QHBoxLayout()
        abajo.addWidget(self.estado, 1)
        abajo.addWidget(self.barra, 1)
        self._abajo = abajo

    def showEvent(self, e):  # la barra de progreso siempre al final
        if self._abajo is not None:
            self.cuerpo.addLayout(self._abajo)
            self._abajo = None
        super().showEvent(e)

    # --------------------------------------------------------------- ayudas
    def boton(self, texto: str, accion, fila: QHBoxLayout | None = None, tip: str = "") -> QPushButton:
        b = QPushButton(texto)
        b.clicked.connect(accion)
        if tip:
            b.setToolTip(tip)
        if fila is not None:
            fila.addWidget(b)
        return b

    def aviso(self, texto: str, titulo: str = "") -> None:
        QMessageBox.information(self, titulo or self.nombre, texto)

    def error(self, texto: str, titulo: str = "Error") -> None:
        QMessageBox.warning(self, titulo, texto)

    def pregunta(self, texto: str, titulo: str = "") -> bool:
        return QMessageBox.question(self, titulo or self.nombre, texto) == QMessageBox.StandardButton.Yes

    @staticmethod
    def abrir(ruta) -> None:
        """Abre un archivo o carpeta con el programa de Windows que corresponda."""
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(ruta)))

    def en_segundo_plano(self, funcion, *args, al_terminar=None, al_fallar=None, **kwargs) -> Trabajador:
        t = Trabajador(funcion, *args, **kwargs)
        self.trabajadores.append(t)
        self.barra.setVisible(True)
        self.barra.setValue(0)
        t.progreso.connect(self._progreso)
        t.listo.connect(lambda r: (self._fin(t), al_terminar and al_terminar(r)))
        t.fallo.connect(lambda m: (self._fin(t), (al_fallar or (lambda x: self.error(x)))(m)))
        t.start()
        return t

    def _progreso(self, i, n, texto):
        self.barra.setMaximum(max(1, n))
        self.barra.setValue(i)
        self.estado.setText(f"{i} de {n}  {texto}")

    def _fin(self, t):
        if t in self.trabajadores:
            self.trabajadores.remove(t)
        if not self.trabajadores:
            self.barra.setVisible(False)
            self.estado.setText("Listo.")

    def ocupado(self) -> bool:
        return any(t.isRunning() for t in self.trabajadores)

    def menu_ayuda(self, diagnostico=None) -> None:
        """Menú Ayuda: carpeta de trabajo, diagnóstico y buscar actualización (sin .bat ni consola)."""
        m = self.menuBar().addMenu("Ayuda")
        m.addAction("Abrir mi carpeta de trabajo", lambda: self.abrir(rutas.carpeta_trabajo()))
        if diagnostico is not None:
            def _diag():
                diagnostico(False)
            m.addAction("Diagnóstico (probar que todo funciona)", _diag)
        from . import actualizacion
        if actualizacion.configuracion():
            def _act():
                nueva = actualizacion.hay_version_nueva()
                if not nueva:
                    self.aviso(f"Tiene la última versión ({actualizacion.version_local() or self.version}),"
                               " o no hay internet.")
                elif self.pregunta(f"Hay una versión nueva ({nueva}).\nEl programa se cerrará y se abrirá"
                                   " actualizado. Sus datos no se tocan.\n\n¿Actualizar ahora?"):
                    self.guardar_estado()
                    actualizacion.lanzar()
            m.addAction("Buscar actualización", _act)

    # --------------------------------------------------------------- cierre de verdad
    def guardar_estado(self) -> None:
        """Cada programa guarda aquí lo suyo (se llama al cerrar)."""

    def closeEvent(self, e):
        if self.ocupado() and not self.pregunta("Todavía está trabajando. ¿Cerrar de todas formas?"):
            e.ignore()
            return
        try:
            self.guardar_estado()
        except Exception:  # noqa: BLE001
            log.exception("guardar estado")
        for t in self.trabajadores:
            t.parar = True
        cierre.cerrar_todo()
        super().closeEvent(e)
        QApplication.quit()


def pedir_clave_si_hace_falta(lic, padre=None) -> bool:
    """Si el periodo terminó, pide la clave hasta que la pongan bien o cancelen."""
    if lic is None or lic.estado()["activo"]:
        return True
    while True:
        clave, ok = QInputDialog.getText(padre, "Clave", "El periodo de uso terminó.\nEscriba la clave para seguir:",
                                         QLineEdit.EchoMode.Password)
        if not ok:
            return False
        if lic.desbloquear(clave):
            QMessageBox.information(padre, "Listo", f"Habilitado por {lic.dias} días más.")
            return True
        QMessageBox.warning(padre, "Clave", "La clave no es correcta.")


def revisar_caducidad(cad, padre=None) -> bool:
    """False si el programa ya caducó (después de mostrar el aviso). Mientras esté vigente no dice nada."""
    if cad is None:
        return True
    est = cad.estado()
    if not est["vigente"]:
        QMessageBox.critical(padre, "Programa vencido", cad.mensaje(est))
        return False
    return True


def _vigilar_caducidad(cad, ventana) -> None:
    """Si el programa queda abierto y pasa el último día, se cierra solo (revisa cada 30 min)."""
    if cad is None:
        return
    def _revisar():
        est = cad.estado()
        if not est["vigente"]:
            QMessageBox.critical(ventana, "Programa vencido", cad.mensaje(est))
            ventana.close()
    ventana._timer_caducidad = QTimer(ventana)
    ventana._timer_caducidad.timeout.connect(_revisar)
    ventana._timer_caducidad.start(30 * 60 * 1000)


def arrancar(clase_ventana, diagnostico=None, licencia=None, nombre: str | None = None, caducidad=None,
             actualizar: bool = True) -> int:
    """main() de todos los programas: --diagnostico [--silencioso], versión nueva al abrir, idioma español,
    estilo Fusion, errores en ventana y en el log, caducidad, licencia, y salida completa (sin procesos colgados).
    El diagnóstico (datos ficticios) corre aunque el programa haya caducado. Antes de la ventana,
    arranque_qt.preparar revisa que Qt y los archivos del programa estén completos (si no, ofrece reparar). Si hay versión nueva se
    actualiza ANTES de revisar la caducidad: así una versión vencida se cambia sola por la nueva."""
    if nombre:
        rutas.NOMBRE = nombre
    if "--diagnostico" in sys.argv and diagnostico is not None:
        cierre.salida_final(diagnostico("--silencioso" in sys.argv))
    log_ = rutas.configurar_log()
    if actualizar:
        from . import actualizacion
        try:
            if actualizacion.actualizar_al_abrir():
                cierre.salida_final(0)
        except Exception:  # noqa: BLE001 - nunca impedir que el programa abra
            log_.exception("buscar versión nueva al abrir")
    # rutas propias de Qt, archivos completos y plugin de ventanas: si algo falta, aviso en español y
    # opción de reparar (antes salía "no Qt platform plugin could be initialized", David 2026-12-14)
    from . import arranque_qt
    arranque_qt.preparar(rutas.NOMBRE)
    QLocale.setDefault(QLocale(QLocale.Language.Spanish, QLocale.Country.Ecuador))
    QApplication.setAttribute(Qt.ApplicationAttribute.AA_ShareOpenGLContexts, True)
    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    def _excepcion(tipo, valor, tb):
        texto = "".join(traceback.format_exception(tipo, valor, tb))
        log_.error(texto)
        QMessageBox.critical(None, "Error", texto[-2000:])
    sys.excepthook = _excepcion

    codigo = 1
    try:
        if not revisar_caducidad(caducidad):
            cierre.salida_final(0)
        if not pedir_clave_si_hace_falta(licencia):
            cierre.salida_final(0)
        w = clase_ventana()
        w.menu_ayuda(diagnostico)
        _vigilar_caducidad(caducidad, w)
        w.show()
        codigo = app.exec()
    except Exception:  # noqa: BLE001
        log_.exception("al abrir")
        QMessageBox.critical(None, "Error", traceback.format_exc()[-2000:])
    cierre.salida_final(codigo)
    return codigo
