"""Hilo de procesamiento: corre el lote (Fase 4) sin congelar la ventana.

La interfaz y el hilo se comunican SOLO por señales de Qt (seguro entre hilos).
"""
from __future__ import annotations

import logging
import threading

from PySide6.QtCore import QObject, Signal

from salida.lote import procesarLote


class _ManejadorLogQt(logging.Handler):
    """Reenvia los mensajes del log a la ventana (pantalla Progreso)."""

    def __init__(self, senal):
        super().__init__(level=logging.INFO)
        self.senal = senal
        self.setFormatter(logging.Formatter("%(asctime)s  %(message)s", datefmt="%H:%M:%S"))

    def emit(self, registro):
        try:
            self.senal.emit(self.format(registro))
        except RuntimeError:
            pass  # la ventana ya se cerro


class TrabajadorLote(QObject):
    """Se mueve a un QThread; `ejecutar` procesa todo el lote."""

    progreso = Signal(dict)       # evento de salida.lote.procesarLote
    mensaje = Signal(str)         # linea de log
    terminado = Signal(dict)      # resultado del lote
    fallo = Signal(str)           # error inesperado (no de un PDF concreto)

    def __init__(self, entradas: list[str], config: dict, nombre_lote: str | None):
        super().__init__()
        self.entradas = entradas
        self.config = config
        self.nombre_lote = nombre_lote
        self._cancelar = threading.Event()

    def cancelar(self) -> None:
        self._cancelar.set()

    def ejecutar(self) -> None:
        log = logging.getLogger("archivador")
        manejador = _ManejadorLogQt(self.mensaje)
        log.addHandler(manejador)
        try:
            resultado = procesarLote(self.entradas, self.config, nombre_lote=self.nombre_lote,
                                     log=log, progreso=self.progreso.emit,
                                     cancelado=self._cancelar.is_set)
            resultado["cancelado"] = self._cancelar.is_set()
            self.terminado.emit(resultado)
        except Exception as e:  # noqa: BLE001 - se informa en la ventana
            log.exception("Error inesperado en el lote")
            self.fallo.emit(f"{type(e).__name__}: {e}")
        finally:
            log.removeHandler(manejador)
