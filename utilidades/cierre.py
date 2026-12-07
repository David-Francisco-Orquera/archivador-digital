# Copia de biblioteca/piezas/cierre.py (pieza probada). Las mejoras se hacen en la biblioteca y se copian aqui.
"""Cerrar el programa DE VERDAD: hilos, procesos hijos (Tesseract, LibreOffice), Word/Excel por COM
y archivos abiertos. Que no quede el .exe colgado en el Administrador de tareas.

REGLA DE DAVID (2026-11-20): todo programa nuevo se cierra completo al cerrar la ventana.
Esto también evita que el actualizador falle diciendo "el programa sigue abierto".

Cómo se usa (ventana_qt.VentanaBase ya lo hace solo):
    from piezas import cierre
    cierre.al_cerrar(lambda: documento_pdf.close())      # cualquier cosa que haya que soltar
    cierre.registrar_hilo(hilo)                           # hilo con .parar = True / .wait() o .join()
    # sin_consola.abrir/ejecutar registran solos cada proceso
    # word.abrir_word() registra solo el Word que abre
    ...
    cierre.cerrar_todo()                                  # en closeEvent
    cierre.salida_final(codigo)                           # última línea de main(): mata lo que quede
"""
from __future__ import annotations

import atexit
import logging
import os
import signal
import subprocess
import threading
import time

log = logging.getLogger("cierre")

_procesos: list = []        # subprocess.Popen
_hilos: list = []           # QThread o threading.Thread (con atributo .parar opcional)
_acciones: list = []        # funciones sin argumentos
_cerrando = threading.Event()
_candado = threading.Lock()


def cerrando() -> bool:
    """Los bucles largos de los hilos preguntan esto para salir a tiempo."""
    return _cerrando.is_set()


def registrar_proceso(p) -> None:
    with _candado:
        _procesos.append(p)


def olvidar_proceso(p) -> None:
    with _candado:
        if p in _procesos:
            _procesos.remove(p)


def registrar_hilo(h) -> None:
    with _candado:
        _hilos.append(h)


def al_cerrar(funcion) -> None:
    """Se ejecuta al cerrar (las últimas registradas, primero)."""
    with _candado:
        _acciones.append(funcion)


def quitar_accion(funcion) -> None:
    with _candado:
        if funcion in _acciones:
            _acciones.remove(funcion)


def terminar_arbol(pid: int) -> None:
    """Mata un proceso y todos sus hijos, sin abrir ninguna ventana."""
    if os.name == "nt":
        try:
            subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True, timeout=15,
                           stdin=subprocess.DEVNULL, creationflags=0x08000000)
        except Exception:  # noqa: BLE001
            pass
        return
    try:
        import psutil  # opcional
        padre = psutil.Process(pid)
        for h in padre.children(recursive=True):
            h.kill()
        padre.kill()
        return
    except ImportError:
        pass
    except Exception:  # noqa: BLE001 - ya terminó
        return
    try:
        os.kill(pid, signal.SIGKILL)
    except OSError:
        pass


def _parar_hilo(h, espera: float) -> None:
    try:
        if hasattr(h, "parar"):
            h.parar = True
        if hasattr(h, "requestInterruption"):  # QThread
            h.requestInterruption()
        if hasattr(h, "isRunning"):
            if h.isRunning() and not h.wait(int(espera * 1000)):
                log.warning("hilo %r no terminó a tiempo", h)
        elif hasattr(h, "join") and h.is_alive():
            h.join(espera)
    except Exception:  # noqa: BLE001
        log.exception("parar hilo")


def cerrar_todo(espera_hilos: float = 10.0) -> None:
    """Para hilos, ejecuta las acciones de cierre y termina los procesos hijos. Se puede llamar varias veces."""
    _cerrando.set()
    with _candado:
        hilos, acciones, procesos = list(_hilos), list(reversed(_acciones)), list(_procesos)
        _hilos.clear()
        _acciones.clear()
        _procesos.clear()
    limite = time.monotonic() + espera_hilos
    for h in hilos:
        _parar_hilo(h, max(0.5, limite - time.monotonic()))
    for f in acciones:
        try:
            f()
        except Exception:  # noqa: BLE001
            log.exception("acción de cierre")
    for p in procesos:
        try:
            if p.poll() is None:
                terminar_arbol(p.pid)
        except Exception:  # noqa: BLE001
            pass


def salida_final(codigo: int = 0) -> None:
    """Última línea de main(): cierra todo y termina el proceso aunque quede algún hilo trabado.
    (os._exit no espera a hilos que no son daemon: así el .exe nunca queda en segundo plano)."""
    cerrar_todo(espera_hilos=5.0)
    logging.shutdown()
    os._exit(int(codigo or 0))


atexit.register(cerrar_todo, 3.0)
