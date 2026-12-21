"""Ejecutar otros programas (Tesseract, LibreOffice, PowerShell...) SIN que aparezca una ventana negra.

REGLA DE DAVID: nunca debe aparecer una ventana de consola. Todo subprocess pasa por aquí.
Además, cada proceso que se abre queda anotado en piezas.cierre para cerrarlo si el usuario
cierra el programa a mitad de camino.

Origen: base_convenios/bc/lectura.py (SIN_VENTANA) + regla 2026-11-17.

Uso:
    from piezas.sin_consola import ejecutar, abrir
    r = ejecutar(["tesseract.exe", "hoja.png", "stdout", "-l", "spa"], timeout=300)
    r.stdout  -> bytes
    p = abrir([...])   # Popen sin esperar (queda registrado para cerrarlo al salir)
"""
from __future__ import annotations

import os
import subprocess

from . import cierre

CREATE_NO_WINDOW = 0x08000000
SIN_VENTANA = CREATE_NO_WINDOW if os.name == "nt" else 0


SW_HIDE, SW_SHOWNORMAL = 0, 1


def _opciones(kw: dict, visible: bool = False) -> dict:
    if os.name == "nt":
        kw["creationflags"] = kw.get("creationflags", 0) | CREATE_NO_WINDOW
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        # SW_HIDE esconde también la ventana de un programa con ventana (Brave, Chrome, Edge...): para esos,
        # visible=True. La consola negra igual no sale (CREATE_NO_WINDOW).
        si.wShowWindow = SW_SHOWNORMAL if visible else SW_HIDE
        kw.setdefault("startupinfo", si)
    kw.setdefault("stdin", subprocess.DEVNULL)  # el .exe sin consola no tiene stdin
    return kw


def abrir(cmd: list[str], visible: bool = False, **kw) -> subprocess.Popen:
    """Popen sin consola y registrado en cierre (se termina solo si el programa se cierra antes).
    visible=True para un programa que la persona tiene que VER (un navegador): su ventana se muestra."""
    p = subprocess.Popen(cmd, **_opciones(kw, visible))
    cierre.registrar_proceso(p)
    return p


def ejecutar(cmd: list[str], timeout: float | None = None, capturar: bool = True, **kw) -> subprocess.CompletedProcess:
    """Como subprocess.run, pero oculto, registrado y sin dejar el proceso vivo si hay timeout."""
    if capturar:
        kw.setdefault("stdout", subprocess.PIPE)
        kw.setdefault("stderr", subprocess.PIPE)
    p = abrir(cmd, **kw)
    try:
        out, err = p.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        cierre.terminar_arbol(p.pid)
        p.communicate()
        raise
    finally:
        cierre.olvidar_proceso(p)
    return subprocess.CompletedProcess(cmd, p.returncode, out, err)
