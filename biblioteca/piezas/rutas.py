"""Carpetas de un programa portable (igual desde Python o empaquetado con PyInstaller).

Origen: generador_convenios/conv/rutas.py y base_convenios/bc/ventana.py (probado en la PC de David).

Regla de la casa: lo que hace el usuario (listas, correcciones, resultados) vive FUERA de la carpeta
del programa, en Documentos\\<Nombre del programa>, para que al copiar una versión nueva encima no se
pierda nada.

Uso:
    from piezas import rutas
    rutas.NOMBRE = "Generador de oficios"          # una vez, al arrancar
    rutas.carpeta_trabajo()                          # Documentos\\Generador de oficios
    rutas.recurso("plantilla", "oficio.docx")        # archivo empaquetado dentro del programa
    log = rutas.configurar_log()                     # <programa>\\logs\\programa.log
"""
from __future__ import annotations

import logging
import os
import re
import sys
from pathlib import Path

NOMBRE = "Programa"  # cada programa lo cambia al arrancar


def carpeta_programa() -> Path:
    """Carpeta del .exe (empaquetado) o la carpeta del script principal (en desarrollo)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    principal = getattr(sys.modules.get("__main__"), "__file__", None)
    return Path(principal).resolve().parent if principal else Path.cwd()


def recurso(*partes: str) -> Path:
    """Archivos que viajan dentro del programa (plantillas, páginas web, íconos)."""
    raiz = Path(getattr(sys, "_MEIPASS", carpeta_programa()))
    return raiz.joinpath(*partes)


def documentos() -> Path:
    """La carpeta Documentos de verdad (aunque Windows la haya movido a OneDrive)."""
    if os.name == "nt":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:
                return Path(buf.value)
        except Exception:  # noqa: BLE001
            pass
        return Path.home() / "Documents"
    return Path.home() / "Documentos"


def _variable_entorno() -> str:
    """'Generador de oficios' -> GENERADOR_DE_OFICIOS_DATOS (sirve para las pruebas)."""
    return re.sub(r"[^A-Z0-9]+", "_", NOMBRE.upper()).strip("_") + "_DATOS"


def carpeta_trabajo() -> Path:
    """Documentos\\<NOMBRE>: el trabajo del usuario. Se puede cambiar con la variable <NOMBRE>_DATOS."""
    d = Path(os.environ.get(_variable_entorno()) or (documentos() / NOMBRE))
    d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_datos() -> Path:
    """Documentos\\<NOMBRE>\\datos: archivos internos (memoria, ajustes, base de datos)."""
    d = carpeta_trabajo() / "datos"
    d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_local() -> Path:
    """Cosas de esta computadora que no hace falta conservar (caché, perfil de navegador)."""
    base = os.environ.get("LOCALAPPDATA")
    d = Path(base) / re.sub(r"\W+", "", NOMBRE) if base else carpeta_datos() / "local"
    d.mkdir(parents=True, exist_ok=True)
    return d


def nombre_archivo_seguro(texto: str, largo: int = 120) -> str:
    """Quita lo que Windows no permite en un nombre de archivo."""
    t = re.sub(r'[<>:"/\\|?*\n\r\t]', " ", texto or "")
    return re.sub(r"\s+", " ", t).strip(" .")[:largo] or "sin nombre"


def configurar_log(nombre_archivo: str = "programa.log") -> logging.Logger:
    """Log en <programa>\\logs (y en consola solo si existe: el .exe sin consola no tiene stdout)."""
    d = carpeta_programa() / "logs"
    try:
        d.mkdir(parents=True, exist_ok=True)
        (d / ".prueba").write_text("", encoding="utf-8")
        (d / ".prueba").unlink()
    except OSError:  # programa en una carpeta sin permiso de escritura
        d = carpeta_trabajo() / "logs"
        d.mkdir(parents=True, exist_ok=True)
    log = logging.getLogger(NOMBRE)
    if not log.handlers:
        log.setLevel(logging.INFO)
        fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s", "%Y-%m-%d %H:%M:%S")
        h = logging.FileHandler(d / nombre_archivo, encoding="utf-8")
        h.setFormatter(fmt)
        log.addHandler(h)
        if sys.stdout is not None:
            c = logging.StreamHandler(sys.stdout)
            c.setFormatter(fmt)
            log.addHandler(c)
    return log
