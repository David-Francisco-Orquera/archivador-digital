"""Utilidades transversales del archivador (rutas portables y log).

La configuracion se carga con config.cargador.cargarConfig."""
from __future__ import annotations

import logging
import os
import sys
from pathlib import Path


def carpeta_base() -> Path:
    """Carpeta raiz de la aplicacion (portable: rutas relativas al ejecutable).

    - En desarrollo: carpeta del proyecto (donde esta este archivo, subida 1 nivel).
    - Empaquetado PyInstaller --onedir: carpeta del ejecutable .exe.
    """
    if getattr(sys, "frozen", False):  # ejecutable 'onefile'/'onedir' de PyInstaller
        return Path(sys.executable).resolve().parent
    # este archivo vive en utilidades/
    return Path(__file__).resolve().parent.parent


def resolver_ruta(ruta: str | Path) -> Path:
    """Convierte una ruta relativa a absoluta tomando la carpeta base como raiz."""
    p = Path(ruta)
    return p if p.is_absolute() else carpeta_base() / p


def configurar_log(carpeta: Path, nivel: str = "INFO") -> logging.Logger:
    """Log a consola + archivo logs/archivador.log (UTF-8, sin dependencias externas)."""
    carpeta.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("archivador")
    logger.setLevel(logging.DEBUG)
    if logger.handlers:  # ya configurado
        return logger
    fmt = logging.Formatter(
        "%(asctime)s | %(levelname)s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    if sys.stdout is not None:  # el .exe con ventana (sin consola) no tiene stdout
        consola = logging.StreamHandler(sys.stdout)
        consola.setLevel(getattr(logging, nivel.upper(), logging.INFO))
        consola.setFormatter(fmt)
        logger.addHandler(consola)
    archivo = logging.FileHandler(carpeta / "archivador.log", encoding="utf-8")
    archivo.setLevel(logging.DEBUG)
    archivo.setFormatter(fmt)
    logger.addHandler(archivo)
    return logger
