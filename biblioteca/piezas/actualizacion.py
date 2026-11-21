"""Buscar y aplicar actualizaciones desde el propio programa (sin WhatsApp, sin flash, sin consola).

Pareja de biblioteca/actualizador/actualizar.ps1 + actualizar.bat (empaquetar.agregar_actualizador
los pone en el paquete junto con actualizacion.json y version.txt).

actualizacion.json (al lado del .exe):
    {"programa": "Generador de oficios", "exe": "GeneradorOficios.exe",
     "zip": "https://github.com/<dueño>/<repo-descargas>/releases/download/<etiqueta>/GeneradorOficios.zip",
     "version_url": "https://github.com/<dueño>/<repo-descargas>/releases/download/<etiqueta>/version.txt",
     "conservar": []}

Uso dentro del programa:
    from piezas import actualizacion
    nueva = actualizacion.hay_version_nueva()      # '1.3' o None (sin internet = None, sin error)
    if nueva and ventana.pregunta(f"Hay una versión nueva ({nueva}). ¿Actualizar ahora?"):
        actualizacion.lanzar()                     # abre el actualizador oculto y cierra el programa
"""
from __future__ import annotations

import json
import os
import shutil
import tempfile
import urllib.request
from pathlib import Path

from . import cierre, rutas
from .sin_consola import abrir


def configuracion() -> dict | None:
    ruta = rutas.carpeta_programa() / "actualizacion.json"
    try:
        return json.loads(ruta.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return None


def version_local() -> str:
    try:
        return (rutas.carpeta_programa() / "version.txt").read_text(encoding="utf-8-sig").strip()
    except OSError:
        return ""


def _numeros(v: str) -> tuple:
    return tuple(int(x) if x.isdigit() else 0 for x in v.strip().lstrip("vV").split("."))


def hay_version_nueva(tiempo: float = 8.0) -> str | None:
    cfg = configuracion()
    if not cfg or not cfg.get("version_url"):
        return None
    try:
        with urllib.request.urlopen(cfg["version_url"], timeout=tiempo) as r:  # noqa: S310
            remota = r.read().decode("utf-8-sig").strip()
    except Exception:  # noqa: BLE001 - sin internet o bloqueado: no molestar
        return None
    local = version_local()
    return remota if remota and (not local or _numeros(remota) > _numeros(local)) else None


def lanzar(salir: bool = True) -> bool:
    """Copia actualizar.ps1 a una carpeta temporal (para que no se reemplace a sí mismo), lo abre
    OCULTO, y cierra este programa para que el actualizador pueda cambiar los archivos."""
    if os.name != "nt":
        return False
    ps1 = rutas.carpeta_programa() / "actualizar.ps1"
    if not ps1.exists():
        return False
    copia = Path(tempfile.gettempdir()) / f"actualizar_{os.getpid()}.ps1"
    shutil.copy2(ps1, copia)
    p = abrir(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File",
               str(copia), "-Carpeta", str(rutas.carpeta_programa()), "-EsperarPid", str(os.getpid()),
               "-SinPreguntar"], close_fds=True, creationflags=0x00000008 | 0x00000200)  # DETACHED | NEW_GROUP
    cierre.olvidar_proceso(p)  # el actualizador debe sobrevivir al cierre de este programa
    if salir:
        cierre.salida_final(0)
    return True
