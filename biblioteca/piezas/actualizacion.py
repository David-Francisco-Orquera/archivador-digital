"""Buscar y aplicar actualizaciones desde el propio programa (sin WhatsApp, sin flash, sin consola).

Pareja de biblioteca/actualizador/actualizar.ps1 + actualizar.bat (empaquetar.agregar_actualizador
los pone en el paquete junto con actualizacion.json y version.txt).

actualizacion.json (al lado del .exe; lo escribe empaquetar.py):
    {"programa": "Generador de oficios", "exe": "GeneradorOficios.exe",
     "repo": "David-Francisco-Orquera/descargas",      # repositorio PRIVADO solo de descargas
     "etiqueta": "generador-oficios", "archivo": "GeneradorOficios.zip",
     "token": "<llave de SOLO LECTURA de ese repo>",    # la pone GitHub Actions al armar (secreto DESCARGAS_LECTURA)
     "conservar": []}
  La publicación (release) en el repo de descargas se llama exactamente como la versión ("1.3").
  También acepta "zip" (link directo) y "version_url" (texto con la versión) en vez de repo/token.
  La llave solo sirve para LEER ese repositorio de descargas: nunca para ver el código ni cambiar nada.

Al abrir (David 2026-12-03: "cada vez que lo usen revisen si hay una versión más actual"):
    actualizacion.actualizar_al_abrir()   # ventana_qt.arrancar ya lo hace; en otros programas, al inicio de main()
  Si hay versión nueva: abre el actualizador (ventanita "Actualizando...") y este programa se cierra; el
  actualizador cambia los archivos y lo vuelve a abrir ya actualizado. Si algo falla, deja todo como estaba
  y lo vuelve a abrir igual. Sin internet, sin versión nueva o sin actualizacion.json: sigue normal, al
  instante. Si un intento falla, esa misma versión no se vuelve a intentar sola hasta el día siguiente.

Uso a mano (menú Ayuda > Buscar actualización):
    from piezas import actualizacion
    nueva = actualizacion.hay_version_nueva()      # '1.3' o None (sin internet = None, sin error)
    if nueva and ventana.pregunta(f"Hay una versión nueva ({nueva}). ¿Actualizar ahora?"):
        actualizacion.lanzar()                     # abre el actualizador oculto y cierra el programa
"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import sys
import tempfile
import urllib.request
from datetime import date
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


def version_remota(cfg: dict, tiempo: float = 8.0) -> str:
    """La versión publicada: nombre de la publicación en el repo de descargas (con la llave), o version_url."""
    if cfg.get("repo") and cfg.get("token"):
        url = f"https://api.github.com/repos/{cfg['repo']}/releases/tags/{cfg['etiqueta']}"
        req = urllib.request.Request(url, headers={"Authorization": "Bearer " + cfg["token"], "User-Agent": "actualizador",
                                                   "Accept": "application/vnd.github+json"})
        with urllib.request.urlopen(req, timeout=tiempo) as r:  # noqa: S310
            return str(json.loads(r.read().decode("utf-8")).get("name") or "").strip()
    if cfg.get("version_url"):
        with urllib.request.urlopen(cfg["version_url"], timeout=tiempo) as r:  # noqa: S310
            return r.read().decode("utf-8-sig").strip()
    return ""


def hay_version_nueva(tiempo: float = 8.0) -> str | None:
    cfg = configuracion()
    if not cfg:
        return None
    try:
        remota = version_remota(cfg, tiempo)
    except Exception:  # noqa: BLE001 - sin internet, llave vencida o bloqueado: no molestar
        return None
    local = version_local()
    return remota if remota and (not local or _numeros(remota) > _numeros(local)) else None


def _archivo_intento() -> Path:
    corto = hashlib.sha1(str(rutas.carpeta_programa()).lower().encode()).hexdigest()[:10]
    return Path(tempfile.gettempdir()) / f"autoactualizar_{corto}.json"


def _ya_intentada_hoy(version: str, hoy: date | None = None) -> bool:
    try:
        d = json.loads(_archivo_intento().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    return d.get("version") == version and d.get("fecha") == (hoy or date.today()).isoformat()


def _anotar_intento(version: str, hoy: date | None = None) -> None:
    try:
        _archivo_intento().write_text(json.dumps({"version": version, "fecha": (hoy or date.today()).isoformat()}),
                                      encoding="utf-8")
    except OSError:
        pass


def actualizar_al_abrir(tiempo: float = 4.0) -> bool:
    """Llamar al inicio del programa, ANTES de abrir la ventana (y antes de revisar la caducidad).
    True = encontró versión nueva y abrió el actualizador (en Windows este programa ya se cerró).
    False = sigue normal (sin internet, sin versión nueva, sin actualizacion.json, o ya falló hoy)."""
    if "--sin-actualizar" in sys.argv or "--diagnostico" in sys.argv:
        return False
    nueva = hay_version_nueva(tiempo)
    if not nueva or _ya_intentada_hoy(nueva):
        return False
    _anotar_intento(nueva)
    return lanzar(salir=True, automatico=True)


def lanzar(salir: bool = True, automatico: bool = False) -> bool:
    """Copia actualizar.ps1 a una carpeta temporal (para que no se reemplace a sí mismo), lo abre
    OCULTO, y cierra este programa para que el actualizador pueda cambiar los archivos.
    automatico=True: si falla no muestra el cartel de error (solo lo anota) y vuelve a abrir el programa."""
    if os.name != "nt":
        return False
    ps1 = rutas.carpeta_programa() / "actualizar.ps1"
    if not ps1.exists():
        return False
    copia = Path(tempfile.gettempdir()) / f"actualizar_{os.getpid()}.ps1"
    shutil.copy2(ps1, copia)
    p = abrir(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File",
               str(copia), "-Carpeta", str(rutas.carpeta_programa()), "-EsperarPid", str(os.getpid()),
               "-SinPreguntar"] + (["-Automatico"] if automatico else []),
              close_fds=True, creationflags=0x00000008 | 0x00000200)  # DETACHED | NEW_GROUP
    cierre.olvidar_proceso(p)  # el actualizador debe sobrevivir al cierre de este programa
    if salir:
        cierre.salida_final(0)
    return True
