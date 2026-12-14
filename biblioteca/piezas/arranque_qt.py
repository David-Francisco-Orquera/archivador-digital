"""Arranque blindado de la ventana (PySide6) en cualquier PC, aunque se abra desde la flash.

Problema que resuelve (Asistente de actores, David 2026-12-14): en una PC abría bien y en otra salía
"This application failed to start because no Qt platform plugin could be initialized" (en inglés y sin
decir qué pasaba). Causas típicas:
  - otro programa (QGIS, Anaconda, ArcGIS...) dejó variables QT_PLUGIN_PATH / QT_QPA_PLATFORM... que
    hacen que Qt busque sus piezas en otro lado o cargue DLL de otra versión;
  - el antivirus borró o bloqueó un archivo (casi siempre dentro de _internal), o la copia a la flash
    quedó a medias.

Qué hace, ANTES de crear la ventana (ventana_qt.arrancar ya lo llama):
  1. limpiar_entorno(): quita esas variables heredadas y fija las rutas de Qt a la PROPIA carpeta
     _internal\\PySide6 (también para las DLL), así no se mezcla con otros programas.
  2. revisar_archivos(): compara los archivos con integridad.json (lo escribe empaquetar.py): dice qué
     falta o quedó con otro tamaño.
  3. probar_plugin(): carga qwindows.dll de verdad y, si Windows no la deja, dice el motivo.
  4. Si algo está mal: mensaje claro en español (sin consola) con la opción de REPARAR, que baja el
     programa completo otra vez con el actualizador (los datos no se tocan). Todo queda en logs\\.
  5. vigilar_qt(): si aun así Qt no puede abrir, se anota el motivo real en el log y se muestra el
     mismo mensaje en español en vez del cartel en inglés.

Uso (fuera de ventana_qt, en un programa con su propio main):
    from piezas import arranque_qt
    arranque_qt.preparar("Asistente de actores")     # antes de QApplication(...)
"""
from __future__ import annotations

import json
import logging
import os
import sys
from pathlib import Path

log = logging.getLogger("arranque")

MANIFIESTO = "integridad.json"
VARIABLES_AJENAS = ("QT_PLUGIN_PATH", "QT_QPA_PLATFORM_PLUGIN_PATH", "QT_QPA_PLATFORM", "QT_QPA_PLATFORMTHEME",
                    "QT_STYLE_OVERRIDE", "QML2_IMPORT_PATH", "QML_IMPORT_PATH", "QT_OPENGL", "QT_DEBUG_PLUGINS")
_ultimos_mensajes: list[str] = []
_nombre = "El programa"


# ------------------------------------------------------------------ rutas
def carpeta_interna() -> Path | None:
    """_internal del .exe (o None si no está empaquetado)."""
    m = getattr(sys, "_MEIPASS", None)
    return Path(m) if m else None


def carpeta_pyside() -> Path | None:
    base = carpeta_interna()
    if base is not None:
        return base / "PySide6"
    try:
        import PySide6
        return Path(PySide6.__file__).resolve().parent
    except Exception:  # noqa: BLE001
        return None


def plugin_windows() -> Path | None:
    ps = carpeta_pyside()
    if ps is None:
        return None
    for c in (ps / "plugins" / "platforms" / "qwindows.dll", ps / "Qt" / "plugins" / "platforms" / "qwindows.dll"):
        if c.exists():
            return c
    return ps / "plugins" / "platforms" / "qwindows.dll"


# ------------------------------------------------------------------ 1. entorno
def limpiar_entorno() -> list[str]:
    """Quita variables de Qt que dejan otros programas y apunta Qt a sus propios archivos.
    Solo en el .exe (en desarrollo y en las pruebas no se toca nada). Devuelve lo que quitó."""
    if not getattr(sys, "frozen", False):
        return []
    quitadas = []
    for v in VARIABLES_AJENAS:
        if v in os.environ:
            quitadas.append(f"{v}={os.environ[v]}")
            del os.environ[v]
    ps = carpeta_pyside()
    if ps is not None and ps.exists():
        plugins = ps / "plugins"
        if (plugins / "platforms").exists():
            os.environ["QT_PLUGIN_PATH"] = str(plugins)
            os.environ["QT_QPA_PLATFORM_PLUGIN_PATH"] = str(plugins / "platforms")
        # nuestras DLL primero (si otro programa puso las suyas en el PATH, no se mezclan)
        os.environ["PATH"] = os.pathsep.join([str(ps), str(ps.parent), os.environ.get("PATH", "")])
        if hasattr(os, "add_dll_directory"):
            for d in (ps, ps.parent):
                try:
                    os.add_dll_directory(str(d))
                except OSError:
                    pass
    if quitadas:
        log.info("Se quitaron variables de otros programas: %s", "; ".join(quitadas))
    return quitadas


# ------------------------------------------------------------------ 2. archivos completos
def escribir_manifiesto(carpeta_app: Path) -> Path:
    """Para empaquetar.py: anota el tamaño de cada archivo del programa (.exe y _internal)."""
    carpeta_app = Path(carpeta_app)
    datos = {}
    for f in sorted(carpeta_app.rglob("*")):
        if not f.is_file():
            continue
        rel = f.relative_to(carpeta_app).as_posix()
        if rel.startswith("_internal/") or (rel.endswith(".exe") and "/" not in rel):
            datos[rel] = f.stat().st_size
    destino = carpeta_app / "_internal" / MANIFIESTO if (carpeta_app / "_internal").exists() \
        else carpeta_app / MANIFIESTO
    destino.write_text(json.dumps(datos, ensure_ascii=False, indent=0), encoding="utf-8")
    return destino


def revisar_archivos(carpeta_app: Path | None = None) -> list[str]:
    """Lista de problemas ('falta X', 'X está incompleto'). Vacía = todo bien (o no hay manifiesto)."""
    if carpeta_app is None:
        if not getattr(sys, "frozen", False):
            return []
        carpeta_app = Path(sys.executable).resolve().parent
    carpeta_app = Path(carpeta_app)
    man = carpeta_app / "_internal" / MANIFIESTO
    if not man.exists():
        man = carpeta_app / MANIFIESTO
    if not man.exists():
        return []
    try:
        datos = json.loads(man.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return [f"{MANIFIESTO} está dañado"]
    problemas = []
    for rel, tam in datos.items():
        f = carpeta_app / rel
        try:
            real = f.stat().st_size
        except OSError:
            problemas.append(f"falta {rel}")
            continue
        if real != tam:
            problemas.append(f"{rel} está incompleto ({real} de {tam} bytes)")
    return problemas


# ------------------------------------------------------------------ 3. ¿Windows deja cargar el plugin?
def probar_plugin() -> str | None:
    """None si qwindows.dll carga bien (o no es Windows/.exe). Si no, el motivo en palabras simples."""
    if os.name != "nt" or not getattr(sys, "frozen", False):
        return None
    dll = plugin_windows()
    if dll is None or not dll.exists():
        return f"falta {dll}"
    import ctypes
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.LoadLibraryExW.restype = ctypes.c_void_p
    k32.LoadLibraryExW.argtypes = [ctypes.c_wchar_p, ctypes.c_void_p, ctypes.c_uint32]
    k32.FreeLibrary.argtypes = [ctypes.c_void_p]
    h = k32.LoadLibraryExW(str(dll), None, 0x00000008)   # LOAD_WITH_ALTERED_SEARCH_PATH
    if h:
        k32.FreeLibrary(h)
        return None
    err = ctypes.get_last_error()
    motivos = {126: "le falta un archivo que necesita (DLL)", 193: "es de otra versión o está dañado",
               5: "el antivirus o Windows no deja abrirlo (acceso denegado)", 2: "no existe",
               1455: "la PC no tiene memoria suficiente", 225: "el antivirus lo bloqueó"}
    return f"Windows no deja cargar {dll.name}: {motivos.get(err, 'error ' + str(err))}"


# ------------------------------------------------------------------ 4. mensaje y reparación
def _cuadro(texto: str, titulo: str, preguntar: bool) -> bool:
    """MessageBox de Windows (no necesita Qt). True = Sí."""
    if os.name != "nt":
        log.error("%s: %s", titulo, texto)
        return False
    import ctypes
    flags = (0x04 | 0x30) if preguntar else 0x10       # MB_YESNO|MB_ICONWARNING  /  MB_ICONERROR
    r = ctypes.windll.user32.MessageBoxW(None, texto, titulo, flags | 0x00010000)   # MB_SETFOREGROUND
    return r == 6


def _puede_reparar() -> bool:
    try:
        from . import actualizacion, rutas
        return bool(actualizacion.configuracion()) and (rutas.carpeta_programa() / "actualizar.ps1").exists()
    except Exception:  # noqa: BLE001
        return False


def avisar_y_reparar(nombre: str, problemas: list[str]) -> None:
    """Muestra el problema en español y, si se puede, ofrece bajar el programa completo de nuevo.
    Siempre termina el proceso."""
    log.error("No se puede abrir: %s", " | ".join(problemas[:50]))
    for m in _ultimos_mensajes[-15:]:
        log.error("Qt dijo: %s", m)
    lista = "\n".join("  - " + p for p in problemas[:6]) + ("\n  - ..." if len(problemas) > 6 else "")
    texto = (f"{nombre} no puede abrir en esta computadora.\n\n{lista}\n\n"
             "Suele pasar cuando el antivirus borra o bloquea un archivo del programa, o cuando la copia "
             "(por ejemplo a la flash) quedó a medias.\n\n")
    from . import cierre
    if _puede_reparar():
        if _cuadro(texto + "¿Reparar ahora? Se baja el programa completo otra vez (necesita internet). "
                   "Sus datos no se tocan.", nombre, True):
            from . import actualizacion
            actualizacion.lanzar(salir=True, automatico=False)
    else:
        _cuadro(texto + "Vuelva a descargar el programa completo y descomprímalo otra vez.\n"
                "El detalle quedó en la carpeta logs.", nombre, False)
    cierre.salida_final(1)


# ------------------------------------------------------------------ 5. si Qt igual falla
def vigilar_qt() -> None:
    """Guarda los avisos de Qt en el log; si Qt no puede abrir (error fatal), muestra el mensaje en
    español con la opción de reparar, en vez del cartel en inglés."""
    try:
        from PySide6.QtCore import QtMsgType, qInstallMessageHandler
    except Exception:  # noqa: BLE001
        return

    def manejador(tipo, _contexto, mensaje):
        _ultimos_mensajes.append(str(mensaje))
        del _ultimos_mensajes[:-40]
        if tipo == QtMsgType.QtFatalMsg:
            log.error("Qt (fatal): %s", mensaje)
            motivo = probar_plugin() or "no se pudo iniciar la parte de ventanas (Qt)"
            avisar_y_reparar(_nombre, revisar_archivos() + [motivo])
        elif tipo in (QtMsgType.QtCriticalMsg, QtMsgType.QtWarningMsg):
            log.warning("Qt: %s", mensaje)
    qInstallMessageHandler(manejador)


def preparar(nombre: str) -> None:
    """Todo junto, antes de crear QApplication. Si el programa está dañado, avisa y no sigue."""
    global _nombre
    _nombre = nombre
    try:
        limpiar_entorno()
        exe = Path(sys.executable)
        if getattr(sys, "frozen", False) and len(str(exe)) > 200:
            log.warning("La carpeta del programa tiene una ruta muy larga (%d letras): %s", len(str(exe)), exe)
        problemas = revisar_archivos()
        motivo = probar_plugin()
        if motivo:
            problemas.append(motivo)
    except Exception:  # noqa: BLE001 - la revisión nunca debe impedir abrir
        log.exception("revisión de arranque")
        problemas = []
    if problemas:
        avisar_y_reparar(nombre, problemas)
    vigilar_qt()
