"""Para los programas que NO usan la biblioteca (Base de convenios, Generador de convenios, Generador de
invitaciones, Registro de Personas): al abrir, revisa si hay versión nueva y se actualiza solo.

Copia sin dependencias de biblioteca/piezas/actualizacion.py (actualizar_al_abrir) + empaquetar.agregar_actualizador.
Pedido de David 2026-12-03: "cada vez que lo usen revisen si hay una versión más actual; si la hay que la
descarguen, si no que se queden con la que tienen y la sigan usando".

En el programa, al inicio de main() (después de atender --diagnostico):
    import autoactualizar
    autoactualizar.al_abrir()        # si hay versión nueva abre el actualizador y este programa se cierra

En su empaquetar.py, después de PyInstaller:
    autoactualizar.agregar_al_paquete(APP, "Base de convenios", "BaseConvenios", "base-convenios")

- Sin internet, sin versión nueva o sin actualizacion.json (en desarrollo): sigue al instante (máx. 4 s).
- Si hay versión nueva: actualizar.ps1 oculto (sin ventanas negras) muestra "Actualizando...", cierra el
  programa, cambia los archivos, conserva datos/logs y lo vuelve a abrir. Si algo falla deja todo como
  estaba, lo reabre sin carteles y no insiste con esa versión hasta el día siguiente.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import urllib.request
from pathlib import Path

AQUI = Path(__file__).resolve().parent
REPO_DESCARGAS = "David-Francisco-Orquera/descargas"


def carpeta_programa() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    principal = getattr(sys.modules.get("__main__"), "__file__", None)
    return Path(principal).resolve().parent if principal else Path.cwd()


def configuracion() -> dict | None:
    try:
        return json.loads((carpeta_programa() / "actualizacion.json").read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return None


def version_local() -> str:
    try:
        return (carpeta_programa() / "version.txt").read_text(encoding="utf-8-sig").strip()
    except OSError:
        return ""


def _numeros(v: str) -> tuple:
    return tuple(int(x) if x.isdigit() else 0 for x in v.strip().lstrip("vV").split("."))


def version_remota(cfg: dict, tiempo: float) -> str:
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


def hay_version_nueva(tiempo: float = 4.0) -> str | None:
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
    corto = hashlib.sha1(str(carpeta_programa()).lower().encode()).hexdigest()[:10]
    return Path(tempfile.gettempdir()) / f"autoactualizar_{corto}.json"


def _ya_intentada_hoy(version: str) -> bool:
    try:
        d = json.loads(_archivo_intento().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    return d.get("version") == version and d.get("fecha") == dt.date.today().isoformat()


def _anotar_intento(version: str) -> None:
    try:
        _archivo_intento().write_text(json.dumps({"version": version, "fecha": dt.date.today().isoformat()}),
                                      encoding="utf-8")
    except OSError:
        pass


def lanzar() -> bool:
    """Abre actualizar.ps1 OCULTO (copiado a TEMP para que no se reemplace a sí mismo)."""
    if os.name != "nt":
        return False
    ps1 = carpeta_programa() / "actualizar.ps1"
    if not ps1.exists():
        return False
    copia = Path(tempfile.gettempdir()) / f"actualizar_{os.getpid()}.ps1"
    shutil.copy2(ps1, copia)
    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = 0  # SW_HIDE
    subprocess.Popen(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File",
                      str(copia), "-Carpeta", str(carpeta_programa()), "-EsperarPid", str(os.getpid()),
                      "-SinPreguntar", "-Automatico"],
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, close_fds=True,
                     startupinfo=si, creationflags=0x08000000 | 0x00000008 | 0x00000200)  # NO_WINDOW|DETACHED|NEW_GROUP
    return True


def al_abrir(tiempo: float = 4.0) -> bool:
    """True = encontró versión nueva y abrió el actualizador (y este programa ya terminó, en Windows).
    False = sigue normal. Nunca lanza errores."""
    try:
        if "--sin-actualizar" in sys.argv or "--diagnostico" in sys.argv:
            return False
        nueva = hay_version_nueva(tiempo)
        if not nueva or _ya_intentada_hoy(nueva):
            return False
        _anotar_intento(nueva)
        if not lanzar():
            return False
    except Exception:  # noqa: BLE001 - nunca impedir que el programa abra
        return False
    os._exit(0)  # el actualizador espera a que este proceso termine para cambiar los archivos


# ---------------------------------------------------------------------------- al armar el paquete
def agregar_al_paquete(app: Path, programa: str, exe: str, etiqueta: str, conservar: list[str] | None = None) -> str:
    """actualizar.bat + actualizar.ps1 + actualizacion.json (con la llave de SOLO LECTURA del secreto
    DESCARGAS_LECTURA) + version.txt (fecha y hora: cada armado es una versión más nueva). Devuelve la versión."""
    app = Path(app)
    shutil.copy2(AQUI / "actualizar.bat", app / "actualizar.bat")
    texto = (AQUI / "actualizar.ps1").read_text(encoding="utf-8-sig")
    (app / "actualizar.ps1").write_text(texto, encoding="utf-8-sig", newline="\r\n")
    version = os.environ.get("VERSION_PROGRAMA") or dt.datetime.now().strftime("%Y.%m.%d.%H%M")
    (app / "version.txt").write_text(version, encoding="utf-8")
    cfg = {"programa": programa, "exe": exe + ".exe", "archivo": exe + ".zip", "conservar": list(conservar or []),
           "repo": REPO_DESCARGAS, "etiqueta": etiqueta}
    token = os.environ.get("DESCARGAS_LECTURA", "").strip()
    if token:
        cfg["token"] = token
    else:
        print("AVISO: sin DESCARGAS_LECTURA: este paquete no podrá actualizarse solo.")
    (app / "actualizacion.json").write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    return version
