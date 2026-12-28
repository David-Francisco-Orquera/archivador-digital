"""Manejar Firefox desde el programa (WebDriver BiDi), para sitios que solo funcionan en Firefox (Quipux).

Hermano de `cdp.py` (Brave / Chrome / Edge). Sin librerías extra ni geckodriver: Firefox trae su propio
«agente remoto» (`--remote-debugging-port`) que habla WebDriver BiDi por WebSocket; se usa el mismo cliente
WebSocket mínimo de `cdp.WS`.

Se abre VISIBLE con un perfil PROPIO del programa (carpeta local): no toca los favoritos, claves ni pestañas del
Firefox normal de la persona y puede estar abierto al mismo tiempo. La sesión del sitio queda guardada en ese perfil.

Uso:
    ff = Firefox(perfil, descargas)
    ff.abrir("https://sitio/")                      # abre Firefox y va a la dirección
    for c in ff.contextos(): ...                    # pestañas y ventanas: {"context", "url"}
    ff.evaluar(c["context"], "fetch('x').then(r => r.status)")   # corre JavaScript (espera las promesas)
    ff.cerrar()                                     # cierra Firefox y su árbol de procesos
"""
from __future__ import annotations

import json
import os
import time
from pathlib import Path

from .cdp import WS, CDPError, puerto_libre


def buscar_firefox() -> str:
    """Ruta de firefox.exe ('' si no está instalado)."""
    if os.environ.get("FIREFOX_EXE"):
        return os.environ["FIREFOX_EXE"]
    for k in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        base = os.environ.get(k, "")
        for rel in (r"Mozilla Firefox\firefox.exe", r"Firefox Developer Edition\firefox.exe",
                    r"Mozilla Firefox ESR\firefox.exe"):
            if base and (Path(base) / rel).is_file():
                return str(Path(base) / rel)
    return ""


# preferencias del perfil propio: sin pantallas de bienvenida ni preguntas
PREFS = {
    "browser.shell.checkDefaultBrowser": False,
    "browser.aboutwelcome.enabled": False,
    "datareporting.policy.dataSubmissionPolicyBypassNotification": True,
    "browser.startup.homepage_override.mstone": "ignore",
    "browser.download.useDownloadDir": True,
    "browser.download.folderList": 2,
    "pdfjs.disabled": False,
    "dom.disable_open_during_load": False,       # que el sitio pueda abrir su ventana (Quipux abre la suya)
}


class Firefox:
    """Firefox visible con perfil propio, manejado por WebDriver BiDi."""

    def __init__(self, perfil: Path, descargas: Path, exe: str = ""):
        self.exe = exe or buscar_firefox()
        if not self.exe:
            raise CDPError("No encontré Firefox en este equipo.")
        self.perfil, self.descargas = Path(perfil), Path(descargas)
        self.proc = None
        self.ws = None
        self.id = 0
        self.eventos: list[dict] = []

    # ---------------------------------------------------------------- arrancar
    def _preparar_perfil(self) -> None:
        self.perfil.mkdir(parents=True, exist_ok=True)
        self.descargas.mkdir(parents=True, exist_ok=True)
        prefs = dict(PREFS, **{"browser.download.dir": str(self.descargas.resolve())})
        lineas = [f"user_pref({json.dumps(k)}, {json.dumps(v)});" for k, v in prefs.items()]
        (self.perfil / "user.js").write_text("\n".join(lineas) + "\n", encoding="utf-8")

    def abrir(self, url: str = "about:blank", espera: float = 60) -> "Firefox":
        from . import sin_consola
        self._preparar_perfil()
        puerto = puerto_libre()
        args = [self.exe, "--no-remote", "--profile", str(self.perfil), f"--remote-debugging-port={puerto}",
                "--new-instance", url]
        self.proc = sin_consola.abrir(args, visible=True)
        fin = time.monotonic() + espera
        ultimo = None
        while time.monotonic() < fin:
            time.sleep(0.5)
            try:
                self.ws = WS(f"ws://127.0.0.1:{puerto}/session")
                break
            except Exception as e:  # noqa: BLE001
                ultimo = e
        if self.ws is None:
            self.cerrar()
            raise CDPError("Firefox no arrancó a tiempo. Ciérrelo si ya estaba abierto con este programa y vuelva "
                           f"a intentar. ({ultimo})")
        self.llamar("session.new", {"capabilities": {}})
        try:
            self.llamar("session.subscribe", {"events": ["browsingContext.contextCreated"]})
        except CDPError:
            pass
        return self

    # ---------------------------------------------------------------- hablar
    def llamar(self, metodo: str, params: dict | None = None, espera: float = 30) -> dict:
        if self.ws is None:
            raise CDPError("Firefox no está abierto.")
        self.id += 1
        mi = self.id
        self.ws.enviar(json.dumps({"id": mi, "method": metodo, "params": params or {}}))
        fin = time.monotonic() + espera
        while time.monotonic() < fin:
            m = self.ws.recibir(min(0.5, max(0.05, fin - time.monotonic())))
            if m is None:
                continue
            d = json.loads(m)
            if d.get("id") == mi:
                if d.get("type") == "error" or "error" in d and d.get("type") != "success":
                    raise CDPError(f"{metodo}: {d.get('message') or d.get('error')}")
                return d.get("result", {})
            if d.get("type") == "event":
                self.eventos.append(d)
                if len(self.eventos) > 500:
                    del self.eventos[:250]
        raise CDPError(f"{metodo}: Firefox no respondió a tiempo")

    def contextos(self) -> list[dict]:
        """Pestañas y ventanas de primer nivel: [{"context", "url"}] (las ventanas que abre el sitio también)."""
        r = self.llamar("browsingContext.getTree", {"maxDepth": 0})
        return [{"context": c.get("context"), "url": c.get("url", "")} for c in r.get("contexts") or []]

    def navegar(self, contexto: str, url: str) -> None:
        self.llamar("browsingContext.navigate", {"context": contexto, "url": url, "wait": "none"})

    def evaluar(self, contexto: str, expresion: str, espera: float = 60):
        """Corre JavaScript en la pestaña y devuelve el resultado (espera promesas). El resultado viaja como JSON,
        así que sirve para textos, números, listas y objetos simples. None si el JavaScript falló."""
        envuelta = f"(async () => JSON.stringify(await ({expresion})))()"
        r = self.llamar("script.evaluate", {"expression": envuelta, "target": {"context": contexto},
                                            "awaitPromise": True, "resultOwnership": "none"}, espera)
        if r.get("type") == "exception":
            return None
        valor = (r.get("result") or {}).get("value")
        try:
            return json.loads(valor) if isinstance(valor, str) else None
        except ValueError:
            return None

    # ---------------------------------------------------------------- cerrar
    def cerrar(self) -> None:
        if self.ws is not None:
            try:
                self.ws.enviar(json.dumps({"id": 99999, "method": "browser.close", "params": {}}))
            except Exception:  # noqa: BLE001
                pass
            self.ws.cerrar()
            self.ws = None
        if self.proc is not None:
            time.sleep(0.8)
            if self.proc.poll() is None:
                from .cierre import terminar_arbol
                terminar_arbol(self.proc.pid)
            self.proc = None


class PestanaFirefox:
    """Una pestaña de `Firefox` con la misma forma que `cdp.Pestana.evaluar` (para usar el mismo código)."""

    def __init__(self, ff: Firefox, contexto: str):
        self.ff, self.contexto = ff, contexto

    def evaluar(self, expresion: str, espera: float = 60, promesa: bool = False):
        return self.ff.evaluar(self.contexto, expresion, espera)
