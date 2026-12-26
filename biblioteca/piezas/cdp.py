"""Manejar Brave, Chrome o Edge desde el programa (protocolo de depuración de Chrome, CDP).

Salió de explorador_sitios/app/cdp.py (Matriz PP 3.4 la pasó a la biblioteca y le sumó `Navegador`).

Sin librerías extra: un cliente WebSocket mínimo con `socket`. El navegador se abre con un perfil
PROPIO del programa (carpeta local), así no toca los favoritos, claves ni pestañas del perfil normal de la
persona y puede estar abierto al mismo tiempo.
"""
from __future__ import annotations

import base64
import hashlib
import json
import os
import socket
import struct
import time
import urllib.parse
import urllib.request
from pathlib import Path

NOMBRES = {"brave": "Brave", "chrome": "Google Chrome", "edge": "Microsoft Edge"}


def buscar_navegador(nombre: str) -> str:
    """Ruta del .exe de 'brave' / 'chrome' / 'edge' ('' si no está instalado). También acepta una ruta."""
    if os.environ.get("EXPLORADOR_NAVEGADOR_EXE"):
        return os.environ["EXPLORADOR_NAVEGADOR_EXE"]
    if nombre and Path(nombre).is_file():
        return nombre
    pf = [os.environ.get(k, "") for k in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA")]
    rel = {
        "brave": [r"BraveSoftware\Brave-Browser\Application\brave.exe"],
        "chrome": [r"Google\Chrome\Application\chrome.exe"],
        "edge": [r"Microsoft\Edge\Application\msedge.exe"],
    }.get(nombre, [])
    for base in pf:
        for r in rel:
            if base and (Path(base) / r).is_file():
                return str(Path(base) / r)
    return ""


def disponibles() -> list[str]:
    return [n for n in NOMBRES if buscar_navegador(n)]


class CDPError(Exception):
    pass


class WS:
    """WebSocket de cliente (RFC 6455) mínimo: texto, ping/pong, cierre."""

    def __init__(self, url: str, tiempo: float = 10):
        p = urllib.parse.urlsplit(url)
        self.sock = socket.create_connection((p.hostname, p.port), timeout=tiempo)
        clave = base64.b64encode(os.urandom(16)).decode()
        ruta = (p.path or "/") + (("?" + p.query) if p.query else "")
        self.sock.sendall((f"GET {ruta} HTTP/1.1\r\nHost: {p.hostname}:{p.port}\r\nUpgrade: websocket\r\n"
                           f"Connection: Upgrade\r\nSec-WebSocket-Key: {clave}\r\nSec-WebSocket-Version: 13\r\n\r\n"
                           ).encode())
        resp = b""
        while b"\r\n\r\n" not in resp:
            trozo = self.sock.recv(4096)
            if not trozo:
                raise CDPError("El navegador cerró la conexión")
            resp += trozo
        cab, _, resto = resp.partition(b"\r\n\r\n")
        if b" 101 " not in cab.split(b"\r\n")[0]:
            raise CDPError("El navegador no aceptó la conexión: " + cab.split(b"\r\n")[0].decode(errors="replace"))
        esperado = base64.b64encode(hashlib.sha1((clave + "258EAFA5-E914-47DA-95CA-C5AB0DC85B11").encode()).digest())
        if esperado not in cab:
            raise CDPError("Respuesta de conexión inválida")
        self._buf = resto

    def _leer(self, n: int) -> bytes:
        while len(self._buf) < n:
            trozo = self.sock.recv(65536)
            if not trozo:
                raise CDPError("El navegador se cerró")
            self._buf += trozo
        d, self._buf = self._buf[:n], self._buf[n:]
        return d

    def enviar(self, texto: str, opcode: int = 1) -> None:
        datos = texto.encode("utf-8") if isinstance(texto, str) else texto
        n = len(datos)
        cab = bytes([0x80 | opcode])
        if n < 126:
            cab += bytes([0x80 | n])
        elif n < 65536:
            cab += bytes([0x80 | 126]) + struct.pack(">H", n)
        else:
            cab += bytes([0x80 | 127]) + struct.pack(">Q", n)
        mascara = os.urandom(4)
        enmascarado = bytes(b ^ mascara[i % 4] for i, b in enumerate(datos)) if n < 4096 else _xor_rapido(datos, mascara)
        self.sock.sendall(cab + mascara + enmascarado)

    def recibir(self, espera: float) -> str | None:
        """Un mensaje de texto, o None si no llegó nada en `espera` segundos."""
        partes: list[bytes] = []
        self.sock.settimeout(max(0.01, espera))
        try:
            while True:
                try:
                    b0 = self._leer(1)[0]
                except socket.timeout:
                    return None
                self.sock.settimeout(15)               # ya empezó un mensaje: se espera el resto
                b1 = self._leer(1)[0]
                n = b1 & 0x7F
                if n == 126:
                    n = struct.unpack(">H", self._leer(2))[0]
                elif n == 127:
                    n = struct.unpack(">Q", self._leer(8))[0]
                if b1 & 0x80:
                    self._leer(4)                       # (el servidor no enmascara)
                cuerpo = self._leer(n) if n else b""
                op = b0 & 0x0F
                if op == 0x9:                           # ping
                    self.enviar(cuerpo.decode("latin1"), 0xA) if False else self.sock.sendall(b"\x8a\x80" + os.urandom(4))
                    continue
                if op == 0x8:
                    raise CDPError("El navegador cerró la conexión")
                if op in (0x1, 0x0, 0x2):
                    partes.append(cuerpo)
                    if b0 & 0x80:
                        return b"".join(partes).decode("utf-8", "replace")
        finally:
            try:
                self.sock.settimeout(None)
            except OSError:
                pass

    def cerrar(self) -> None:
        try:
            self.sock.close()
        except OSError:
            pass


def _xor_rapido(datos: bytes, mascara: bytes) -> bytes:
    n = len(datos)
    m = (mascara * (n // 4 + 1))[:n]
    return (int.from_bytes(datos, "big") ^ int.from_bytes(m, "big")).to_bytes(n, "big")


def http_json(url: str, metodo: str = "GET", tiempo: float = 5):
    req = urllib.request.Request(url, method=metodo)
    with urllib.request.urlopen(req, timeout=tiempo) as r:
        return json.loads(r.read().decode("utf-8", "replace"))


def puerto_libre() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


class Pestana:
    """Una pestaña del navegador manejada por CDP."""

    def __init__(self, ws_url: str):
        self.ws = WS(ws_url)
        self.id = 0
        self.eventos: list[dict] = []

    def llamar(self, metodo: str, params: dict | None = None, espera: float = 20) -> dict:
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
                if "error" in d:
                    raise CDPError(f"{metodo}: {d['error'].get('message', d['error'])}")
                return d.get("result", {})
            self._evento(d)
        raise CDPError(f"{metodo}: el navegador no respondió a tiempo")

    def _evento(self, d: dict) -> None:
        if d.get("method") == "Page.javascriptDialogOpening":      # «¿Está seguro?» siempre NO
            try:
                self.ws.enviar(json.dumps({"id": 0, "method": "Page.handleJavaScriptDialog",
                                           "params": {"accept": False}}))
            except OSError:
                pass
        elif d.get("method"):
            self.eventos.append(d)
            if len(self.eventos) > 500:
                del self.eventos[:250]

    def bombear(self, espera: float = 0.05) -> None:
        m = self.ws.recibir(espera)
        while m is not None:
            self._evento(json.loads(m))
            m = self.ws.recibir(0.001)

    def evaluar(self, expresion: str, espera: float = 20, promesa: bool = False):
        r = self.llamar("Runtime.evaluate", {"expression": expresion, "returnByValue": True,
                                             "awaitPromise": promesa}, espera)
        if r.get("exceptionDetails"):
            return None
        return r.get("result", {}).get("value")

    def cerrar(self) -> None:
        self.ws.cerrar()


ORDEN = ("brave", "chrome", "edge")


class Navegador:
    """Abre Brave/Chrome/Edge VISIBLE con un perfil propio (la sesión del sitio queda guardada para la próxima
    vez), con las descargas a `descargas`, y da una `Pestana` lista. Cerrar con `cerrar()` (termina el proceso)."""

    def __init__(self, perfil: Path, descargas: Path, preferido: str = "", ancho: int = 1280, alto: int = 900):
        self.exe = ""
        for n in ((preferido,) if preferido else ()) + ORDEN:
            self.exe = buscar_navegador(n)
            if self.exe:
                break
        if not self.exe:
            raise CDPError("No encontré Brave, Chrome ni Edge en este equipo.")
        self.perfil, self.descargas = Path(perfil), Path(descargas)
        self.ancho, self.alto = ancho, alto
        self.proc = None
        self.puerto = 0
        self.tab: Pestana | None = None
        self.raiz: Pestana | None = None

    def abrir(self, espera: float = 40) -> "Pestana":
        from . import sin_consola
        self.perfil.mkdir(parents=True, exist_ok=True)
        self.descargas.mkdir(parents=True, exist_ok=True)
        puerto = self.puerto = puerto_libre()
        args = [self.exe, f"--remote-debugging-port={puerto}", f"--user-data-dir={self.perfil}", "--no-first-run",
                "--no-default-browser-check", "--disable-popup-blocking", f"--window-size={self.ancho},{self.alto}",
                "about:blank"]
        self.proc = sin_consola.abrir(args, visible=True)      # sin visible la ventana del navegador quedaba oculta
        info = None
        fin = time.monotonic() + espera
        while time.monotonic() < fin and info is None:
            time.sleep(0.4)
            try:
                info = http_json(f"http://127.0.0.1:{puerto}/json/version")
            except Exception:  # noqa: BLE001
                info = None
        if info is None:
            self.cerrar()
            raise CDPError("El navegador no arrancó a tiempo. Ciérrelo si ya estaba abierto con este programa "
                           "y vuelva a intentar.")
        try:
            self.raiz = Pestana(info["webSocketDebuggerUrl"])
            self.raiz.llamar("Browser.setDownloadBehavior", {"behavior": "allow",
                                                             "downloadPath": str(self.descargas.resolve())})
        except Exception:  # noqa: BLE001
            self.raiz = None
        paginas = [p for p in http_json(f"http://127.0.0.1:{puerto}/json/list") if p.get("type") == "page"]
        self.tab = Pestana(paginas[0]["webSocketDebuggerUrl"])
        for m in ("Page.enable", "Runtime.enable", "Network.enable"):
            try:
                self.tab.llamar(m)
            except CDPError:
                pass
        try:
            self.tab.llamar("Page.setDownloadBehavior", {"behavior": "allow",
                                                         "downloadPath": str(self.descargas.resolve())})
        except CDPError:
            pass
        self.al_frente()
        return self.tab

    def pestanas(self) -> list[dict]:
        """Las pestañas abiertas ({'id', 'url', 'title'}): sirve para ver si el sitio abrió una nueva (p. ej. un
        reporte que se abre en otra pestaña)."""
        if not self.puerto:
            return []
        try:
            return [p for p in http_json(f"http://127.0.0.1:{self.puerto}/json/list") if p.get("type") == "page"]
        except Exception:  # noqa: BLE001
            return []

    def cerrar_pestana(self, id_: str) -> None:
        if self.puerto and id_:
            try:
                urllib.request.urlopen(f"http://127.0.0.1:{self.puerto}/json/close/{id_}", timeout=5).read()
            except Exception:  # noqa: BLE001
                pass

    def al_frente(self) -> None:
        """Pone la ventana del navegador adelante y sin minimizar, para que la persona vea el recorrido."""
        if self.tab is None:
            return
        try:
            if self.raiz is not None:
                info = self.tab.llamar("Browser.getWindowForTarget", {}, 5)
                if info.get("windowId"):
                    self.tab.llamar("Browser.setWindowBounds", {"windowId": info["windowId"],
                                                                "bounds": {"windowState": "normal"}}, 5)
            self.tab.llamar("Page.bringToFront", {}, 5)
        except (CDPError, OSError):
            pass

    def cerrar(self) -> None:
        for p in (self.tab, self.raiz):
            if p is not None:
                try:
                    if p is self.raiz:
                        p.ws.enviar(json.dumps({"id": 99999, "method": "Browser.close"}))
                except Exception:  # noqa: BLE001
                    pass
                p.cerrar()
        self.tab = self.raiz = None
        if self.proc is not None:
            time.sleep(0.5)
            if self.proc.poll() is None:
                from .cierre import terminar_arbol
                terminar_arbol(self.proc.pid)
            self.proc = None
