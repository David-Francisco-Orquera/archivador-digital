"""Modo navegador con BRAVE, Chrome o Edge (el de la persona) en vez del navegador interno.

Hace lo mismo que navegador.ExploradorNavegador (desplegar menús, clic en menús/pestañas/enlaces,
volver a entrar si el sitio saca la sesión, solo leer) pero manejando un navegador de verdad, visible,
con un perfil propio del programa. La persona ve todo y puede entrar a mano cuando hace falta.
"""
from __future__ import annotations

import base64
import json
import os
import time
import urllib.parse
from pathlib import Path

from piezas import rutas, sin_consola
from piezas.cierre import terminar_arbol

from . import cdp, nucleo, web
from .navegador import JS, ExploradorNavegador

JS_DOCUMENTO = """(async function(u, limite){
  try { var r = await fetch(u, {credentials: 'include'});
    if (!r.ok) return JSON.stringify({err: 'El sitio respondió ' + r.status});
    var largo = parseInt(r.headers.get('content-length') || '0'); if (largo > limite) return JSON.stringify({grande: largo});
    var cd = r.headers.get('content-disposition') || ''; var b = await r.blob();
    if (b.size > limite) return JSON.stringify({grande: b.size});
    var url = await new Promise(function(ok){ var f = new FileReader(); f.onload = function(){ ok(f.result); }; f.readAsDataURL(b); });
    return JSON.stringify({cd: cd, tipo: b.type, b64: url.split(',')[1] || ''});
  } catch (e) { return JSON.stringify({err: String(e)}); } })(%URL%, %LIMITE%)"""


class ExploradorCDP(ExploradorNavegador):
    def __init__(self, aj: nucleo.Ajustes, t=None, pedir_manual=None):
        nucleo.Explorador.__init__(self, aj, t)      # (sin el navegador interno de Qt)
        self.pedir_manual = pedir_manual
        self.page = None
        self.perfil = None
        self.cargando = False
        self.logueado = False
        self.descargas = []
        self.pendientes_extra = []
        self.vista = None
        self.visitados = set()
        self.menu_volcado = False
        self.bitacora = []
        self.estados = 0
        self._capturas = []
        self.proc = None
        self.tab: cdp.Pestana | None = None
        self.nav_browser: cdp.Pestana | None = None
        self.conocidos: set[str] = set()
        self._memoria()
        exe = cdp.buscar_navegador(aj.navegador_externo)
        if not exe:
            raise RuntimeError(f"No encontré {cdp.NOMBRES.get(aj.navegador_externo, aj.navegador_externo)} instalado "
                               "en este equipo. Elija otro navegador o use el interno.")
        self.exe = exe

    # ---------------------------------------------- abrir y cerrar el navegador
    def abrir_navegador(self) -> None:
        puerto = cdp.puerto_libre()
        perfil = rutas.carpeta_local() / f"perfil_{Path(self.exe).stem}"
        perfil.mkdir(parents=True, exist_ok=True)
        args = [self.exe, f"--remote-debugging-port={puerto}", f"--user-data-dir={perfil}", "--no-first-run",
                "--no-default-browser-check", "--disable-popup-blocking", "--window-size=1200,820", "about:blank"]
        args += os.environ.get("EXPLORADOR_NAVEGADOR_ARGS", "").split()
        self.proc = sin_consola.abrir(args)
        info = None
        fin = time.monotonic() + 40
        while time.monotonic() < fin and info is None and not self.parar():
            self.dormir(0.4)
            try:
                info = cdp.http_json(f"http://127.0.0.1:{puerto}/json/version")
            except Exception:  # noqa: BLE001
                info = None
        if info is None:
            raise RuntimeError("El navegador no arrancó a tiempo. Ciérrelo si ya estaba abierto con este programa "
                               "y vuelva a intentar.")
        try:
            self.nav_browser = cdp.Pestana(info["webSocketDebuggerUrl"])
            self.nav_browser.llamar("Browser.setDownloadBehavior", {
                "behavior": "allow", "downloadPath": str((self.carpeta / "documentos").resolve())})
        except Exception:  # noqa: BLE001
            self.nav_browser = None
        try:
            destino = cdp.http_json(f"http://127.0.0.1:{puerto}/json/new?about:blank", "PUT")
        except Exception:  # noqa: BLE001
            destino = None
        if not destino:
            paginas = [p for p in cdp.http_json(f"http://127.0.0.1:{puerto}/json/list") if p.get("type") == "page"]
            destino = paginas[0]
        self.tab = cdp.Pestana(destino["webSocketDebuggerUrl"])
        self.tab.llamar("Page.enable")
        self.tab.llamar("Runtime.enable")
        self.tab.llamar("Page.addScriptToEvaluateOnNewDocument", {"source": JS})
        try:
            self.tab.llamar("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": str(
                (self.carpeta / "documentos").resolve())})
        except cdp.CDPError:
            pass
        self.conocidos = {p.name for p in (self.carpeta / "documentos").glob("*")}

    def cerrar(self) -> None:
        self._cerrado = True
        for p in (self.nav_browser, self.tab):
            if p is not None:
                try:
                    if p is self.nav_browser:
                        p.ws.enviar(json.dumps({"id": 99999, "method": "Browser.close"}))
                except Exception:  # noqa: BLE001
                    pass
                p.cerrar()
        self.tab = None
        self.nav_browser = None
        time.sleep(0.5)
        if self.proc is not None and self.proc.poll() is None:
            terminar_arbol(self.proc.pid)

    def correr(self, continuar: bool = True) -> dict:
        try:
            self.abrir_navegador()
        except Exception as e:  # noqa: BLE001
            self.cerrar()
            self.idx.cerrar()
            return {"error": str(e), "carpeta": self.carpeta}
        return super().correr(continuar)

    # ---------------------------------------------- esperas y JavaScript
    def dormir(self, segundos: float) -> None:
        from PySide6.QtWidgets import QApplication
        fin = time.monotonic() + max(0.0, segundos)
        while True:
            QApplication.processEvents()
            if self.tab is not None:
                try:
                    self.tab.bombear(0.02)
                except (cdp.CDPError, OSError):
                    pass
            restante = fin - time.monotonic()
            if restante <= 0:
                return
            time.sleep(min(0.05, restante))

    def js(self, codigo: str, espera: float = 10):
        if self.tab is None:
            return None
        try:
            return self.tab.evaluar(codigo, espera)
        except cdp.CDPError:
            return None

    def cargar(self, url: str, espera: float = 40) -> bool:
        if self.tab is None:
            return False
        try:
            self.tab.eventos.clear()
            self.tab.llamar("Page.navigate", {"url": url}, 20)
        except cdp.CDPError:
            return False
        fin = time.monotonic() + espera
        ok = False
        while time.monotonic() < fin and not self.parar():
            self.dormir(0.2)
            if any(e.get("method") == "Page.loadEventFired" for e in self.tab.eventos):
                ok = True
                break
        self.quietud()
        return ok

    def borrar_cookies(self) -> None:
        try:
            self.tab.llamar("Network.clearBrowserCookies")
        except Exception:  # noqa: BLE001
            pass
        self.dormir(0.3)

    def _html(self) -> str:
        return str(self.js("document.documentElement ? document.documentElement.outerHTML : ''", 20) or "")

    # ---------------------------------------------- documentos
    def _mismo_origen(self, url: str) -> bool:
        a = urllib.parse.urlsplit(str(self.js("location.href") or ""))
        b = urllib.parse.urlsplit(url)
        return (a.scheme, a.netloc) == (b.scheme, b.netloc)

    def bajar_documento(self, url: str, padre: str, texto: str) -> None:
        if not self._mismo_origen(url):
            p = urllib.parse.urlsplit(url)
            self.cargar(f"{p.scheme}://{p.netloc}/")
        limite = int(self.aj.max_mb * 1024 * 1024)
        codigo = JS_DOCUMENTO.replace("%URL%", json.dumps(url)).replace("%LIMITE%", str(limite))
        try:
            v = self.tab.evaluar(codigo, 180, promesa=True)
            d = json.loads(v) if isinstance(v, str) else {}
        except (cdp.CDPError, ValueError):
            d = {"err": "El navegador no entregó el archivo"}
        if d.get("grande"):
            self.idx.marcar(url, "grande", titulo=texto,
                            nota=f"Más de {self.aj.max_mb:g} MB: no se bajó (descárguelo a mano si lo necesita)")
            return
        if d.get("err") or not d.get("b64"):
            self.idx.marcar(url, "error", titulo=texto, nota=d.get("err") or "El sitio no entregó el documento")
            return
        datos = base64.b64decode(d["b64"])
        nombre = ""
        import re
        m = re.search(r"filename\*=(?:UTF-8'')?([^;]+)|filename=\"?([^\";]+)", d.get("cd", ""), re.I)
        if m:
            nombre = urllib.parse.unquote((m.group(1) or m.group(2) or "").strip().strip('"'))
        tipo = (d.get("tipo") or "").split(";")[0].strip().lower()
        ext = web.TIPOS_DOC.get(tipo) or (web.extension(url) if web.extension(url) in web.DOCUMENTOS else "")
        if not ext and not Path(nombre).suffix:
            self.idx.marcar(url, "omitido", nota=f"Tipo de archivo que no se guarda ({tipo or 'desconocido'})")
            return
        r = web.Respuesta(url, 200, tipo, datos, nombre)
        self._documento(url, r, ext or Path(nombre).suffix.lower(), texto)
        self.conocidos = {p.name for p in (self.carpeta / "documentos").glob("*")}

    def registrar_descargas(self, padre: str = "") -> None:
        """Archivos que el navegador bajó solo (ej. un menú «Descargar») desde la última vez."""
        carpeta = self.carpeta / "documentos"
        fin = time.monotonic() + 60
        while any(p.suffix == ".crdownload" for p in carpeta.glob("*")) and time.monotonic() < fin:
            self.dormir(0.4)
        for p in sorted(carpeta.glob("*")):
            if p.name in self.conocidos or p.suffix == ".crdownload":
                continue
            self.conocidos.add(p.name)
            url = f"{padre or self.aj.inicio}#descarga={p.name}"
            texto, nota = nucleo.texto_documento(p)
            self.idx.agregar(url, 1, padre, p.name, "documento")
            self.idx.guardar_texto(url, p.name, texto)
            self.idx.marcar(url, "bien", titulo=p.name, archivo=f"documentos/{p.name}", nota=nota,
                            bytes_=p.stat().st_size, clase="documento")

    # ---------------------------------------------- entrar a mano
    def _manual(self, motivo: str) -> tuple[bool, str]:
        if self.pedir_manual is None:
            return False, motivo
        ok = self.pedir_manual(None, motivo + "\nEntre usted en la ventana del navegador (Brave/Chrome) y "
                                              "pulse «Ya entré» aquí.")
        if ok and not self.hay_clave():
            self.logueado = True
            return True, "Sesión iniciada a mano."
        return False, motivo

    def poner_vista(self) -> None:      # el navegador ya es visible por sí mismo
        return

    def quitar_vista(self) -> None:
        return


def explorar_cdp(aj: nucleo.Ajustes, t=None, continuar: bool = True, pedir_manual=None,
                pedir_confirmacion=None) -> dict:
    ex = ExploradorCDP(aj, t, pedir_manual)
    ex.pedir_confirmacion = pedir_confirmacion
    return ex.correr(continuar)
