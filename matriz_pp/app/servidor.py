"""Servidor local (solo 127.0.0.1, sin internet) que muestra el tablero en el navegador que tenga la
persona (Edge, Chrome, Firefox...). Pide una clave aleatoria en cada consulta para que ninguna otra página
del navegador pueda leer los datos. Se apaga cuando se cierra el programa."""
from __future__ import annotations

import json
import mimetypes
import os
import secrets
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from piezas import rutas

from . import clasificar, nucleo, pagos_smartgob, vista_excel

TIPOS = {".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8",
         ".css": "text/css; charset=utf-8", ".svg": "image/svg+xml"}


def carpeta_web() -> Path:
    """Dentro del .exe viaja como «web»; en desarrollo y en pruebas está junto a la carpeta app/."""
    r = rutas.recurso("web")
    return r if (r / "index.html").exists() else Path(__file__).resolve().parents[1] / "web"


class Estado:
    def __init__(self):
        self.lock = threading.Lock()
        self.proyecto: nucleo.Proyecto | None = None
        self.datos: dict | None = None
        self.version = 0
        self.hojas: dict[str, dict] = {}
        self.al_exportar = None          # función() que pone la ventana: exporta y devuelve las rutas
        self.al_reparar = None           # función(decisiones) que pone la ventana: repara, recarga y devuelve el resultado
        # tema y ayudas cerradas: los guarda el PROGRAMA (el navegador abre cada vez en otra dirección y olvidaría)
        self.preferencias = {"tema": "claro", "ayudas": []}
        self.al_cambiar_preferencias = None   # función(prefs) que pone la ventana: guarda y sigue el tema
        self.archivos_pagos = None       # función() que pone la ventana: los Excel de SmartGob elegidos
        self._pagos: tuple | None = None  # (firma, datos) para no releer SmartGob en cada vista
        self._sercop: tuple | None = None  # (versión, candidatos del SERCOP) para no buscar en cada vista

    def cambiar_preferencias(self, cambios: dict, avisar: bool = True) -> dict:
        with self.lock:
            prefs = dict(self.preferencias)
            if cambios.get("tema") in ("claro", "oscuro"):
                prefs["tema"] = cambios["tema"]
            ayudas = set(prefs.get("ayudas") or [])
            if cambios.get("ayuda_cerrada"):
                ayudas.add(str(cambios["ayuda_cerrada"])[:40])
            if cambios.get("ayudas_otra_vez"):
                ayudas.clear()
            prefs["ayudas"] = sorted(ayudas)
            self.preferencias = prefs
        if avisar and self.al_cambiar_preferencias:
            self.al_cambiar_preferencias(dict(prefs))
        return prefs

    def poner(self, p: nucleo.Proyecto) -> None:
        d = nucleo.datos_web(p)
        with self.lock:
            self.proyecto, self.datos, self.hojas = p, d, {}
            self.version += 1

    def corregir_area(self, obra: str, categoria: str) -> dict:
        """El usuario cambió el área de una obra de un FI: se aprende (en Documentos) y se vuelve a clasificar."""
        if not obra.strip():
            raise ValueError("Falta la obra.")
        clasificar.aprender(obra, categoria)
        p = self.proyecto
        if p is not None:
            nucleo.reclasificar(p)
            self.poner(p)
        return {"ok": True, "version": self.version}

    def firma_pagos(self) -> str:
        """Cambia cuando cambian los Excel de SmartGob elegidos: la página vuelve a pedir los pagos."""
        archivos = sorted(str(a) for a in (self.archivos_pagos() if self.archivos_pagos else []) or [])
        return f"{self.version}:{len(archivos)}:{hash(tuple(archivos)) & 0xffffffff:x}"

    def pagos(self) -> dict:
        """Pagos de SmartGob que cuadran con sus matrices (se leen al pedirlos y se guardan hasta que algo cambie)."""
        archivos = [str(a) for a in (self.archivos_pagos() if self.archivos_pagos else []) or []]
        firma_ = (self.version, tuple((a, pagos_smartgob._donde_esta(a).stat().st_mtime)
                                      for a in archivos if pagos_smartgob._donde_esta(a).exists()))
        with self.lock:
            if self._pagos and self._pagos[0] == firma_:
                return self._pagos[1]
            p = self.proyecto
        d = pagos_smartgob.pagos_web(p, archivos)
        with self.lock:
            self._pagos = (firma_, d)
        return d

    def sercop(self) -> dict:
        """Obras sin proceso y sus candidatos del SERCOP (3.50). Se busca de nuevo cuando algo cambia."""
        from . import buscar_sercop
        with self.lock:
            if self._sercop and self._sercop[0] == self.version:
                return self._sercop[1]
            p, v = self.proyecto, self.version
        if p is None:
            return {"hay": False, "motivo": "sin_matriz", "obras": []}
        if not getattr(p, "sercop", None):
            return {"hay": False, "motivo": "sin_sercop", "obras": []}
        lista = buscar_sercop.buscar(p)
        d = {"hay": True, "obras": lista, "resumen": buscar_sercop.resumen(lista), "n_procesos": len(p.sercop),
             "fuerte": buscar_sercop.FUERTE}
        with self.lock:
            self._sercop = (v, d)
        return d

    def confirmar_union(self, clave: str, respuesta: str, texto: str = "") -> dict:
        from . import uniones
        if not clave or respuesta not in ("si", "no", ""):
            raise ValueError("Falta la unión o la respuesta.")
        uniones.guardar(clave, respuesta, texto)
        with self.lock:
            self._pagos = None                       # se vuelven a cruzar con lo que usted dijo
            self.version += 1
        return {"ok": True, "version": self.version}

    def hoja(self, nombre: str) -> dict:
        with self.lock:
            if nombre in self.hojas:
                return self.hojas[nombre]
            p = self.proyecto
        if p is None:
            raise ValueError("Todavía no se cargaron las matrices.")
        h = vista_excel.cargar_hoja(p.ruta_parroquias, nombre)
        js = {"nombre": h.nombre, "filas": h.filas, "columnas": h.columnas,
              "celdas": [[f, c, x.texto, x.fondo or "", x.letra or "", 1 if x.negrita else 0, 1 if x.derecha else 0]
                         for (f, c), x in sorted(h.celdas.items())],
              "combinadas": h.combinadas, "anchos": {str(k): v for k, v in h.anchos.items()},
              "altos": {str(k): v for k, v in h.altos.items()}}
        with self.lock:
            self.hojas[nombre] = js
        return js


def _manejador(estado: Estado, clave: str):
    class M(BaseHTTPRequestHandler):
        def log_message(self, *a):  # sin ruido en consola (no hay consola)
            pass

        def _json(self, obj, codigo=200):
            cuerpo = json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8")
            self.send_response(codigo)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(cuerpo)))
            self.end_headers()
            self.wfile.write(cuerpo)

        def _autorizado(self) -> bool:
            if self.headers.get("X-Clave") == clave:
                return True
            self._json({"error": "sin permiso"}, 403)
            return False

        def do_GET(self):  # noqa: N802
            u = urlparse(self.path)
            if u.path.startswith("/api/"):
                if not self._autorizado():
                    return
                try:
                    if u.path == "/api/estado":
                        return self._json({"version": estado.version, "cargado": estado.datos is not None,
                                           "preferencias": estado.preferencias, "pagos": estado.firma_pagos()})
                    if u.path == "/api/datos":
                        return self._json(estado.datos or {"parroquias": [], "obras": []})
                    if u.path == "/api/reparaciones":
                        if estado.proyecto is None:
                            return self._json({"arreglos": []})
                        return self._json({"arreglos": [a.dict() for a in nucleo.plan_reparacion(estado.proyecto)]})
                    if u.path == "/api/pagos":
                        return self._json(estado.pagos())
                    if u.path == "/api/sercop":
                        return self._json(estado.sercop())
                    if u.path == "/api/hoja":
                        nombre = parse_qs(u.query).get("nombre", [""])[0]
                        return self._json(estado.hoja(nombre))
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": str(e)}, 500)
                return self._json({"error": "no existe"}, 404)
            nombre = "index.html" if u.path in ("/", "") else u.path.lstrip("/")
            ruta = (carpeta_web() / nombre).resolve()
            if carpeta_web().resolve() not in ruta.parents or not ruta.is_file():
                return self._json({"error": "no existe"}, 404)
            cuerpo = ruta.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", TIPOS.get(ruta.suffix, mimetypes.guess_type(ruta.name)[0] or "text/plain"))
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(cuerpo)))
            self.end_headers()
            self.wfile.write(cuerpo)

        def do_POST(self):  # noqa: N802
            if not self._autorizado():
                return
            ruta_api = urlparse(self.path).path
            if ruta_api == "/api/preferencias":
                try:
                    largo = int(self.headers.get("Content-Length") or 0)
                    cuerpo = json.loads(self.rfile.read(largo).decode("utf-8") or "{}") if largo else {}
                    return self._json(estado.cambiar_preferencias(cuerpo if isinstance(cuerpo, dict) else {}))
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": str(e)}, 500)
            if ruta_api == "/api/clasificacion":
                try:
                    largo = int(self.headers.get("Content-Length") or 0)
                    cuerpo = json.loads(self.rfile.read(largo).decode("utf-8") or "{}") if largo else {}
                    return self._json(estado.corregir_area(str(cuerpo.get("obra") or ""),
                                                           str(cuerpo.get("categoria") or "")))
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": str(e)}, 500)
            if ruta_api == "/api/union":
                # David confirma (sí / no) una unión dudosa entre un pago de SmartGob y una obra; se recuerda
                try:
                    largo = int(self.headers.get("Content-Length") or 0)
                    cuerpo = json.loads(self.rfile.read(largo).decode("utf-8") or "{}") if largo else {}
                    return self._json(estado.confirmar_union(str(cuerpo.get("clave") or ""),
                                                             str(cuerpo.get("respuesta") or ""),
                                                             str(cuerpo.get("texto") or "")))
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": str(e)}, 500)
            if ruta_api in ("/api/exportar", "/api/reparar") and estado.proyecto is None:
                return self._json({"error": "Todavía no se cargaron las matrices."}, 400)
            if ruta_api == "/api/exportar":
                try:
                    rutas_ = estado.al_exportar() if estado.al_exportar else []
                    return self._json({"rutas": [str(r) for r in rutas_ or []]})
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": str(e)}, 500)
            if ruta_api == "/api/reparar":
                try:
                    largo = int(self.headers.get("Content-Length") or 0)
                    cuerpo = json.loads(self.rfile.read(largo).decode("utf-8") or "{}") if largo else {}
                    if estado.al_reparar is None:
                        return self._json({"error": "No disponible"}, 400)
                    return self._json(estado.al_reparar(cuerpo.get("decisiones") or {}))
                except Exception as e:  # noqa: BLE001
                    return self._json({"error": str(e)}, 500)
            return self._json({"error": "no existe"}, 404)
    return M


class Servidor:
    def __init__(self, estado: Estado | None = None):
        self.estado = estado or Estado()
        self.clave = secrets.token_urlsafe(18)
        self.http = ThreadingHTTPServer(("127.0.0.1", 0), _manejador(self.estado, self.clave))
        self.http.daemon_threads = True
        self.hilo = threading.Thread(target=self.http.serve_forever, name="servidor-tablero", daemon=True)
        self.hilo.start()

    @property
    def direccion(self) -> str:
        return f"http://127.0.0.1:{self.http.server_address[1]}/#clave={self.clave}"

    def apagar(self) -> None:
        try:
            self.http.shutdown()
            self.http.server_close()
        except OSError:
            pass


def abrir_en_navegador(url: str) -> None:
    """El navegador predeterminado de Windows (el que sea)."""
    import webbrowser
    if os.name == "nt":
        try:
            os.startfile(url)  # noqa: S606  abre con el navegador predeterminado, sin consola
            return
        except OSError:
            pass
    webbrowser.open(url)
