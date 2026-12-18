"""Recibe las cuotas de las casas de Ecuador que lee el GRABADOR (Buscador de arbitraje en una PC de Ecuador).

Escucha solo en 127.0.0.1; Caddy le pasa las llamadas HTTPS desde internet. Cada envío trae una clave
(token) que se compara con la del .env: sin la clave correcta no se guarda nada.

POST /cuotas   {"pc": "...", "momento": iso, "casas": [{casa, estado, detalle, eventos}],
                "eventos": [{casa, deporte, local, visita, inicio, liga, vivo, cuotas: {mercado: {resultado: cuota}}}]}
GET  /salud    para probar que el servidor responde (sin clave)
"""
from __future__ import annotations

import datetime as dt
import hmac
import json
import logging
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from app.nucleo import Evento, texto_a_fecha

from .base import Base, fecha
from .oddsapi import Partido

UTC = dt.timezone.utc
PREFIJO = "pc:"                 # las lecturas del grabador se guardan con liga "pc:<nombre de la PC>"
MAXIMO = 8 * 1024 * 1024        # 8 MB por envío
log = logging.getLogger("monitor")


def partidos_de_envio(datos: dict) -> list[Partido]:
    """Un Partido por evento de cada casa (los nombres se emparejan después, al analizar)."""
    partidos = []
    for e in datos.get("eventos") or []:
        if not isinstance(e, dict) or not e.get("casa") or not e.get("local") or not e.get("visita"):
            continue
        inicio = texto_a_fecha(str(e.get("inicio") or ""))
        ev = Evento(casa=str(e["casa"])[:60], deporte=str(e.get("deporte", ""))[:40], local=str(e["local"])[:80],
                    visita=str(e["visita"])[:80], inicio=inicio, liga=str(e.get("liga", ""))[:80])
        for mercado, rs in (e.get("cuotas") or {}).items():
            if isinstance(rs, dict):
                for r, c in rs.items():
                    ev.poner(str(mercado)[:20], str(r)[:10], c)
        if not ev.cuotas:
            continue
        pid = f"{PREFIJO}{ev.casa}|{ev.local}|{ev.visita}|{inicio.isoformat() if inicio else ''}"
        p = Partido(pid[:250], ev.liga or ev.deporte, ev.local, ev.visita, inicio, [ev])
        partidos.append(p)
    return partidos


def guardar_envio(base: Base, datos: dict, recibido: dt.datetime) -> int:
    momento = fecha(datos.get("momento")) or recibido
    if abs((momento - recibido).total_seconds()) > 3 * 86400:   # reloj de la PC muy mal: se usa la hora de llegada
        momento = recibido
    partidos = partidos_de_envio(datos)
    casas = [c for c in datos.get("casas") or [] if isinstance(c, dict)]
    motivo = "; ".join(f"{str(c.get('casa', ''))[:30]}: {str(c.get('estado', ''))[:40]}" for c in casas)[:500]
    pc = str(datos.get("pc") or "PC")[:40]
    lid = base.guardar_lectura(momento, PREFIJO + pc, motivo or "grabador", 0, None, partidos)
    base.poner("ultimo_envio_pc", momento.isoformat())
    return lid


class Receptor:
    def __init__(self, ruta_base, token: str, puerto: int = 8091, al_recibir=None):
        self.ruta_base, self.token, self.puerto, self.al_recibir = ruta_base, token, puerto, al_recibir
        self.servidor: ThreadingHTTPServer | None = None
        self.lock = threading.Lock()

    def manejador(self):
        receptor = self

        class H(BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def responder(self, codigo: int, cuerpo: dict) -> None:
                b = json.dumps(cuerpo, ensure_ascii=False).encode("utf-8")
                self.send_response(codigo)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(b)))
                self.end_headers()
                self.wfile.write(b)

            def do_GET(self):
                if self.path.rstrip("/") == "/salud":
                    return self.responder(200, {"ok": True, "programa": "Monitor de arbitraje"})
                self.responder(404, {"ok": False})

            def do_POST(self):
                if self.path.rstrip("/") != "/cuotas":
                    return self.responder(404, {"ok": False})
                clave = self.headers.get("Authorization", "").removeprefix("Bearer ").strip()
                if not receptor.token or not hmac.compare_digest(clave.encode(), receptor.token.encode()):
                    return self.responder(401, {"ok": False, "error": "clave incorrecta"})
                n = int(self.headers.get("Content-Length") or 0)
                if n <= 0 or n > MAXIMO:
                    return self.responder(413, {"ok": False, "error": "envío vacío o muy grande"})
                try:
                    datos = json.loads(self.rfile.read(n).decode("utf-8"))
                    if not isinstance(datos, dict):
                        raise ValueError("forma inesperada")
                    with receptor.lock:
                        base = Base(receptor.ruta_base)
                        try:
                            lid = guardar_envio(base, datos, dt.datetime.now(UTC))
                        finally:
                            base.cerrar()
                except (ValueError, UnicodeDecodeError) as e:
                    return self.responder(400, {"ok": False, "error": str(e)[:200]})
                log.info("Grabador %s: lectura %s guardada", datos.get("pc", ""), lid)
                if receptor.al_recibir:
                    try:
                        receptor.al_recibir(lid)
                    except Exception:  # noqa: BLE001
                        log.exception("Aviso de surebet del grabador")
                self.responder(200, {"ok": True, "lectura": lid})
        return H

    def arrancar(self) -> None:
        self.servidor = ThreadingHTTPServer(("127.0.0.1", self.puerto), self.manejador())
        threading.Thread(target=self.servidor.serve_forever, daemon=True, name="receptor").start()
        log.info("Receptor del grabador escuchando en 127.0.0.1:%s", self.puerto)

    def parar(self) -> None:
        if self.servidor:
            self.servidor.shutdown()
            self.servidor.server_close()
