"""Grabador 24/7, con datos FICTICIOS y un servidor falso local (sin internet, ninguna casa real)."""
import datetime as dt
import json
import sys
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402

from app import grabador, lectores  # noqa: E402
from app.nucleo import Evento  # noqa: E402

UTC = dt.timezone.utc
AHORA = dt.datetime(2030, 5, 4, 15, 50, tzinfo=UTC)


@pytest.fixture
def datos(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path / "trabajo"))
    from piezas import rutas
    monkeypatch.setattr(rutas, "NOMBRE", "Buscador de arbitraje")
    return tmp_path


class Servidor:
    """Imita al Monitor de arbitraje: guarda lo que recibe y exige la clave."""
    def __init__(self, clave="clave-ficticia", caido=False):
        self.recibido, self.clave, self.caido = [], clave, caido
        dueno = self

        class H(BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def do_GET(self):
                self.send_response(200)
                self.end_headers()

            def do_POST(self):
                if dueno.caido:
                    self.send_response(503)
                    self.end_headers()
                    return
                if self.headers.get("Authorization") != f"Bearer {dueno.clave}":
                    self.send_response(401)
                    self.end_headers()
                    return
                dueno.recibido.append(json.loads(self.rfile.read(int(self.headers["Content-Length"]))))
                self.send_response(200)
                self.end_headers()
        self.srv = ThreadingHTTPServer(("127.0.0.1", 0), H)
        threading.Thread(target=self.srv.serve_forever, daemon=True).start()
        self.url = f"http://127.0.0.1:{self.srv.server_address[1]}"

    def cerrar(self):
        self.srv.shutdown()
        self.srv.server_close()


def un_evento():
    e = Evento("CasaFicticia", "Fútbol", "Equipo Uno", "Equipo Dos", AHORA, "Liga Ficticia")
    e.poner("1X2", "1", 2.1)
    e.poner("1X2", "X", 3.2)
    e.poner("1X2", "2", 3.4)
    return e


def test_armar_envio():
    d = grabador.armar_envio([un_evento()], [{"casa": "CasaFicticia", "estado": "Leída", "eventos": 1}], AHORA, "PC")
    assert d["pc"] == "PC" and d["momento"] == "2030-05-04T15:50:00+00:00"
    assert d["eventos"][0]["cuotas"]["1X2"]["X"] == 3.2 and d["eventos"][0]["inicio"].startswith("2030-05-04")
    json.dumps(d)                                    # se puede mandar


def test_cola_se_vacia_cuando_vuelve_el_servidor(datos):
    s = Servidor(caido=True)
    cfg = {"servidor": s.url, "token": "clave-ficticia"}
    try:
        for minutos in (0, 10):
            grabador.encolar(grabador.armar_envio([un_evento()], [], AHORA + dt.timedelta(minutes=minutos), "PC"))
        enviados, quedan, problema = grabador.vaciar_cola(cfg)
        assert (enviados, quedan) == (0, 2) and "503" in problema          # sin servidor: se guardan
        s.caido = False
        enviados, quedan, problema = grabador.vaciar_cola(cfg)
        assert (enviados, quedan, problema) == (2, 0, "")
        assert [x["momento"][11:16] for x in s.recibido] == ["15:50", "16:00"]     # en orden
    finally:
        s.cerrar()


def test_clave_equivocada_no_se_pierde(datos):
    s = Servidor()
    try:
        grabador.encolar(grabador.armar_envio([un_evento()], [], AHORA, "PC"))
        enviados, quedan, problema = grabador.vaciar_cola({"servidor": s.url, "token": "otra"})
        assert quedan == 1 and "clave" in problema
    finally:
        s.cerrar()


def test_config_y_comando(datos):
    cfg = grabador.cargar_config()
    assert not grabador.configurado(cfg) and cfg["cada_min"] == 10
    cfg.update(servidor="https://ejemplo.invalid", token="x")
    grabador.guardar_config(cfg)
    assert grabador.configurado(grabador.cargar_config())
    assert grabador.comando()[-1] == "--grabador"


def test_altenar_en_vivo_solo_para_el_grabador():
    datos = {"competitors": [{"id": 10, "name": "Uno"}, {"id": 11, "name": "Dos"}],
             "events": [{"id": 2, "isLive": True, "competitorIds": [10, 11], "marketIds": [5],
                         "startDate": "2030-12-31T20:00:00Z"}],
             "markets": [{"id": 5, "typeId": 1, "name": "1x2", "oddIds": [1, 2, 3]}],
             "odds": [{"id": 1, "typeId": 1, "price": 2.1}, {"id": 2, "typeId": 2, "price": 3.2},
                      {"id": 3, "typeId": 3, "price": 3.4}]}
    assert lectores.leer_altenar_json(datos, "Casa") == []                    # el buscador de siempre: igual
    assert len(lectores.leer_altenar_json(datos, "Casa", vivo=True)) == 1      # el grabador: sí
    capturas = [{"url": "https://ejemplo.invalid/x", "body": json.dumps(dict(datos, odds=datos["odds"]))}]
    assert len(lectores.eventos_de_capturas(capturas, "Casa", vivo=True)[0]) == 1


def test_casas_tienen_pagina_en_vivo():
    casas = {c["casa"]: c for c in lectores.CASAS_INICIALES}
    assert all(casas[x].get("pagina_vivo", "").startswith("https://") for x in ("Bet593", "Ecuabet", "Sportbet"))


def test_ciclo_completo_lee_y_manda(datos, monkeypatch):
    """El camino del grabador sin internet: lee (casas falsas), encola y manda al servidor falso."""
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    s = Servidor()
    try:
        g = grabador.Grabador({"servidor": s.url, "token": "clave-ficticia", "cada_min": 10, "pc": "PC prueba"})
        monkeypatch.setattr(g, "leer", lambda pedir_persona=None: (
            [un_evento()], [{"casa": "CasaFicticia", "estado": "Leída", "eventos": 1}]))
        g.ciclo()
        assert len(s.recibido) == 1 and s.recibido[0]["pc"] == "PC prueba"
        assert s.recibido[0]["casas"][0]["estado"] == "Leída"
        assert not list(grabador.carpeta_cola().glob("*.json"))
        assert "1 partidos" in g.ultimo
        g.reloj.stop()
        g.reintento.stop()
        g.bandeja.hide()
    finally:
        s.cerrar()


def test_grabador_lee_paginas_normal_y_en_vivo(datos, monkeypatch):
    """Con un navegador falso: abre la página normal y la de en vivo de cada casa de navegador."""
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    from app import navegador, ventana
    abiertas = []

    class NavFalso:
        def __init__(self, **kw):
            assert kw.get("guardar_en")                 # el grabador recuerda la edad confirmada
        def leer(self, casa):
            abiertas.append(casa["pagina"])
            return {"estado": "Saltada" if "vivo" in casa["pagina"] else "Abrió", "detalle": "", "capturas": []}
        def cerrar(self):
            pass
    monkeypatch.setattr(navegador, "Navegador", NavFalso)
    monkeypatch.setattr(lectores, "cargar_casas", lambda: [
        {"casa": "CasaNav", "tipo": "navegador", "activa": True, "pagina": "https://ejemplo.invalid/a",
         "pagina_vivo": "https://ejemplo.invalid/vivo"}])
    g = grabador.Grabador({"servidor": "https://ejemplo.invalid", "token": "x", "cada_min": 10, "pc": "PC"})
    try:
        eventos, estado = g.leer()
        assert abiertas == ["https://ejemplo.invalid/a", "https://ejemplo.invalid/vivo"]
        assert [e["casa"] for e in estado] == ["CasaNav", "CasaNav (en vivo)"]
        assert "Confirmar casas" in estado[1]["detalle"]
        assert ventana.leer_con_navegador          # existe y se usa
    finally:
        g.reloj.stop()
        g.reintento.stop()
        g.bandeja.hide()
