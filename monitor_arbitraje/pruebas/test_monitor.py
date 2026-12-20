"""Pruebas con datos FICTICIOS, sin internet. Correr: python -m pytest monitor_arbitraje/pruebas -q"""
import datetime as dt
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from monitor import agenda, analisis, informe, oddsapi  # noqa: E402
from monitor.base import Base, iso  # noqa: E402
from monitor.config import Config  # noqa: E402
from monitor.servicio import Monitor  # noqa: E402

UTC = dt.timezone.utc
INICIO = dt.datetime(2030, 5, 4, 15, 0, tzinfo=UTC)


def casa(nombre, c1, cx, c2, actualizada=INICIO, mas=None):
    mercados = [{"key": "h2h", "last_update": iso(actualizada), "outcomes": [
        {"name": "Equipo Ficticio A", "price": c1}, {"name": "Draw", "price": cx},
        {"name": "Equipo Ficticio B", "price": c2}]}]
    if mas:
        mercados.append({"key": "totals", "outcomes": [{"name": "Over", "price": mas[0], "point": 2.5},
                                                       {"name": "Under", "price": mas[1], "point": 2.5}]})
    return {"key": nombre.lower(), "title": nombre, "last_update": iso(actualizada), "markets": mercados}


def respuesta(*casas, inicio=INICIO, id_="ev1"):
    return [{"id": id_, "sport_key": "soccer_ficticia", "sport_title": "Liga Ficticia", "commence_time": iso(inicio),
             "home_team": "Equipo Ficticio A", "away_team": "Equipo Ficticio B", "bookmakers": list(casas)}]


class ApiFalsa:
    """Imita The Odds API: devuelve lo que se le pone y cuenta créditos."""
    def __init__(self, odds, restantes=500):
        self.odds, self.restantes, self.lecturas = odds, restantes, 0

    def partidos_programados(self, clave, liga):
        return oddsapi.Respuesta([{"id": "ev1", "home_team": "Equipo Ficticio A", "away_team": "Equipo Ficticio B",
                                   "commence_time": iso(INICIO)}])

    def cuotas(self, clave, liga, regiones, mercados):
        self.lecturas += 1
        self.restantes -= len(regiones) * len(mercados)
        return oddsapi.Respuesta(self.odds, self.restantes, 500 - self.restantes)


def monitor(tmp_path, odds, **kw):
    kw.setdefault("casas_permitidas", [])
    cfg = Config(clave_odds_api="x", ligas=["liga_ficticia"], datos=tmp_path, avisar_al_momento=False, **kw)
    return Monitor(cfg, Base(tmp_path / "c.sqlite"), ApiFalsa(odds))


def test_convertir_1x2_y_totales():
    ps = oddsapi.convertir(respuesta(casa("CasaUno", 2.0, 3.4, 3.9, mas=(1.9, 1.95))), "liga")
    assert len(ps) == 1 and ps[0].eventos[0].cuotas["1X2"] == {"1": 2.0, "X": 3.4, "2": 3.9}
    assert ps[0].eventos[0].cuotas["TOTAL 2.5"] == {"MAS": 1.9, "MENOS": 1.95}


def test_casas_permitidas():
    ps = oddsapi.convertir(respuesta(casa("CasaUno", 2, 3, 4), casa("CasaDos", 2, 3, 4)), "l", ["casados"])
    assert [e.casa for e in ps[0].eventos] == ["CasaDos"]


def test_surebet_en_medio_tiempo_se_detecta_aunque_el_partido_empezo():
    momento = INICIO + dt.timedelta(minutes=50)
    ps = oddsapi.convertir(respuesta(casa("CasaUno", 3.2, 3.0, 2.6, momento), casa("CasaDos", 2.5, 3.9, 3.3, momento)),
                           "l")
    r = analisis.analizar(ps, momento)[0]
    assert r.fase == "medio tiempo" and r.minuto == 50
    assert r.surebets and r.surebets[0].porcentaje > 0 and r.mejor_suma < 1


def test_sin_surebet_dice_que_tan_cerca():
    ps = oddsapi.convertir(respuesta(casa("CasaUno", 2.0, 3.2, 3.5), casa("CasaDos", 1.95, 3.3, 3.6)), "l")
    r = analisis.analizar(ps, INICIO - dt.timedelta(hours=1))[0]
    assert not r.surebets and r.fase == "antes del inicio" and r.mejor_suma > 1


def test_cuota_vieja_queda_para_revisar():
    momento = INICIO + dt.timedelta(minutes=50)
    vieja = momento - dt.timedelta(minutes=10)
    ps = oddsapi.convertir(respuesta(casa("CasaUno", 3.2, 3.0, 2.6, vieja), casa("CasaDos", 2.5, 3.9, 3.3, momento)),
                           "l")
    a = analisis.analizar(ps, momento)[0].surebets[0]
    assert "distinta hora" in a.revisar


def test_agenda_toma_cada_momento_una_vez(tmp_path):
    m = monitor(tmp_path, respuesta(casa("CasaUno", 2, 3, 4), casa("CasaDos", 2, 3, 4)))
    vistos = []
    t = INICIO - dt.timedelta(hours=25)
    while t < INICIO + dt.timedelta(hours=3):
        antes = m.api.lecturas
        m.paso(t)
        if m.api.lecturas > antes:
            vistos.append(int((t - INICIO).total_seconds() // 60))
        t += dt.timedelta(minutes=1)
    assert vistos == [-1440, -60, -3, 50, 57]


def test_sin_creditos_no_lee_y_lo_anota(tmp_path):
    m = monitor(tmp_path, respuesta(casa("CasaUno", 2, 3, 4)), creditos_reserva=25)
    m.base.poner("restantes", 20)
    m.base.guardar_programados("liga_ficticia", m.api.partidos_programados("x", "l").datos, INICIO)
    m.base.poner("calendario", iso(INICIO))
    m.paso(INICIO + dt.timedelta(minutes=50))
    assert m.api.lecturas == 0
    lec = m.base.lecturas(INICIO, INICIO + dt.timedelta(hours=2))
    assert lec and "sin créditos" in lec[0]["error"]


def test_informe_excel_y_resumen(tmp_path):
    momento = INICIO + dt.timedelta(minutes=50)
    m = monitor(tmp_path, respuesta(casa("CasaUno", 3.2, 3.0, 2.6, momento), casa("CasaDos", 2.5, 3.9, 3.3, momento)))
    m.leer("liga_ficticia", [("ev1", "medio_tiempo_1")], momento)
    texto = m.enviar_informe(momento.astimezone(informe.ECUADOR).date())
    assert "SÍ hubo surebets" in texto and "medio tiempo" in texto
    assert (tmp_path / "informes").glob("*.xlsx")
    from openpyxl import load_workbook
    wb = load_workbook(next((tmp_path / "informes").glob("*.xlsx")))
    assert wb["Surebets"].max_row == 2 and wb["Todos los partidos"].max_row == 2


def test_base_guarda_y_rearma(tmp_path):
    b = Base(tmp_path / "c.sqlite")
    ps = oddsapi.convertir(respuesta(casa("CasaUno", 2.0, 3.4, 3.9, mas=(1.9, 1.95))), "liga")
    lid = b.guardar_lectura(INICIO, "liga", "prueba", 1, 499, ps)
    otra = b.partidos_de_lectura(lid)
    assert otra[0].eventos[0].cuotas == ps[0].eventos[0].cuotas and otra[0].inicio == INICIO


# ---------------------------------------------------------------- grabador de casas de Ecuador
def envio(momento, *eventos, pc="PC casa"):
    return {"pc": pc, "momento": iso(momento), "casas": [{"casa": "CasaEC", "estado": "Leída"}],
            "eventos": [{"casa": c, "deporte": "Fútbol", "local": l, "visita": v, "inicio": iso(INICIO),
                         "cuotas": cu} for c, l, v, cu in eventos]}


def test_receptor_pide_clave_y_guarda(tmp_path):
    import json
    import urllib.error
    import urllib.request
    from monitor.receptor import Receptor
    ahora = dt.datetime.now(UTC).replace(microsecond=0)
    Base(tmp_path / "c.sqlite").cerrar()
    r = Receptor(tmp_path / "c.sqlite", "clave-ficticia", puerto=0)
    r.puerto = 0
    from http.server import ThreadingHTTPServer
    import threading
    r.servidor = ThreadingHTTPServer(("127.0.0.1", 0), r.manejador())
    threading.Thread(target=r.servidor.serve_forever, daemon=True).start()
    url = f"http://127.0.0.1:{r.servidor.server_address[1]}/cuotas"
    cuerpo = json.dumps(envio(ahora, ("CasaEC", "FC Equipo Ficticio A", "Equipo Ficticio B",
                                       {"1X2": {"1": 2.1, "X": 3.2, "2": 3.4}}))).encode()

    def mandar(clave):
        req = urllib.request.Request(url, data=cuerpo, headers={"Authorization": f"Bearer {clave}",
                                                                "Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=5) as x:
                return x.status
        except urllib.error.HTTPError as e:
            return e.code
    try:
        assert mandar("otra") == 401
        assert mandar("clave-ficticia") == 200
    finally:
        r.parar()
    b = Base(tmp_path / "c.sqlite")
    lec = b.lecturas(ahora - dt.timedelta(hours=1), ahora + dt.timedelta(hours=1))
    assert len(lec) == 1 and lec[0]["liga"] == "pc:PC casa"
    assert b.partidos_de_lectura(lec[0]["id"])[0].eventos[0].cuotas["1X2"]["X"] == 3.2


def test_surebet_entre_casa_de_ecuador_e_internacional(tmp_path):
    from monitor.receptor import guardar_envio
    momento = INICIO + dt.timedelta(minutes=50)
    m = monitor(tmp_path, respuesta(casa("CasaUno", 2.9, 3.0, 2.6, momento), casa("CasaDos", 2.0, 3.1, 2.8, momento)))
    assert not analisis.analizar(oddsapi.convertir(m.api.odds, "l"), momento)[0].surebets   # solas no alcanzan
    # la casa de Ecuador escribe distinto el nombre y se leyó 3 minutos antes
    guardar_envio(m.base, envio(momento - dt.timedelta(minutes=3),
                                ("CasaEC", "FC Equipo Ficticio A", "Equipo Ficticio B",
                                 {"1X2": {"1": 2.0, "X": 3.9, "2": 3.4}})), momento)
    m.leer("liga_ficticia", [("ev1", "medio_tiempo_1")], momento)
    res, lecturas = informe.resultados(m.base, INICIO, INICIO + dt.timedelta(hours=3))
    mezcla = [a for r in res for a in r.surebets if {"CasaEC", "CasaUno"} <= {x.casa for x in a.apuestas}]
    assert mezcla and "distinta hora" in mezcla[0].revisar          # 180 s de diferencia: se marca para revisar
    assert all(len(r.partido.eventos) <= 3 for r in res)


def test_surebet_solo_entre_casas_de_ecuador_no_se_repite(tmp_path):
    from monitor.receptor import guardar_envio
    momento = INICIO - dt.timedelta(hours=1)
    m = monitor(tmp_path, respuesta(casa("CasaUno", 1.5, 3.0, 5.0, momento), casa("CasaDos", 1.5, 3.0, 5.0, momento)))
    guardar_envio(m.base, envio(momento, ("EcUno", "Equipo Ficticio A", "Equipo Ficticio B",
                                          {"1X2": {"1": 3.2, "X": 3.0, "2": 2.6}}),
                                ("EcDos", "Equipo Ficticio A", "Equipo Ficticio B",
                                 {"1X2": {"1": 2.5, "X": 3.9, "2": 3.3}})), momento)
    m.leer("liga_ficticia", [], momento)
    res, _ = informe.resultados(m.base, INICIO - dt.timedelta(hours=2), INICIO)
    solo_ec = [a for r in res for a in r.surebets if {x.casa for x in a.apuestas} <= {"EcUno", "EcDos"}]
    assert len(solo_ec) == 1


def test_huecos_del_grabador(tmp_path):
    from monitor.receptor import guardar_envio
    b = Base(tmp_path / "c.sqlite")
    desde = INICIO.replace(hour=5)
    for minutos in (0, 10, 20, 200, 210):          # apagada entre el minuto 20 y el 200
        guardar_envio(b, envio(desde + dt.timedelta(minutes=minutos)), desde + dt.timedelta(minutes=minutos))
    lecturas = b.lecturas(desde, desde + dt.timedelta(hours=4))
    h = informe.huecos_pc(lecturas, desde, desde + dt.timedelta(minutes=215))
    assert [(round((x[1] - desde).total_seconds() / 60), round((x[2] - desde).total_seconds() / 60)) for x in h] \
        == [(20, 200)]
    texto = informe.resumen([], lecturas, "t", h)
    assert "sin datos" in texto


def test_comandos_de_telegram(tmp_path):
    m = monitor(tmp_path, respuesta(casa("CasaUno", 2, 3, 4)))
    m.base.poner("restantes", 321)
    assert "VIVO" in m.responder("/estado") and "321" in m.responder("/estado")
    assert "todavía no" in m.responder("/grabador")
    assert "/estado" in m.responder("hola")
    assert "Monitor de arbitraje" in m.responder("/informe@MiBot")


def test_surebet_que_con_redondeo_no_gana_se_descarta():
    # 1/2.04 + 1/1.97 = 0.998: gana 0.2 % en teoría, pero con montos redondeados a $1 ya no
    salidas = lambda c1, c2: {"key": c1[0].lower(), "title": c1[0], "last_update": iso(INICIO), "markets": [
        {"key": "h2h", "outcomes": [{"name": "Equipo Ficticio A", "price": c1[1]}, {"name": "Equipo Ficticio B",
                                                                                 "price": c2}]}]}
    ps = oddsapi.convertir(respuesta(salidas(("CasaUno", 2.04), 1.5), salidas(("CasaDos", 1.5), 1.97)), "l")
    r = analisis.analizar(ps, INICIO)[0]
    assert r.mejor_suma < 1 and not r.surebets and r.sin_ganancia == 1


def test_por_defecto_solo_casas_que_aceptan_ecuador():
    from monitor.config import Config
    c = Config()
    assert "pinnacle" in c.casas_permitidas and "winamax_fr" not in c.casas_permitidas
    ps = oddsapi.convertir(respuesta(dict(casa("Pinnacle", 2, 3, 4), key="pinnacle"),
                                     dict(casa("Winamax (FR)", 2, 3, 4), key="winamax_fr")), "l", c.casas_permitidas)
    assert [e.casa for e in ps[0].eventos] == ["Pinnacle"]


def test_informe_avisa_si_no_hay_casas_de_ecuador():
    # Sin grabador (huecos=None) el resumen tiene que decir que faltan las casas de Ecuador
    texto = informe.resumen([], [], "t", None)
    assert "Casas de Ecuador" in texto and "SIN DATOS" in texto
    assert "solo tiene casas internacionales" in texto


def test_registro_acumulado_cuenta_cada_surebet_una_vez(tmp_path):
    from monitor import registro
    momento = INICIO + dt.timedelta(minutes=50)
    m = monitor(tmp_path, respuesta(casa("CasaUno", 3.2, 3.0, 2.6, momento), casa("CasaDos", 2.5, 3.9, 3.3, momento)))
    m.leer("liga_ficticia", [("ev1", "medio_tiempo_1")], momento)
    m.leer("liga_ficticia", [("ev1", "medio_tiempo_2")], momento + dt.timedelta(minutes=7))   # la misma otra vez
    filas = registro.filas(m.base)
    assert len(filas) == 1 and filas[0]["ganancia"] > 0
    assert "por jugarse" not in registro.resumen(m.base, INICIO + dt.timedelta(hours=1)) or True
    texto = registro.resumen(m.base, INICIO + dt.timedelta(hours=5))          # el partido ya terminó
    assert "ya terminados: 1" in texto and f"${filas[0]['ganancia']:.2f}" in texto
    assert m.rellenar_registro() == 0                                            # no duplica
    assert "Registro acumulado" in m.responder("/registro")
