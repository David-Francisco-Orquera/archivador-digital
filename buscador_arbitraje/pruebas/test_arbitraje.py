"""Pruebas con datos FICTICIOS (ninguna casa real, sin internet). Correr: python -m pytest buscador_arbitraje/pruebas -q"""
import datetime as dt
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app import lectores, nucleo  # noqa: E402
from app.nucleo import Evento  # noqa: E402

UTC = dt.timezone.utc
FUTURO = dt.datetime(2030, 12, 31, 20, 0, tzinfo=UTC)


def ev(casa, local, visita, cuotas, inicio=FUTURO, deporte="Futbol"):
    e = Evento(casa, deporte, local, visita, inicio)
    for m, rs in cuotas.items():
        for r, c in rs.items():
            e.poner(m, r, c)
    return e


def test_encuentra_arbitraje_1x2_y_montos():
    a = ev("A", "Equipo Uno FC", "Equipo Dos", {"1X2": {"1": 2.6, "X": 3.1, "2": 2.7}})
    b = ev("B", "Equipo Uno", "Equipo Dos SC", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}})
    arbs = nucleo.buscar_arbitrajes([a, b], monto=100, redondeo=0)
    assert len(arbs) == 1
    x = arbs[0]
    assert [(p.resultado, p.casa, p.cuota) for p in x.apuestas] == [("1", "A", 2.6), ("X", "B", 3.8), ("2", "B", 3.3)]
    assert round(x.porcentaje, 2) == 5.17
    assert abs(sum(p.monto for p in x.apuestas) - 100) < 0.05
    assert x.ganancia > 4.9


def test_sin_ganancia_no_aparece():
    a = ev("A", "Uno", "Dos", {"1X2": {"1": 2.0, "X": 3.0, "2": 3.5}})
    b = ev("B", "Uno", "Dos", {"1X2": {"1": 1.9, "X": 3.1, "2": 3.6}})
    assert nucleo.buscar_arbitrajes([a, b]) == []


def test_equipos_al_reves_y_totales():
    a = ev("A", "Leones", "Tigres", {"GANADOR": {"1": 2.2, "2": 1.6}, "TOTAL 2.5": {"MAS": 2.15, "MENOS": 1.7}},
           deporte="Tenis")
    b = ev("B", "Tigres", "Leones", {"GANADOR": {"1": 1.5, "2": 1.6}, "TOTAL 2.5": {"MAS": 1.6, "MENOS": 2.1}},
           deporte="Tenis")
    arbs = {x.mercado: x for x in nucleo.buscar_arbitrajes([a, b])}
    # GANADOR: Leones 2.2 en A, Tigres 1.5 en B (girado) -> 1/2.2 + 1/1.5 > 1, no hay
    assert "GANADOR" not in arbs
    # TOTAL 2.5: Más 2.15 en A, Menos 2.1 en B -> sí hay
    assert "TOTAL 2.5" in arbs and {p.casa for p in arbs["TOTAL 2.5"].apuestas} == {"A", "B"}
    b.cuotas["GANADOR"] = {"1": 1.95, "2": 1.6}   # Tigres 1.95 en B
    arbs = {x.mercado: x for x in nucleo.buscar_arbitrajes([a, b])}
    assert "GANADOR" in arbs and "al revés" in arbs["GANADOR"].revisar


def test_no_mezcla_partidos_distintos():
    a = ev("A", "Emelec", "Aucas", {"1X2": {"1": 3.0, "X": 3.5, "2": 2.5}})
    b = ev("B", "Emelec Sub 20", "Aucas Sub 20", {"1X2": {"1": 1.5, "X": 8.0, "2": 9.0}})
    c = ev("C", "Emelec", "Aucas", {"1X2": {"1": 1.5, "X": 8.0, "2": 9.0}},
           inicio=FUTURO + dt.timedelta(days=3))
    assert nucleo.buscar_arbitrajes([a, b, c]) == []


def test_partido_ya_empezado_se_ignora():
    pasado = dt.datetime(2020, 1, 1, tzinfo=UTC)
    a = ev("A", "Uno", "Dos", {"1X2": {"1": 2.6, "X": 3.1, "2": 2.7}}, inicio=pasado)
    b = ev("B", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}}, inicio=pasado)
    assert nucleo.buscar_arbitrajes([a, b]) == []


def test_leer_csv(tmp_path):
    (tmp_path / "c.csv").write_text(
        "casa;deporte;local;visita;inicio;mercado;resultado;cuota\n"
        "A;Futbol;Uno;Dos;31/12/2030 20:00;1X2;1;2,10\n"
        "A;Futbol;Uno;Dos;31/12/2030 20:00;1X2;Empate;3,30\n"
        "A;Futbol;Uno;Dos;31/12/2030 20:00;Total 2,5;Más;1,90\n", encoding="utf-8")
    evs = lectores.leer_carpeta_manual(tmp_path)
    assert len(evs) == 1
    assert evs[0].cuotas == {"1X2": {"1": 2.1, "X": 3.3}, "TOTAL 2.5": {"MAS": 1.9}}
    assert evs[0].inicio == dt.datetime(2031, 1, 1, 1, 0, tzinfo=UTC)


def test_leer_altenar_json():
    datos = {
        "sports": [{"id": 66, "name": "Fútbol"}],
        "competitors": [{"id": 10, "name": "Uno"}, {"id": 11, "name": "Dos"}],
        "events": [{"id": 1, "sportId": 66, "competitorIds": [10, 11], "marketIds": [5, 6, 7],
                    "startDate": "2030-12-31T20:00:00Z"},
                   {"id": 2, "isLive": True, "competitorIds": [10, 11], "marketIds": [5]}],
        "markets": [{"id": 5, "typeId": 1, "name": "1x2", "oddIds": [1, 2, 3]},
                    {"id": 6, "typeId": 18, "name": "Total", "sv": "2.5", "oddIds": [4, 5]},
                    {"id": 7, "typeId": 99, "name": "Hándicap", "oddIds": [1]}],
        "odds": [{"id": 1, "typeId": 1, "price": 2.1, "name": "Uno"}, {"id": 2, "typeId": 2, "price": 3.2, "name": "X"},
                 {"id": 3, "typeId": 3, "price": 3.4, "name": "Dos"},
                 {"id": 4, "typeId": 12, "price": 1.9, "name": "Más de 2.5"},
                 {"id": 5, "typeId": 13, "price": 1.95, "name": "Menos de 2.5"}],
    }
    evs = lectores.leer_altenar_json(datos, "Casa")
    assert len(evs) == 1
    e = evs[0]
    assert (e.deporte, e.local, e.visita) == ("Fútbol", "Uno", "Dos")
    assert e.cuotas == {"1X2": {"1": 2.1, "X": 3.2, "2": 3.4}, "TOTAL 2.5": {"MAS": 1.9, "MENOS": 1.95}}


def test_casa_que_falla_no_detiene_a_las_demas(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path / "trabajo"))

    def falla(casa):
        raise ConnectionError("sin conexión")
    monkeypatch.setattr(lectores, "leer_altenar", falla)
    monkeypatch.setattr(lectores, "PAUSA_ENTRE_CASAS", 0)
    casas = [{"casa": "X", "tipo": "altenar", "activa": True}, {"casa": "P", "tipo": "pendiente", "activa": False},
             {"casa": "Manual", "tipo": "archivo", "activa": True}]
    evs, estado = lectores.leer_todas(None, casas)
    assert evs == []
    assert [e["estado"] for e in estado] == ["No se pudo", "Sin lector", "Sin partidos"]


def test_excel(tmp_path):
    a = ev("A", "Uno", "Dos", {"1X2": {"1": 2.6, "X": 3.1, "2": 2.7}})
    b = ev("B", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}})
    arbs = nucleo.buscar_arbitrajes([a, b])
    assert nucleo.guardar_excel(arbs, [{"casa": "A", "estado": "Leída", "eventos": 1}], tmp_path / "r.xlsx").exists()


def test_diagnostico(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0


def test_ventana_muestra_y_termina(tmp_path, monkeypatch):
    """La ventana no debe pisar la barra de estado de abajo (error de la 1.0: 'list' no tiene setText)."""
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    monkeypatch.setattr(ventana.Ventana, "aviso", lambda self, *a, **k: None)
    v = ventana.Ventana()
    a = ev("A", "Uno", "Dos", {"1X2": {"1": 2.6, "X": 3.1, "2": 2.7}})
    b = ev("B", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}})
    v.mostrar((nucleo.buscar_arbitrajes([a, b]), [{"casa": "A", "estado": "Leída", "eventos": 1}]))
    v._fin(None)                      # lo que hace la base al terminar el trabajo en segundo plano
    assert v.estado.text() == "Listo."
    assert v.tabla.rowCount() == 1
    v.close()


def test_busqueda_completa_en_segundo_plano(tmp_path, monkeypatch):
    """Recorre el camino real del botón (progreso + fin), sin internet, como en la PC de David."""
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QCoreApplication, QElapsedTimer
    from PySide6.QtWidgets import QApplication
    from app import ventana
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    errores = []
    monkeypatch.setattr(ventana.Ventana, "aviso", lambda self, *a, **k: None)
    monkeypatch.setattr(ventana.Ventana, "error", lambda self, texto, *a, **k: errores.append(texto))
    a = ev("A", "Uno", "Dos", {"1X2": {"1": 2.6, "X": 3.1, "2": 2.7}})
    b = ev("B", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}})

    def leer(t, casas):
        t.avisar(1, 2, "Casa A")      # lo que hacía caer la 1.0 en _progreso
        t.avisar(2, 2, "Casa B")
        return [a, b], [{"casa": "A", "estado": "Leída", "eventos": 1}, {"casa": "B", "estado": "Leída", "eventos": 1}]
    monkeypatch.setattr(ventana.lectores, "leer_todas", leer)
    monkeypatch.setattr(ventana.lectores, "cargar_casas", lambda: [])   # sin casas de navegador aquí
    v = ventana.Ventana()
    v.buscar()
    reloj = QElapsedTimer()
    reloj.start()
    while (v.ocupado() or v.trabajadores) and reloj.elapsed() < 5000:
        QCoreApplication.processEvents()
    QCoreApplication.processEvents()
    assert errores == []
    assert "1 surebet" in v.estado.text()
    assert v.tabla.rowCount() == 1
    assert not v.buscando
    v.close()


ALTENAR_CAPTURA = {"events": [{"id": 7, "name": "Uno vs. Dos", "startDate": "2030-01-01T20:00:00Z", "sportId": 66,
                               "champId": 3, "competitorIds": [11, 12], "marketIds": [70]}],
                   "markets": [{"id": 70, "typeId": 1, "name": "1x2", "oddIds": [1, 2, 3]}],
                   "odds": [{"id": 1, "typeId": 1, "price": 2.6}, {"id": 2, "typeId": 2, "price": 3.8},
                            {"id": 3, "typeId": 3, "price": 3.3}],
                   "competitors": [{"id": 11, "name": "Uno"}, {"id": 12, "name": "Dos"}],
                   "sports": [{"id": 66, "name": "Fútbol"}], "champs": [{"id": 3, "name": "Liga"}]}


def test_eventos_de_capturas_sin_repetir():
    import json
    capturas = [{"url": "x", "body": json.dumps(ALTENAR_CAPTURA)}, {"url": "y", "body": json.dumps(ALTENAR_CAPTURA)},
                {"url": "z", "body": '{"otra": "cosa"}'}, {"url": "w", "body": "no es json"}]
    evs, entendidas = lectores.eventos_de_capturas(capturas, "Bet593")
    assert len(evs) == 1 and evs[0].casa == "Bet593"
    assert evs[0].cuotas["1X2"] == {"1": 2.6, "X": 3.8, "2": 3.3}
    assert entendidas >= 1


def test_casas_viejas_se_actualizan(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path))
    import json
    lectores.archivo_casas().write_text(json.dumps([{"casa": "Vieja", "tipo": "altenar", "activa": True}]),
                                        encoding="utf-8")
    casas = lectores.cargar_casas()
    tipos = {c["casa"]: c["tipo"] for c in casas}
    assert tipos["Ecuabet"] == "navegador" and tipos["Sportbet"] == "navegador"
    assert lectores.archivo_casas().with_name("casas anterior.json").exists()
    assert lectores.cargar_casas() == casas      # la segunda vez ya no cambia nada


def test_memoria_de_lectura():
    lectores._memoria.clear()
    lectores.recordar("Casa M", [ev("Casa M", "A", "B", {})], {"casa": "Casa M", "estado": "Leída", "detalle": ""})
    evs, est = lectores.de_memoria("Casa M")
    assert len(evs) == 1 and "Lectura de hace" in est["detalle"]
    lectores._memoria.clear()
    assert lectores.de_memoria("Casa M") is None


class NavFalso:
    def __init__(self, respuesta):
        self.respuesta = respuesta

    def leer(self, casa):
        return self.respuesta


def test_leer_con_navegador_estados(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    import json
    from app import ventana
    lectores._memoria.clear()
    eventos = []
    est = ventana.leer_con_navegador(NavFalso({"estado": "Abrió", "detalle": "Cerró 1 anuncio(s).",
                                               "capturas": [{"url": "x", "body": json.dumps(ALTENAR_CAPTURA)}]}),
                                     {"casa": "Bet593"}, eventos)
    assert est["estado"] == "Leída" and est["eventos"] == 1 and len(eventos) == 1
    assert (tmp_path / "respuestas" / "Bet593 navegador.json").exists()
    est = ventana.leer_con_navegador(NavFalso({"estado": "Abrió", "detalle": "",
                                               "capturas": [{"url": "x", "body": '{"otra": 1}'}]}),
                                     {"casa": "Ecuabet"}, eventos)
    assert est["estado"] == "Sin lector aún" and (tmp_path / "respuestas" / "Ecuabet navegador.json").exists()
    est = ventana.leer_con_navegador(NavFalso({"estado": "Pidió verificación", "detalle": "", "capturas": []}),
                                     {"casa": "Sportbet"}, eventos)
    assert est["estado"] == "Pidió verificación" and len(eventos) == 1
    lectores._memoria.clear()


def test_boton_con_casa_de_navegador(tmp_path, monkeypatch):
    """El botón lee las casas de navegador una por una (con un navegador falso) y muestra el resultado."""
    import json
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QCoreApplication, QElapsedTimer
    from PySide6.QtWidgets import QApplication
    from app import navegador, ventana
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    lectores._memoria.clear()
    errores = []
    monkeypatch.setattr(ventana.Ventana, "aviso", lambda self, *a, **k: None)
    monkeypatch.setattr(ventana.Ventana, "error", lambda self, texto, *a, **k: errores.append(texto))
    otra = ev("Otra", "Uno", "Dos", {"1X2": {"1": 2.8, "X": 3.1, "2": 2.7}}, inicio=dt.datetime(2030, 1, 1, 20, tzinfo=dt.timezone.utc))
    monkeypatch.setattr(ventana.lectores, "leer_todas", lambda t, casas: ([otra], [{"casa": "Otra", "estado": "Leída"}]))
    monkeypatch.setattr(ventana.lectores, "cargar_casas",
                        lambda: [{"casa": "Bet593", "tipo": "navegador", "activa": True, "pagina": "https://x"}])

    class Falso:
        def __init__(self, pedir_persona=None, parar=None):
            pass

        def leer(self, casa):
            return {"estado": "Abrió", "detalle": "", "capturas": [{"url": "x", "body": json.dumps(ALTENAR_CAPTURA)}]}

        def cerrar(self):
            pass
    monkeypatch.setattr(navegador, "Navegador", Falso)
    v = ventana.Ventana()
    v.buscar()
    reloj = QElapsedTimer()
    reloj.start()
    while (v.ocupado() or v.trabajadores or v.buscando) and reloj.elapsed() < 5000:
        QCoreApplication.processEvents()
    QCoreApplication.processEvents()
    assert errores == []
    assert [e["estado"] for e in v.estado_casas] == ["Leída", "Leída"]
    assert v.tabla.rowCount() == 1          # 2.8 (Otra), 3.8 y 3.3 (Bet593): suman menos de 1 → arbitraje
    v.close()
    lectores._memoria.clear()


# ---------------------------------------------------------------- lector general (datos ficticios)
GENERAL_A = {"data": {"sports": [{"name": "Fútbol", "events": [
    {"id": 1, "name": "Uno vs Dos", "startTime": 1893528000000,
     "markets": [{"name": "Resultado final", "outcomes": [{"name": "1", "price": 2.8}, {"name": "X", "price": 3.1},
                                                         {"name": "2", "price": 2.7}]},
                 {"name": "Hándicap", "outcomes": [{"name": "Uno -1", "price": 4.0}]}]},
    {"id": 2, "name": "Tres vs Cuatro", "markets": [{"outcomes": [{"name": "1", "price": "abc"}]}]}]}]}}
GENERAL_B = [{"homeTeam": {"name": "Cinco"}, "awayTeam": {"name": "Seis"}, "date": "2030-01-02T01:00:00Z",
              "odds": [{"label": "Cinco", "value": "1,90"}, {"label": "Seis", "value": "1,95"}]}]


def test_lector_general_reconoce_y_no_inventa():
    from app import lector_general as lg
    a = lg.leer_json(GENERAL_A, "Casa G")
    assert len(a) == 1 and (a[0].local, a[0].visita) == ("Uno", "Dos") and a[0].general
    assert a[0].cuotas == {"1X2": {"1": 2.8, "X": 3.1, "2": 2.7}}
    assert a[0].inicio == dt.datetime(2030, 1, 1, 20, tzinfo=dt.timezone.utc)
    b = lg.leer_json(GENERAL_B, "Casa G")
    assert len(b) == 1 and b[0].cuotas == {"GANADOR": {"1": 1.9, "2": 1.95}}
    assert lg.leer_json({"cosa": [1, 2, 3], "name": "Hola vs Chao"}, "X") == []    # sin cuotas: nada


def test_capturas_ignoran_contadores_y_leen_en_vivo():
    import json
    caps = [{"url": "https://api.fpjs.io/?q=1", "body": json.dumps(GENERAL_A)},
            {"url": "ws:wss://ejemplo/hub", "body": '{"type":6}\x1e' + json.dumps(GENERAL_A) + "\x1e"}]
    evs, entendidas = lectores.eventos_de_capturas(caps, "Casa G")
    assert len(evs) == 1 and entendidas == 1
    evs, _ = lectores.eventos_de_capturas(caps[:1], "Casa G")
    assert evs == []


def test_aviso_lector_general():
    from app import lector_general as lg
    g = lg.leer_json(GENERAL_A, "Casa G")[0]
    otra = ev("Otra", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}}, inicio=g.inicio)
    arbs = nucleo.buscar_arbitrajes([g, otra])
    assert arbs and "lector general en Casa G" in arbs[0].revisar


def test_leer_tarjetas_de_pantalla():
    ahora = dt.datetime(2026, 12, 20, 12, 0, tzinfo=nucleo.ECUADOR)
    datos = {"tarjetas": [
        {"fecha": ["21.12", "15:00"], "equipos": ["Equipo Ficticio A", "Equipo Ficticio B"],
         "cuotas": [["Equipo Ficticio A", "1.42"], ["Empate", "5.05"], ["Equipo Ficticio B", "6.5"],
                    ["Más de (3)", "1.82"], ["Menos de (3)", "1.92"], ["1X", "1.09"]]},
        {"fecha": ["03.01", "20:30"], "equipos": ["Jugador Uno", "Jugador Dos"],
         "cuotas": [["Jugador Uno", "1.8"], ["Jugador Dos", "2.0"]]},
        {"fecha": ["21.12", "15:00"], "equipos": ["Solo uno"], "cuotas": [["Solo uno", "2"]]},
        {"fecha": ["21.12", "15:00"], "equipos": ["Equipo C", "Equipo D"], "cuotas": [["1X", "1.2"], ["X2", "1.3"]]},
    ]}
    evs = lectores.leer_tarjetas_json(datos, "Casa", ahora=ahora)
    assert len(evs) == 2
    a, b = evs
    assert a.cuotas == {"1X2": {"1": 1.42, "X": 5.05, "2": 6.5}, "TOTAL 3": {"MAS": 1.82, "MENOS": 1.92}}
    assert a.inicio == dt.datetime(2026, 12, 21, 15, 0, tzinfo=nucleo.ECUADOR)
    assert b.cuotas == {"GANADOR": {"1": 1.8, "2": 2.0}}
    assert b.inicio.year == 2027          # enero ya es del año siguiente
    assert not a.general


def test_altenar_y_pantalla_juntas_dan_arbitraje():
    import json
    altenar = {
        "sports": [{"id": 66, "name": "Fútbol"}],
        "competitors": [{"id": 10, "name": "Equipo Ficticio A"}, {"id": 11, "name": "Equipo Ficticio B"}],
        "events": [{"id": 1, "sportId": 66, "competitorIds": [10, 11], "marketIds": [5],
                    "startDate": "2031-01-01T01:00:00Z"}],
        "markets": [{"id": 5, "typeId": 1, "name": "1x2", "oddIds": [1, 2, 3]}],
        "odds": [{"id": 1, "typeId": 1, "price": 3.4}, {"id": 2, "typeId": 2, "price": 3.1},
                 {"id": 3, "typeId": 3, "price": 2.0}],
    }
    pantalla = {"tarjetas": [{"fecha": ["31.12.2030", "20:00"], "equipos": ["Equipo Ficticio A", "Equipo Ficticio B"],
                              "cuotas": [["Equipo Ficticio A", "2.0"], ["Empate", "4.2"],
                                         ["Equipo Ficticio B", "4.0"]]}]}
    ev1, n1 = lectores.eventos_de_capturas([{"url": "https://ejemplo.test/api/widget/GetUpcoming",
                                             "body": json.dumps(altenar)}], "CasaA")
    ev2, n2 = lectores.eventos_de_capturas([{"url": "pantalla:CasaB", "body": json.dumps(pantalla)}], "CasaB")
    assert n1 == n2 == 1
    arbs = nucleo.buscar_arbitrajes(ev1 + ev2, monto=100, minimo_pct=0)
    assert arbs and {a.casa for a in arbs[0].apuestas} == {"CasaA", "CasaB"}


def test_casas_v3_paginas():
    casas = {c["casa"]: c for c in lectores.CASAS_INICIALES}
    assert casas["Bet593"]["pagina"].endswith("#/sport/66")
    assert casas["Ecuabet"]["ir_a_deportes"] is False
    assert "sport=1" in casas["Sportbet"]["pagina"]


def test_sin_ganancia_al_redondear_no_aparece():
    # 1/2.04 + 1/1.97 < 1 (0.2 % teórico), pero con montos de $1 enteros ya no gana
    a = ev("A", "Uno", "Dos", {"GANADOR": {"1": 2.04, "2": 1.5}}, deporte="Tenis")
    b = ev("B", "Uno", "Dos", {"GANADOR": {"1": 1.5, "2": 1.97}}, deporte="Tenis")
    assert nucleo.buscar_arbitrajes([a, b], monto=100, redondeo=1.0) == []
    assert len(nucleo.buscar_arbitrajes([a, b], monto=100, redondeo=1.0, solo_con_ganancia=False)) == 1


def _partido_1xbet(local, visita, ts, c1, cx, c2, totales=()):
    return {"opponent1": {"fullName": local}, "opponent2": {"fullName": visita}, "startTs": ts, "kind": 3,
            "sport": {"name": "Fútbol"}, "liga": {"name": "Liga Ficticia"},
            "eventGroups": [{"groupId": 1, "events": [[{"type": 1, "cf": c1}], [{"type": 2, "cf": cx}],
                                                      [{"type": 3, "cf": c2}]]}],
            "centralBlockEventGroups": [{"groupId": 17, "events": [
                [{"type": 9, "parameter": p, "cf": m} for p, m, _ in totales],
                [{"type": 10, "parameter": p, "cf": n} for p, _, n in totales]]}]}


def test_leer_1xbet():
    datos = [_partido_1xbet("Equipo Ficticio A", "Equipo Ficticio B", 1924992000, 2.5, 3.3, 2.9,
                            [(2.5, 1.9, 1.95), (2.25, 1.7, 2.1), (3, 2.4, 1.6)])]
    evs = lectores.leer_1xbet_json(datos, "1xBet")
    assert len(evs) == 1
    e = evs[0]
    assert e.cuotas["1X2"] == {"1": 2.5, "X": 3.3, "2": 2.9}
    assert e.cuotas["TOTAL 2.5"] == {"MAS": 1.9, "MENOS": 1.95}
    assert "TOTAL 2.25" not in e.cuotas            # línea de cuarto: no es arbitraje seguro
    assert "TOTAL 3" in e.cuotas
    assert e.inicio.utcoffset().total_seconds() == -5 * 3600


def test_1xbet_en_capturas_y_casas_v5():
    import json
    datos = [_partido_1xbet("Equipo Ficticio A", "Equipo Ficticio B", 1924992000, 2.5, 3.3, 2.9)]
    evs, n = lectores.eventos_de_capturas([{"url": "https://1xbet.ec/service-api/x", "body": json.dumps(datos)}],
                                          "1xBet")
    assert n == 1 and len(evs) == 1
    casas = {c["casa"]: c for c in lectores.CASAS_INICIALES}
    assert lectores.VERSION_CASAS >= 5
    for nombre in ("Latribet", "Doradobet", "Forbet", "1xBet Ecuador"):
        assert casas[nombre]["activa"] and casas[nombre]["pagina"].startswith("https://")
    assert not casas["Novibet"]["activa"] and not casas["Coolbet"]["activa"]


def test_retorno_por_resultado():
    a = ev("A", "Uno", "Dos", {"GANADOR": {"1": 2.2, "2": 1.6}}, deporte="Tenis")
    b = ev("B", "Uno", "Dos", {"GANADOR": {"1": 1.6, "2": 2.2}}, deporte="Tenis")
    arb = nucleo.buscar_arbitrajes([a, b], monto=100)[0]
    texto = nucleo.fila(arb)["retorno"]
    invertido = sum(x.monto for x in arb.apuestas)
    assert f"Inviertes ${invertido:,.2f}" in texto
    assert "Gana Uno: cobras $" in texto and "Gana Dos: cobras $" in texto and "y ganas $" in texto
    assert any(t == "Inversión y retorno" for _, t, _ in nucleo.COLUMNAS)


def test_paginas_de_otros_deportes():
    import json
    menu = {"sports": [{"id": 66, "name": "Fútbol"}, {"id": 67, "name": "Baloncesto"}, {"id": 75, "name": "Voleibol"}]}
    casa = {"casa": "X", "pagina": "https://casa.ficticia/a#/sport/66",
            "paginas_extra": ["https://casa.ficticia/a#/sport/67"]}
    urls = lectores.paginas_extra(casa, [{"url": "u", "body": json.dumps(menu)}])
    assert urls == ["https://casa.ficticia/a#/sport/67", "https://casa.ficticia/a#/sport/75"]
    assert lectores.paginas_extra({"casa": "Y", "pagina": "https://otra.ficticia/futbol"}, []) == []
    casas = {c["casa"]: c for c in lectores.CASAS_INICIALES}
    assert lectores.VERSION_CASAS == 6 and casas["Bet593"]["paginas_extra"]


def test_sin_repetidos_junta_cuotas():
    a = ev("A", "Uno", "Dos", {"GANADOR": {"1": 2.0}}, deporte="Tenis")
    b = ev("A", "Uno", "Dos", {"GANADOR": {"2": 1.9}}, deporte="Tenis")
    unicos = lectores.sin_repetidos([a, b])
    assert len(unicos) == 1 and unicos[0].cuotas["GANADOR"] == {"1": 2.0, "2": 1.9}


def test_urls_de_casas(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    a = ev("Bet593", "Uno", "Dos", {"GANADOR": {"1": 2.2, "2": 1.6}}, deporte="Tenis")
    b = ev("CasaSinPagina", "Uno", "Dos", {"GANADOR": {"1": 1.6, "2": 2.2}}, deporte="Tenis")
    arb = nucleo.buscar_arbitrajes([a, b], monto=100)[0]
    urls, sin = ventana.urls_de_casas(arb)
    assert urls == ["https://bet593.ec/altenar#/sport/66"] and sin == ["CasaSinPagina"]


def test_leer_con_navegador_otros_deportes(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    import json
    from app import ventana
    lectores._memoria.clear()
    nav = NavFalso({"estado": "Abrió", "detalle": "", "capturas": [{"url": "x", "body": json.dumps(ALTENAR_CAPTURA)}]})
    casa = {"casa": "Bet593", "pagina": "https://casa.ficticia/#/sport/66",
            "paginas_extra": ["https://casa.ficticia/#/sport/67"]}
    eventos = []
    est = ventana.leer_con_navegador(nav, casa, eventos)
    assert "otros deportes" in est["detalle"] and len(eventos) == 1      # el mismo partido no se repite
    eventos = []
    est = ventana.leer_con_navegador(nav, casa, eventos, extras=False)
    assert "otros deportes" not in est["detalle"]
    lectores._memoria.clear()


# ---------------------------------------------------------------- 1.9
def test_deporte_comun_junta_nombres_de_cada_casa():
    assert {nucleo.deporte_comun(x) for x in ("Fútbol", "Football", "soccer_epl", "Futbol", "66")} == {"FUTBOL"}
    assert nucleo.deporte_comun("Basketball") == nucleo.deporte_comun("Baloncesto") == "BALONCESTO"
    assert nucleo.deporte_comun("American Football") == "FUTBOL AMERICANO"
    # parecidos pero distintos: no se mezclan con el fútbol de verdad
    for otro in ("Fútbol sala", "Futsal", "eSports FIFA", "E-Football", "Fútbol playa", "Cyber Football"):
        assert nucleo.deporte_comun(otro) != "FUTBOL", otro


def test_casas_con_nombre_de_deporte_distinto_si_se_juntan():
    a = ev("A", "Uno", "Dos", {"1X2": {"1": 2.6, "X": 3.1, "2": 2.7}}, deporte="Fútbol")
    b = ev("B", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}}, deporte="Football")
    assert len(nucleo.buscar_arbitrajes([a, b])) == 1
    c = ev("C", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}}, deporte="eSports FIFA")
    assert nucleo.buscar_arbitrajes([a, c]) == []


def test_altenar_sin_lista_de_deportes_usa_el_id():
    datos = dict(ALTENAR_CAPTURA)
    datos.pop("sports")
    assert lectores.leer_altenar_json(datos, "X")[0].deporte == "Fútbol"


def test_agrupar_elige_el_partido_mas_parecido():
    """La 1.8 metía el partido en el PRIMER grupo que se le pareciera; ahora va al más parecido."""
    a1 = ev("A", "Barcelona", "Emelec", {"1X2": {"1": 2, "X": 3, "2": 4}})
    a2 = ev("A", "Barcelona Guayaquil", "Emelec", {"1X2": {"1": 2, "X": 3, "2": 4}})
    b = ev("B", "Barcelona Guayaquil", "Emelec", {"1X2": {"1": 2, "X": 3, "2": 4}})
    grupos = nucleo.agrupar([a1, a2, b])
    assert len(grupos) == 1 and grupos[0].base is a2


def test_agrupar_miles_de_partidos_rapido():
    import random
    import time
    random.seed(3)
    pal = ["Real", "Atletico", "Deportivo", "Union", "Sporting", "Independiente", "Racing", "Olimpia", "Nacional",
           "Liverpool", "Emelec", "Aucas", "Macara", "Cuenca", "Quito", "City", "United", "Rovers"]
    equipos = [" ".join(random.sample(pal, 2)) + f" {i}" for i in range(2000)]
    eventos = []
    for p in range(800):
        inicio = FUTURO + dt.timedelta(minutes=15 * random.randint(0, 300))
        for casa in random.sample("ABCDEFG", 4):
            eventos.append(ev(casa, equipos[2 * p], equipos[2 * p + 1], {"1X2": {"1": 2, "X": 3, "2": 4}}, inicio))
    random.shuffle(eventos)
    t0 = time.perf_counter()
    grupos = nucleo.agrupar(eventos)
    assert len(grupos) == 800 and all(len(g.eventos) == 4 for g in grupos)
    assert time.perf_counter() - t0 < 5          # la 1.8 tardaba unas 10 veces más


def test_buscar_solo_marca_las_nuevas_y_no_abre_avisos(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_ARBITRAJE_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    avisos = []
    monkeypatch.setattr(ventana.Ventana, "aviso", lambda self, texto, *a, **k: avisos.append(texto))
    v = ventana.Ventana()
    a = ev("A", "Uno", "Dos", {"1X2": {"1": 2.6, "X": 3.1, "2": 2.7}})
    b = ev("B", "Uno", "Dos", {"1X2": {"1": 2.2, "X": 3.8, "2": 3.3}})
    c = ev("A", "Tres", "Cuatro", {"GANADOR": {"1": 2.2, "2": 1.6}})
    d = ev("B", "Tres", "Cuatro", {"GANADOR": {"1": 1.6, "2": 2.0}})
    v.mostrar((nucleo.buscar_arbitrajes([a, b]), []))
    assert v.nuevas == set()                     # la primera búsqueda no marca nada como nuevo
    v.mostrar((nucleo.buscar_arbitrajes([a, b, c, d]), []))
    assert len(v.nuevas) == 1 and "NUEVA" in "".join(v.tabla.item(i, 0).text() for i in range(v.tabla.rowCount()))
    v.repetir.blockSignals(True)
    v.repetir.setChecked(True)
    v.repetir.blockSignals(False)
    v.mostrar(([], []))
    assert avisos == [] and "sin surebets" in v.estado.text()
    v._programar()
    assert v.reloj.isActive() and "Próxima" in v.proxima.text()
    v.close()
    assert not v.reloj.isActive()
