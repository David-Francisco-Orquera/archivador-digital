"""Varios temas para un informe (1.4), con un Quipux FICTICIO."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_buscador_quipux import Nav, QuipuxFalso, T, trabajo  # noqa: E402,F401


class QuipuxSinResultados(QuipuxFalso):
    """Si un tema no da nada, el programa prueba otra vez con el área de la persona: aquí tampoco hay nada."""

    def evaluar(self, *a, **k):
        try:
            return super().evaluar(*a, **k)
        except AssertionError:
            return {"ok": True, "status": 200, "data": "<table></table>"}


@pytest.fixture
def con(monkeypatch):
    from piezas import quipux as Q
    monkeypatch.setattr(Q, "PAUSA", 0)
    tab = QuipuxSinResultados()
    c = Q.Conexion(navegador=Nav(tab))
    c.tab_falso = tab
    return c


def test_leer_temas():
    from app import temas
    ts, malas = temas.leer_temas("# nota\n3 | mesa de diálogo\n3, 6 | de: Persona Uno\n6|para:Persona Dos\n"
                                 "3 | mesa  de diálogo\nsin barra\n6 | ab\n")
    assert [t.nombre() for t in ts] == ["mesa de diálogo", "de: Persona Uno", "para: Persona Dos"]
    assert ts[1].informes == ("3", "6") and ts[1].consulta("2099-01-01", "2099-12-31").remitente == "Persona Uno"
    assert malas == ["sin barra", "6 | ab"]
    ts, malas = temas.leer_temas(temas.TEMAS_INICIALES)
    assert len(ts) == 15 and not malas and {i for t in ts for i in t.informes} == {"3", "6"}


def test_buscar_junta_y_sigue_donde_quedo(con, tmp_path):
    import openpyxl
    from app import nucleo, temas
    ts, _ = temas.leer_temas("3 | proyecto ficticio\n6 | proyecto  ficticio\n6 | otra cosa")
    r = temas.buscar(T(), nucleo.conectar, con, ts, "2098-01-01", "2099-12-31")
    assert len(r["documentos"]) == 31 and not r["problemas"] and not r["sin_hacer"]
    assert r["documentos"][0]["informes"] == ["3", "6"]                 # el mismo documento, una sola vez
    assert not temas.faltan(ts, "2098-01-01", "2099-12-31", con.url)
    antes = len(con.tab_falso.pedidos)
    r2 = temas.buscar(T(), nucleo.conectar, con, ts, "2098-01-01", "2099-12-31")
    assert len(r2["documentos"]) == 31
    assert not [p for p in con.tab_falso.pedidos[antes:] if "paginador" in p]      # no vuelve a pedir lo terminado
    x = temas.guardar_excel(r, tmp_path / "t.xlsx")
    wb = openpyxl.load_workbook(x)
    assert wb.sheetnames == ["LEAME", "INFORME 3", "INFORME 6", "TRAMITES", "TEMAS"]
    assert wb["INFORME 3"].max_row == 32 and wb["TEMAS"]["D2"].value == 31 and wb["TEMAS"]["C2"].value == 0


def test_si_se_detiene_queda_lo_terminado(con):
    from app import nucleo, temas
    ts, _ = temas.leer_temas("3 | proyecto ficticio\n6 | otra cosa\n6 | una más")
    t = T()

    def avance(docs, _p):
        t.parar = True
    r = temas.buscar(t, nucleo.conectar, con, ts, "2099-01-01", "2099-12-31", al_avanzar=avance)
    assert len(r["documentos"]) == 31 and r["sin_hacer"] == ["otra cosa", "una más"]
    assert any("Se cortó" in p for p in r["problemas"])
    assert [x.nombre() for x in temas.faltan(ts, "2099-01-01", "2099-12-31", con.url)] == ["otra cosa", "una más"]
    r = temas.buscar(T(), nucleo.conectar, con, ts, "2099-01-01", "2099-12-31")
    assert len(r["documentos"]) == 31 and not r["sin_hacer"]


def test_tema_muy_general_avisa_que_no_trajo_todo(con, monkeypatch):
    from app import nucleo, temas
    monkeypatch.setattr(temas, "MAX_PAGINAS", 1)
    ts, _ = temas.leer_temas("3 | proyecto ficticio")
    r = temas.buscar(T(), nucleo.conectar, con, ts, "2099-01-01", "2099-12-31")
    assert len(r["documentos"]) == 30 and any("solo las primeras 1 páginas" in p for p in r["problemas"])
    assert not temas.faltan(ts, "2099-01-01", "2099-12-31", con.url)


def test_ventana_varios_temas(monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    pytest.importorskip("PySide6")
    from app import temas, ventana
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    d = ventana.DialogoTemas(w, "https://x/")
    assert len(d.lista()[0]) == 15 and d.fechas()[0] == "2023-01-01"
    d.e_persona.setText("Persona Uno")
    ts, malas = d.lista()
    assert len(ts) == 17 and ts[0].de == "Persona Uno" and ts[1].para == "Persona Uno" and not malas
    d.e_temas.setPlainText("sin barra")
    ok = d.botones.button(ventana.QDialogButtonBox.StandardButton.Ok)
    assert "No entiendo" in d.l_cuanto.text() and not ok.isEnabled()
    abiertos, avisos = [], []
    monkeypatch.setattr(w, "abrir", abiertos.append)
    monkeypatch.setattr(w, "aviso", avisos.append)
    doc = {"id": "1", "numero": "A-1", "fecha": "2099-01-01", "asunto": "Proyecto", "de": "Uno", "para": "Dos",
           "lo_tienen": []}
    w._empezar()
    assert not w.b_temas.isEnabled()
    w._listo_temas({"documentos": temas.juntar([(ts[0], [doc])]), "problemas": [], "sin_hacer": ["otra"],
                    "temas": ts, "cuantos": [(ts[0].nombre(), ts[0].informes, [doc])], "desde": "2099-01-01",
                    "hasta": "2099-12-31", "url": "https://x/"})
    assert w.tabla.rowCount() == 1 and w.b_temas.isEnabled() and Path(abiertos[0]).exists() and "Faltó" in avisos[0]
    # al detener, la ventana vuelve a quedar lista (antes el botón «Buscar» se quedaba apagado)
    w._empezar()
    w.parar()
    w._refrescar_parcial()
    assert w.b_buscar.isEnabled() and not w.b_parar.isEnabled()
    w.close()
    app.processEvents()
