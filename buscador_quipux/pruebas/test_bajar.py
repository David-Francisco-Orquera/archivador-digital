"""Bajar documentos y anexos (1.5), con un Quipux FICTICIO."""
import base64
import json
import re
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_buscador_quipux import Nav, QuipuxFalso, T, trabajo  # noqa: E402,F401

ANEXOS = """<table><tr id="tr_anexo_77_1"><td onclick="fjs_anexos_mostrar_detalle_archivo('77_1')"><b>matriz ficticia.xlsx</b>
</td><td><img onclick="anexos_descargar_archivo('77','77_1','0','download')"></td></tr><tr id="tr_anexo_detalle_77_1"><td>
detalle</td></tr><tr id='tr_anexo_77_2'><td onclick="fjs_anexos_mostrar_detalle_archivo('77_2')">video.mp4</td></tr></table>"""
PDF = b"%PDF-1.4 ficticio"


class QuipuxConArchivos(QuipuxFalso):
    """Además de buscar, entrega el PDF (solo con «ver» en algunos), la lista de anexos y los anexos."""
    malos = ()

    def evaluar(self, expr, espera=20, promesa=False):
        if "formulario" not in expr:
            if not self.sesion:
                self.pedidos.append("sin sesión")
                return {"ok": True, "status": 200, "data": "<html>login.php</html>"}
            return super().evaluar(expr, espera, promesa)
        args = json.loads("[" + re.search(r"\}\)\((\".*)\)\s*$", expr.strip(), re.S).group(1) + "]")
        url, cuerpo, binario, _maximo = args
        self.pedidos.append(url)
        r = {"ok": True, "status": 200, "url": url, "ct": "text/html", "cd": ""}
        if url.endswith("anexos/anexos_lista.php"):
            assert cuerpo.startswith("radi_nume=") and not binario
            return {**r, "data": ANEXOS}
        assert "anexos_descargar_archivo.php" in url and binario and cuerpo is None
        if "anex_codigo=77_1" in url:
            return {**r, "ct": "application/octet-stream", "cd": 'attachment; filename="matriz%20ficticia.xlsx"',
                    "data": base64.b64encode(b"datos").decode()}
        if "anex_codigo=77_2" in url:
            return {**r, "grande": True, "data": ""}
        if any(m in url for m in self.malos) or "tipo_descarga=download" in url or not self.sesion:
            return {**r, "data": base64.b64encode(b"<html>no</html>").decode()}
        return {**r, "ct": "application/pdf", "data": base64.b64encode(PDF).decode()}


@pytest.fixture
def con(monkeypatch):
    from piezas import quipux as Q
    monkeypatch.setattr(Q, "PAUSA", 0)
    tab = QuipuxConArchivos()
    c = Q.Conexion(navegador=Nav(tab))
    c.tab_falso = tab
    return c


def _buscado(con):
    """Una búsqueda ya guardada en la computadora: de ahí salen los documentos."""
    from app import nucleo
    from piezas import quipux as Q
    return nucleo.buscar(T(), con, Q.Consulta(texto="proyecto ficticio", desde="2099-01-01", hasta="2099-12-31"))


def test_leer_numeros_y_anexos():
    from app import bajar
    from piezas import quipux as Q
    assert bajar.leer_numeros("1. imi-x-2099-0001-m (de mayo), IMI-GECP-2099-01798-M;IMI-X-2099-0001-M\nnada 2099-12-31") == \
        ["IMI-X-2099-0001-M", "IMI-GECP-2099-01798-M"]
    a = Q.leer_anexos(ANEXOS)
    assert [(x["codigo"], x["nombre"], x["tipo"]) for x in a] == [("77_1", "matriz ficticia.xlsx", "0"),
                                                                 ("77_2", "video.mp4", "0")]
    assert Q.leer_anexos("") == []


def test_baja_pdf_y_anexos_y_no_repite(con):
    import openpyxl
    from app import bajar, nucleo
    _buscado(con)
    r = bajar.bajar(T(), nucleo.conectar, con, ["IMI-X-2099-0001-M", "IMI-X-2099-0500-M", "IMI-X-2099-9999-M"])
    assert r["sin"] == ["IMI-X-2099-9999-M"] and not r["faltan"] and not r["problemas"]
    assert [f["numero"] for f in r["fichas"]] == ["IMI-X-2099-0001-M", "IMI-X-2099-0500-M"]
    f = r["fichas"][0]
    assert f["pdf"] and f["archivos"] == ["IMI-X-2099-0001-M.pdf", "A01 matriz ficticia.xlsx"]
    assert "pesa más de 12 MB" in f["problemas"][0]
    z = zipfile.ZipFile(r["zips"][0])
    assert z.read("IMI-X-2099-0001-M/IMI-X-2099-0001-M.pdf") == PDF and "LISTA.xlsx" in z.namelist()
    with z.open("LISTA.xlsx") as x:
        wb = openpyxl.load_workbook(x)
    assert wb["BAJADOS"].max_row == 3 and "9999" in wb["AVISOS"]["A2"].value
    antes = len(con.tab_falso.pedidos)
    r = bajar.bajar(T(), nucleo.conectar, con, ["IMI-X-2099-0001-M"])
    assert r["fichas"][0]["pdf"] and not [p for p in con.tab_falso.pedidos[antes:] if "anexos/" in p]


def test_lo_que_firma_una_persona_solo_lista_salvo_que_se_pida(con, monkeypatch):
    from app import bajar, nucleo
    from piezas import quipux as Q
    docs = _buscado(con)["documentos"]
    docs[1]["estado"], docs[2]["estado"] = "Eliminado", "En Edicion"
    pedidas = []
    monkeypatch.setattr(Q, "buscar", lambda s, ruta, campos, c, **k: (pedidas.append(c), (docs[:5], []))[1])
    r = bajar.bajar(T(), nucleo.conectar, con, [docs[0]["numero"]], True, "Persona Uno", "2099-01-01", "2099-08-31")
    assert len(r["fichas"]) == 1 and len(r["lista"]) == 5               # solo lo pedido; lo demás, en la lista
    r = bajar.bajar(T(), nucleo.conectar, con, [docs[0]["numero"]], True, "Persona Uno", "2099-01-01", "2099-08-31",
                    True)
    assert pedidas[0].remitente == "Persona Uno" and pedidas[0].hasta == "2099-08-31"
    assert len(r["fichas"]) == 3 and len(r["lista"]) == 5
    assert len(r["fichas"][0]["archivos"]) == 2 and all(len(f["archivos"]) == 1 for f in r["fichas"][1:])


def test_si_se_cierra_la_sesion_sigue_donde_quedo(con):
    from app import bajar, nucleo
    numeros = [d["numero"] for d in _buscado(con)["documentos"][:8]]
    t = T()

    def avisar(i, n, texto=""):
        if i == 2:
            con.tab_falso.sesion = False
    t.avisar = avisar
    r = bajar.bajar(t, nucleo.conectar, con, numeros)
    assert any("sigue con lo que falta" in p for p in r["problemas"]) and r["faltan"] and r["zips"]
    assert sum(f["pdf"] for f in r["fichas"]) == 2 and con.sesion is None
    con.tab_falso.sesion = True
    r = bajar.bajar(T(), nucleo.conectar, con, numeros)
    assert len(r["fichas"]) == 8 and all(f["pdf"] for f in r["fichas"]) and not r["faltan"] and not r["problemas"]


def test_zip_en_partes_y_documento_que_no_sale(con, monkeypatch):
    from app import bajar, nucleo
    docs = _buscado(con)["documentos"][:4]
    con.tab_falso.malos = (f"radi_nume={docs[1]['id']}&",)
    monkeypatch.setattr(bajar, "MAX_ZIP", 9000)
    r = bajar.bajar(T(), nucleo.conectar, con, [d["numero"] for d in docs], False)
    malo = next(f for f in r["fichas"] if not f["pdf"])
    assert malo["numero"] == docs[1]["numero"] and "no entregó" in malo["problemas"][0]
    dentro = [n for z in r["zips"] for n in zipfile.ZipFile(z).namelist()]
    assert f"{malo['numero']}/pagina.html" in dentro and dentro.count("LISTA.xlsx") == 1
    zs = bajar.armar_zips(r["fichas"], [], [], [], [], maximo=1)
    assert len(zs) >= 2 and "parte 1 de" in zs[0].name


def test_ventana_bajar(monkeypatch, tmp_path):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    pytest.importorskip("PySide6")
    from app import ventana
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    d = ventana.DialogoBajar(w, [])
    ok = d.botones.button(ventana.QDialogButtonBox.StandardButton.Ok)
    assert not ok.isEnabled()
    d.e_numeros.setPlainText("IMI-X-2099-0001-M\nIMI-X-2099-0002-M")
    d.e_firma.setText("Persona Uno")
    assert ok.isEnabled() and "la lista de lo que firma" in d.l_cuanto.text() and "2 documento" in d.l_cuanto.text() and "Persona Uno" in d.l_cuanto.text()
    avisos, abiertos = [], []
    monkeypatch.setattr(w, "abrir", abiertos.append)
    monkeypatch.setattr(w, "aviso", avisos.append)
    w._listo_bajar({"fichas": [{"pdf": True}, {"pdf": False}], "zips": [tmp_path / "a.zip"], "sin": [], "faltan": [],
                    "problemas": []})
    assert "1 documentos bajados" in avisos[0] and "Sin PDF: 1" in avisos[0] and abiertos == [tmp_path]
    w._listo_bajar({"fichas": [], "zips": [], "sin": ["IMI-X-2099-0001-M"], "faltan": [], "problemas": []})
    assert "No se bajó" in avisos[1] and w.b_bajar.isEnabled()
    w.close()
    app.processEvents()
