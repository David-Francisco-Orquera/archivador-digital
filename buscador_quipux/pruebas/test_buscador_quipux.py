"""Pruebas del Buscador de Quipux con un Quipux FICTICIO. Correr: python -m pytest buscador_quipux/pruebas -q"""
import sys
from pathlib import Path

import pytest

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        sys.path.insert(0, str(arriba / "biblioteca" / "pruebas"))
        break

from test_navegadores import QuipuxFalso  # noqa: E402


@pytest.fixture(autouse=True)
def trabajo(tmp_path, monkeypatch):
    monkeypatch.setenv("BUSCADOR_DE_QUIPUX_DATOS", str(tmp_path / "trabajo"))
    from piezas import rutas
    rutas.NOMBRE = "Buscador de Quipux"


class Nav:
    def __init__(self, tab):
        self.t = tab

    def pestanas(self):
        return [{"url": "https://docs3.ibarra.gob.ec:8056/index_frames.php", "tab": self.t}]


class T:
    parar = False

    def __init__(self):
        self.avisos = []

    def avisar(self, i, n, texto=""):
        self.avisos.append(texto)


def test_buscar_tema_personas_recorrido_y_excel(tmp_path, monkeypatch):
    import openpyxl
    from app import nucleo
    from piezas import quipux as Q
    monkeypatch.setattr(Q, "PAUSA", 0)
    tab = QuipuxFalso()
    con = Q.Conexion(navegador=Nav(tab))
    c = Q.Consulta(texto="proyecto ficticio", desde="2099-01-01", hasta="2099-12-31")
    t = T()
    r = nucleo.buscar(t, lambda: con, c)
    assert len(r["documentos"]) == 31 and not r["problemas"] and Path(r["ruta"]).exists()
    assert any("Año 2099" in a for a in t.avisos)
    # búsqueda guardada y se puede volver a abrir
    viejas = nucleo.busquedas_anteriores()
    assert len(viejas) == 1 and nucleo.leer_busqueda(viejas[0])["consulta"].texto == "proyecto ficticio"
    # filtrar sin volver a Quipux (sin tildes ni mayúsculas)
    assert len(nucleo.filtrar(r["documentos"], "FIRMA actas")) == 1
    assert len(nucleo.filtrar(r["documentos"], "")) == 31
    # quién aparece más: el que firma primero
    gente = nucleo.personas(r["documentos"])
    assert gente[0]["persona"] == "Persona Uno (IMI)" and gente[0]["firma"] == 31
    d = next(x for x in r["documentos"] if x["numero"] == "IMI-X-2099-0500-M")
    rec = nucleo.traer_recorridos(t, con, [d])
    assert rec[d["id"]][0]["para"] == "Persona Tres"
    assert any(g["persona"] == "Persona Tres" and g["recorrido"] == 1 for g in nucleo.personas(r["documentos"], rec))
    x = nucleo.guardar_excel(c, r["documentos"], rec, tmp_path / "q.xlsx")
    wb = openpyxl.load_workbook(x)
    assert wb.sheetnames == ["RESUMEN", "TRAMITES", "DOCUMENTOS", "PERSONAS", "RECORRIDOS", "BUSQUEDA"]
    assert "31 documento" in wb["RESUMEN"]["A2"].value and wb["TRAMITES"].max_row >= 2
    assert wb["DOCUMENTOS"].max_row == 32 and wb["RECORRIDOS"]["E2"].value == "Persona Tres"


def test_si_se_detiene_guarda_lo_que_trajo(monkeypatch):
    from app import nucleo
    from piezas import quipux as Q
    monkeypatch.setattr(Q, "PAUSA", 0)
    tab = QuipuxFalso()
    con = Q.Conexion(navegador=Nav(tab))
    t = T()
    c = Q.Consulta(texto="proyecto ficticio", desde="2098-01-01", hasta="2099-12-31")

    def avance(d, p):
        t.parar = True                        # se pulsa «Detener» después del primer año
    r = nucleo.buscar(t, con, c, al_avanzar=avance)
    assert len(r["documentos"]) == 31 and any("Se cortó" in p for p in r["problemas"])


def test_diagnostico_y_ventana(monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    w = ventana.Ventana()
    w.docs = [{"id": "1", "numero": "A-1", "fecha": "2099-01-01", "asunto": "Proyecto", "de": "Uno", "para": "Dos",
               "lo_tienen": ["Uno, AREA"]}]
    w.mostrar()
    assert w.tabla.rowCount() == 1 and w.t_personas.rowCount() >= 2
    w.e_filtro.setText("nada que ver")
    assert w.tabla.rowCount() == 0
    # 1.2: pestaña «Resumen e historia» y enlace «Ver sus documentos» de un trámite
    w.e_filtro.setText("")
    w.docs.append({"id": "2", "numero": "B-2", "fecha": "2099-02-01", "asunto": "Otra cosa distinta aqui", "de": "Tres",
                   "para": "Uno", "lo_tienen": ["Tres, OTRA"]})
    w.mostrar()
    w.pestanas.setCurrentIndex(1)
    assert "2 documento(s)" in w.t_resumen.toPlainText() and w._resumen and len(w._resumen["tramites"]) == 2
    from PySide6.QtCore import QUrl
    n = next(t.numero for t in w._resumen["tramites"] if t.docs[0]["numero"] == "A-1")
    w._enlace_resumen(QUrl(f"tramite:{n}"))
    assert w.pestanas.currentIndex() == 0 and w.tabla.rowCount() == 1 and w.b_todos.isVisibleTo(w)
    w.ver_todos()
    assert w.tabla.rowCount() == 2
    w.copiar_resumen()
    w.close()
    app.processEvents()
