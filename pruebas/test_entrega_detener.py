"""Error 11 (revisión 2026-12-22): no había cómo detener la creación de la carpeta de entrega.
Ahora «Detener» para en el documento siguiente y no deja nada a medias."""
import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from pruebas.test_entrega import _docx, _pdf
from salida.entrega import crearEntrega


def _escenario(tmp_path):
    origen = tmp_path / "convenio"
    _pdf(origen / "2019-10-26_Acta_de_asamblea.pdf", texto="acta")
    _pdf(origen / "2021-01-20_Certificacion_000056.pdf", texto="cert")
    _pdf(origen / "2022-03-01_Oficio_15.pdf", texto="oficio")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Acta asamblea", "26/10/2019", "2019-10-26_Acta_de_asamblea.pdf", ""],
                ["2", "Certificación", "20/01/2021", "2021-01-20_Certificacion_000056.pdf", ""],
                ["3", "Oficio", "01/03/2022", "2022-03-01_Oficio_15.pdf", ""]])
    return origen, idx


def _paraDespuesDe(n):
    veces = {"n": 0}

    def cancelado():
        veces["n"] += 1
        return veces["n"] > n
    return cancelado


def test_detener_carpeta_nueva_no_deja_nada(tmp_path):
    from salida.entrega import EntregaDetenida
    origen, idx = _escenario(tmp_path)
    antes = sorted(p.relative_to(origen) for p in origen.rglob("*"))
    with pytest.raises(EntregaDetenida):
        crearEntrega(idx, [origen], tmp_path / "ENTREGA", cancelado=_paraDespuesDe(1))
    assert not (tmp_path / "ENTREGA").exists()                     # nada a medias
    assert sorted(p.relative_to(origen) for p in origen.rglob("*")) == antes   # originales intactos


def test_detener_al_actualizar_deja_la_anterior_igual(tmp_path):
    from salida.entrega import EntregaDetenida
    origen, idx = _escenario(tmp_path)
    r = crearEntrega(idx, [origen], tmp_path / "ENTREGA")
    antes = {p.name: p.read_bytes() for p in r["carpeta"].rglob("*") if p.is_file()}
    _pdf(origen / "2023-01-01_Oficio_nuevo.pdf", texto="nuevo")
    with pytest.raises(EntregaDetenida):
        crearEntrega(idx, [origen], tmp_path / "ENTREGA", cancelado=_paraDespuesDe(1))
    despues = {p.name: p.read_bytes() for p in (tmp_path / "ENTREGA").rglob("*") if p.is_file()}
    assert despues == antes
    assert [p.name for p in tmp_path.iterdir() if p.name.endswith(".nuevo")] == []   # sin restos


def test_pantalla_tiene_detener(tmp_path):
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    import gui.entrega as ge
    w = ge.PantallaEntrega()
    assert w.b_detener.text() == "Detener" and not w.b_detener.isEnabled()
    w._alDetener("Se detuvo. No se cambió nada.")
    assert w.b_crear.isEnabled() and "Se detuvo" in w.lbl.text()
