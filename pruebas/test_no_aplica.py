"""«No aplica» (David 2026-12-22, convenio 013-PSM-2023): la fila 16 «Acta de Fiel Cumplimiento»
salía «No encontrado» aunque ese convenio no prevé esa acta (solo terminación y liquidación)."""
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from pruebas.test_entrega import _docx, _pdf
from salida.entrega import NO_APLICA, crearEntrega, resumenFinal
from salida.memoria_entrega import MemoriaEntrega

CONV = "013-PSM-2023"
ACTA = "Acta de Fiel Cumplimiento"


def _caso(tmp_path):
    origen = tmp_path / "convenio"
    _pdf(origen / "13-PSM-2023_01_05-04-2023_CONVENIO.pdf", texto="convenio")
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", "Convenio 013-PSM-2023", "05/04/2023", "13-PSM-2023_01_05-04-2023_CONVENIO.pdf", ""],
                ["16", ACTA, "", "Acta_fiel_cumplimiento.pdf", ""]], convenio=CONV)
    return origen, idx


def test_no_aplica_no_cuenta_como_faltante(tmp_path):
    origen, idx = _caso(tmp_path)
    mem = MemoriaEntrega(tmp_path / "datos" / "memoria_entrega.json")
    r0 = crearEntrega(idx, [origen], tmp_path / "E0", memoria=mem)
    assert {x.entrada.documento: x.estado for x in r0["resultados"]}[ACTA] == "No encontrado"   # antes

    mem.marcarNoAplica(CONV, ACTA, "El convenio solo prevé acta de terminación y de liquidación")
    assert mem.guardar()
    mem = MemoriaEntrega(tmp_path / "datos" / "memoria_entrega.json")      # se guardó en el disco
    r = crearEntrega(idx, [origen], tmp_path / "E1", memoria=mem)
    fila = next(x for x in r["resultados"] if x.entrada.documento == ACTA)
    assert fila.estado == NO_APLICA
    assert "solo prevé acta de terminación" in fila.observacion          # la observación va con el estado
    assert r["resumen"]["No encontrados"] == 0
    assert r["progreso"]["completo"] is True and not r["progreso"]["faltan"]
    assert not any("no se encontraron" in t for t in resumenFinal(r)["revisar"])


def test_quitar_no_aplica(tmp_path):
    mem = MemoriaEntrega(tmp_path / "m.json")
    mem.marcarNoAplica(CONV, ACTA, "x")
    mem.quitarNoAplica(CONV, ACTA)
    assert mem.noAplica(CONV, ACTA) is None and not mem.hayDecisiones(CONV)


def test_boton_no_aplica_en_la_revision(tmp_path):
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    from gui.entrega import COLOR
    from gui.vista_entrega import VistaEntrega
    origen, idx = _caso(tmp_path)
    mem = MemoriaEntrega(tmp_path / "m.json")
    r = crearEntrega(idx, [origen], tmp_path / "E", memoria=mem)
    filas = r["resultados"]
    v = VistaEntrega(filas, COLOR, r["carpeta"], convenio=CONV, memoria=mem)
    fila = next(x for x in filas if x.entrada.documento == ACTA)
    v.irADocumento(fila)
    assert v._actual() is fila and v.b_na.isEnabled()      # sin archivo igual se puede marcar
    v.e_comentario.setText("Solo acta de terminación y de liquidación")
    v.b_na.click()
    assert MemoriaEntrega(tmp_path / "m.json").noAplica(CONV, ACTA)["observacion"] == \
        "Solo acta de terminación y de liquidación"
    assert "Quitar" in v.b_na.text()
