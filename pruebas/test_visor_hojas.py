"""En la revisión, el archivo que David elige se ve enseguida en el visor y se puede dejar una sola hoja
(o varias) sin salir de ahí (David 2026-12-28)."""
from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest

from pruebas.test_entrega import _docx
from pruebas.test_principales_no_indirecta import _pdf
from salida.entrega import EXTRAIDO, FALTANTES, crearEntrega
from salida.memoria_entrega import MemoriaEntrega

CONV = "013-PSM-2023"
CERT, OFICIO = "Certificación de Secretaría General", "Oficio Nro. 062-GAD-2023"


def _mem(tmp_path):
    return MemoriaEntrega(tmp_path / "datos" / "m.json")


def _texto(ruta):
    with fitz.open(str(ruta)) as d:
        return [p.get_text().split("\n")[0] for p in d]


@pytest.fixture
def caso(tmp_path):
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    from gui.entrega import COLOR
    from gui.vista_entrega import VistaEntrega
    o = tmp_path / "convenio"
    _pdf(o / "oficio_062.pdf", ["Oficio Nro. 062-GAD-2023\nIbarra, 12 de febrero de 2023\nTexto.", "Anexo uno",
                                "Anexo dos"])
    _pdf(tmp_path / "Descargas" / "escaneado.pdf", [f"Papel {i}" for i in range(1, 31)])
    idx = tmp_path / "indice.docx"
    _docx(idx, [["1", OFICIO, "12/02/2023", "oficio_062.pdf", ""], ["2", CERT, "", "No ubicado", ""]],
          convenio=CONV)

    class C:
        archivo = tmp_path / "Descargas" / "escaneado.pdf"
        decididos: dict = {}

        def entrega(self):
            self.r = crearEntrega(idx, [o], tmp_path / "E", memoria=_mem(tmp_path))
            self.filas = {x.entrada.documento: x for x in self.r["resultados"]}
            self.decididos = {}
            return self.filas

        def ventana(self, doc):
            v = VistaEntrega(self.r["resultados"], COLOR, self.r["carpeta"], convenio=CONV,
                             memoria=_mem(tmp_path), decididos=self.decididos)
            v.irADocumento(self.filas[doc])
            return v
    c = C()
    c.entrega()
    return c


def test_el_archivo_elegido_se_ve_y_se_deja_una_hoja(caso, tmp_path):
    x = caso.filas[CERT]
    assert x.estado in FALTANTES
    v = caso.ventana(CERT)
    assert not v._piezas and not v.b_abrir.isEnabled()
    v._usarArchivos(x, [caso.archivo])
    assert [z.ruta for z in v._piezas] == [caso.archivo] and "escaneado.pdf · 30 hoja(s)" in v.lbl_archivo.text()
    assert v.b_abrir.isEnabled() and v._actual() is x                 # se queda en la fila
    z = v._piezas[0]
    assert z.dibujadas == 25 and z.botones[2][0].text() == "Solo esta hoja"
    z.botones[2][0].click()                                           # la hoja 3
    assert _mem(tmp_path).elegido(CONV, CERT)["hojas"] == [2]
    assert "quitar" in z.botones[2][0].text() and z.botones[4][0].text() == "Sumar esta hoja"
    assert v.e_hojas.text() == "3" and "solo hoja(s) 3" in v.lbl_decidido.text()

    f = caso.entrega()[CERT]
    assert f.estado == EXTRAIDO and _texto(f.destino) == ["Papel 3"]
    assert "Solo la hoja 3 de 30 de «escaneado.pdf»" in f.observacion
    assert len(_texto(caso.archivo)) == 30                            # el original queda entero
    v = caso.ventana(CERT)                                            # ya aplicado: se ve lo entregado
    assert v._piezas[0].ruta == f.destino


def test_varias_hojas_escritas_y_volver_a_todo(caso, tmp_path):
    from PySide6.QtCore import Qt
    from PySide6.QtTest import QTest
    v = caso.ventana(CERT)
    v._usarArchivos(caso.filas[CERT], [caso.archivo])
    pulsados = []
    v.b_agregar.clicked.disconnect()
    v.b_agregar.clicked.connect(lambda: pulsados.append(1))
    v.show()
    v.e_hojas.setFocus()
    v.e_hojas.setText("2, 28-29")                                     # más allá de las 25 dibujadas
    QTest.keyClick(v.e_hojas, Qt.Key_Return)
    assert _mem(tmp_path).elegido(CONV, CERT)["hojas"] == [1, 27, 28] and not pulsados
    assert _texto(caso.entrega()[CERT].destino) == ["Papel 2", "Papel 28", "Papel 29"]

    v = caso.ventana(CERT)
    v._usarArchivos(caso.filas[CERT], [caso.archivo])
    v.e_hojas.setText("40")
    v._hojasEscritas()
    assert "de 1 a 30" in v.lbl_hojas.text()                          # esa hoja no existe: no cambia nada
    v.e_hojas.setText("5")
    v._hojasEscritas()
    v.b_todas.click()
    assert "hojas" not in _mem(tmp_path).elegido(CONV, CERT)
    assert len(_texto(caso.entrega()[CERT].destino)) == 30


def test_ver_mas_hojas(caso):
    from PySide6.QtWidgets import QPushButton
    v = caso.ventana(CERT)
    v._usarArchivos(caso.filas[CERT], [caso.archivo])
    mas = next(b for b in v.hojas.findChildren(QPushButton) if b.text().startswith("Ver más"))
    mas.click()
    assert v._piezas[0].dibujadas == 30 and 29 in v._piezas[0].botones


def test_una_hoja_de_lo_que_ya_se_entrego(caso, tmp_path):
    """Sin elegir otro archivo: el oficio se entregó con sus anexos y solo hace falta la primera hoja."""
    assert len(_texto(caso.filas[OFICIO].destino)) == 3
    v = caso.ventana(OFICIO)
    v._piezas[0].botones[0][0].click()
    f = caso.entrega()[OFICIO]
    assert len(_texto(f.destino)) == 1 and _texto(f.destino)[0].startswith("Oficio Nro. 062")
    # y de lo ya recortado se sabe a qué hoja del original corresponde
    m = _mem(tmp_path)
    m.elegirHojas(CONV, OFICIO, f.origen, lambda p: "", [1, 2])
    assert m.guardar()
    f = caso.entrega()[OFICIO]
    v = caso.ventana(OFICIO)
    assert sorted(v._piezas[0].botones) == [1, 2]


def test_documento_partido_una_hoja_de_cada_archivo(caso, tmp_path):
    otro = tmp_path / "Descargas" / "firmas.pdf"
    _pdf(otro, ["Portada", "Firmas"])
    x = caso.filas[CERT]
    v = caso.ventana(CERT)
    v._usarArchivos(x, [caso.archivo, otro])
    assert [z.ruta for z in v._piezas] == [caso.archivo, otro]        # se ven los dos
    v._piezas[0].botones[0][0].click()
    v._piezas[1].botones[1][0].click()
    r = caso.entrega()
    del r
    partes = [y for y in caso.r["resultados"] if y.entrada.documento == CERT]
    assert sorted(_texto(y.destino)[0] for y in partes) == ["Firmas", "Papel 1"]


def test_elegir_archivo_quita_no_aplica(caso, tmp_path):
    m = _mem(tmp_path)
    m.marcarNoAplica(CONV, CERT, "x")
    m.decidir(CONV, CERT, "usar", caso.archivo, "h")
    assert m.noAplica(CONV, CERT) is None


def test_hojas_de_texto():
    from gui.vista_entrega import hojasDeTexto
    assert hojasDeTexto("3, 5-7", 9) == [2, 4, 5, 6] and hojasDeTexto("1 y 2", 9) == [0, 1]
    assert hojasDeTexto("", 9) == [] and hojasDeTexto("0", 9) is None and hojasDeTexto("8-12", 9) is None
    assert hojasDeTexto("hola", 9) is None
