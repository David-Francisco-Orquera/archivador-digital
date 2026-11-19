"""Hojas del convenio: firmas en página impar y la hoja anterior llena (sin Word)."""
from __future__ import annotations

import sys
from pathlib import Path

import docx
import pytest

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI.parent))
sys.path.insert(0, str(AQUI))

from conv import hojas  # noqa: E402
from conv.configuracion import POR_DEFECTO  # noqa: E402
from conv.generador import generar  # noqa: E402
from conv.paginado import Paginador, archivo_fuente  # noqa: E402
from conv.preparar import preparar  # noqa: E402
from test_generador import crear_dtc  # noqa: E402

hay_letras = archivo_fuente("Times New Roman", False, False) is not None


def test_elige_hoja_par_y_llena():
    # posición calculada del final (en hojas) según la escala: sin ajuste termina en la 9 (firmas en la 10)
    tabla = [(s, 8.3 + (s - 1) * 2.0) for s in hojas.ESCALAS]
    op = hojas._elegir(tabla, "calculo")
    assert op.pagina % 2 == 0 and 0.78 <= op.llenado <= 0.95
    assert op.pagina == 10 or op.pagina == 8
    # si ya está bien, casi no se toca
    tabla = [(s, 9.9 + (s - 1) * 2.0) for s in hojas.ESCALAS]
    op = hojas._elegir(tabla, "calculo")
    assert op.pagina == 10 and abs(op.s - 1) <= 0.05


@pytest.mark.skipif(not hay_letras, reason="no hay letras para medir")
def test_ajuste_sin_word(tmp_path, monkeypatch):
    monkeypatch.setenv("GENERADOR_MEDIDOR", "ninguno")
    dtc = crear_dtc(tmp_path / "dtc.docx")
    salida = generar(preparar(dtc), dict(POR_DEFECTO), dtc, tmp_path / "conv.docx")
    r = hojas.ajustar(salida)
    assert r["metodo"] == "cálculo del programa"
    m = Paginador(docx.Document(str(salida))).medir()
    assert m.pagina_final % 2 == 0 and m.paginas == m.pagina_final + 1  # firmas en impar, sin hoja en blanco
    assert m.llenado_final >= 0.5
    assert r["paginas"] == m.paginas and r["impar"]


@pytest.mark.skipif(not hay_letras, reason="no hay letras para medir")
def test_espaciado_parejo(tmp_path):
    dtc = crear_dtc(tmp_path / "dtc.docx")
    salida = generar(preparar(dtc), dict(POR_DEFECTO), dtc, tmp_path / "conv.docx")
    doc = docx.Document(str(salida))
    esp = hojas.Espaciador(doc)
    alto = []
    for s in (0.8, 1.0, 1.3):
        esp.aplicar(s)
        m = Paginador(doc).medir()
        alto.append(m.pagina_final - 1 + m.llenado_final)
    assert alto[0] < alto[1] < alto[2]  # más escala, más alto
