"""Pruebas de Revisar escaneado (salida/escaneado.py y gui/escaneado.py).

Los PDF de prueba llevan texto digital, asi la comparacion se prueba sin OCR."""
from __future__ import annotations

import random

import openpyxl
import pymupdf as fitz
import pytest

from salida.escaneado import (ESTA, FALTA, INCOMPLETO, NO_COMPARABLE, juntarFaltantes, rangos,
                              revisarEscaneado)

MEMBRETE = ("GOBIERNO AUTONOMO DESCENTRALIZADO MUNICIPAL SAN MIGUEL DE IBARRA "
            "Direccion de Participacion Ciudadana Ibarra Ecuador www.ibarra.gob.ec")
_VOCAB = ("convenio transferencia recursos parroquia obra adoquinado calle comunidad proyecto "
          "presupuesto participativo certificacion partida fiscalizacion contratista anticipo "
          "planilla avance informe tecnico juridico financiero aprobacion concejo resolucion "
          "prefectura vialidad alcantarillado agua potable cancha cubierta mantenimiento barrio "
          "dirigentes asamblea socializacion acta entrega recepcion definitiva provisional garantia "
          "poliza liquidacion saldo devolucion cronograma ampliacion plazo memorando oficio "
          "solicitud respuesta pedido documento habilitante analisis revision cumplimiento").split()


def _palabra(rnd) -> str:
    return "".join(rnd.choice("bcdfglmnprstv") + rnd.choice("aeiou") for _ in range(rnd.randint(2, 4)))


def _texto(semilla: int, n: int = 140) -> str:
    """Como un documento real: palabras comunes de todos los oficios + las propias del tema."""
    rnd = random.Random(semilla)
    propias = [_palabra(rnd) for _ in range(40)]
    return " ".join(rnd.choice(propias) if rnd.random() < 0.4 else rnd.choice(_VOCAB)
                    for _ in range(n)) + f" referencia {1000 + semilla * 37}"


def _pdf(ruta, paginas):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    d = fitz.open()
    for t in paginas:
        p = d.new_page()
        p.insert_textbox(fitz.Rect(50, 50, 560, 800), t, fontsize=9)
    d.save(ruta)


def _paginas(doc: int, n: int) -> list[str]:
    return [f"{MEMBRETE}\n{_texto(doc * 100 + k)}" for k in range(n)]


@pytest.fixture
def entrega(tmp_path):
    c = tmp_path / "ENTREGA_999-GPI-PS-2020"
    _pdf(c / "01 - 12 sep 2022 - Acta 15-2022.pdf", _paginas(1, 2))
    _pdf(c / "02 - 03 feb 2021 - Oficio GPI-2021-0006-O.pdf", _paginas(2, 1))
    _pdf(c / "03 - 28 ene 2021 - Comprobante 0116.pdf", _paginas(3, 3))
    _pdf(c / "04 - 20 ene 2021 - Memorando PCIS-2021-00111-M.pdf", _paginas(4, 1))
    _pdf(c / "05 - 23 dic 2020 - Convenio 999-GPI-PS-2020.pdf", _paginas(5, 4))
    _pdf(c / "06 - 09 dic 2020 - Informe.pdf", [""])   # solo imagen: no se puede comparar
    return c


def test_dice_cuales_faltan_e_incompletos(entrega, tmp_path):
    esc = _paginas(5, 4)[::-1][:3]          # convenio: 3 de 4 paginas y en desorden
    esc += _paginas(1, 2) + _paginas(4, 1)  # acta completa y memorando
    esc += [f"{MEMBRETE}\n{_texto(77)}"]    # una hoja que no es de la carpeta
    _pdf(tmp_path / "escaneo.pdf", esc)
    r = revisarEscaneado(tmp_path / "escaneo.pdf", carpeta=entrega, config={})
    estado = {e.numero: e for e in r["esperados"]}
    assert estado["01"].estado == ESTA and estado["01"].paginasEscaneo() == [3, 4]
    assert estado["04"].estado == ESTA
    assert estado["02"].estado == FALTA and estado["03"].estado == FALTA
    assert estado["05"].estado == INCOMPLETO and "Faltan 1 de 4" in estado["05"].detalle
    assert estado["06"].estado == NO_COMPARABLE
    assert r["resumen"]["Faltan"] == 2 and r["resumen"]["Páginas sin identificar"] == 1
    assert r["paginas"][6].documento == "" and "No coincide" in r["paginas"][6].nota
    # informe al lado del escaneado
    wb = openpyxl.load_workbook(r["informe"])
    filas = list(wb["Documentos"].iter_rows(values_only=True))
    assert filas[1][2] == FALTA
    assert {"Documentos", "Páginas del escaneado", "Resumen"} <= set(wb.sheetnames)


def test_dos_copias_piden_dos_copias(tmp_path):
    c = tmp_path / "entrega"
    _pdf(c / "08-1 - Acta 39-2020.pdf", _paginas(8, 1))
    _pdf(c / "08-2 - Acta 39-2020.pdf", _paginas(8, 1))
    _pdf(tmp_path / "esc.pdf", _paginas(8, 1))
    r = revisarEscaneado(tmp_path / "esc.pdf", carpeta=c, config={})
    estados = sorted(e.estado for e in r["esperados"])
    assert estados == sorted([ESTA, FALTA])


def test_escaneado_dentro_de_la_carpeta_no_se_cuenta(entrega):
    _pdf(entrega / "escaneo.pdf", _paginas(2, 1))
    r = revisarEscaneado(entrega / "escaneo.pdf", carpeta=entrega, config={})
    assert all(e.nombre != "escaneo.pdf" for e in r["esperados"])
    assert r["informe"].parent == entrega.parent   # el informe no se graba en el CD


def test_fisicos_del_informe_se_buscan_por_numero(entrega, tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Entrega"
    ws.append(["N.º índice", "Documento", "Fecha", "Archivo del índice", "Estado"])
    ws.append(["40", "Acta de inicio de obra del contrato 041-GPI-PS-2021", "27/10/2021",
               "27058199.pdf", "Físico - falta escanear"])
    ws.append(["39", "Reporte BCE del anticipo (USD 50.644,53)", "25/10/2021", "2585.pdf",
               "No encontrado"])
    ws.append(["1", "Algo copiado", "", "x.pdf", "Copiado"])
    wb.save(str(entrega) + "_INFORME.xlsx")
    acta = (f"{MEMBRETE}\nACTA DE INICIO DE OBRA\nContrato Nro. 041-GPI-PS-2021\n"
            f"Ibarra, 27 de octubre de 2021\n{_texto(9999, 60)}")
    _pdf(tmp_path / "esc.pdf", _paginas(1, 2) + [acta])
    r = revisarEscaneado(tmp_path / "esc.pdf", carpeta=entrega, config={})
    e = {x.numero: x for x in r["esperados"]}
    assert e["Índ. 40"].estado == ESTA and e["Índ. 40"].paginasEscaneo() == [2]
    assert e["Índ. 39"].estado == FALTA
    assert "Índ. 1" not in e


def test_juntar_faltantes(entrega, tmp_path):
    _pdf(tmp_path / "esc.pdf", _paginas(5, 3) + _paginas(1, 2))
    r = revisarEscaneado(tmp_path / "esc.pdf", carpeta=entrega, config={})
    ruta, no = juntarFaltantes(r)
    with fitz.open(ruta) as d:
        # faltan 02 (1 pag), 03 (3 pags), 04 (1 pag) y la pagina 4 del convenio
        assert d.page_count == 6
    assert no == []


def test_cache_evita_repetir_ocr(tmp_path, monkeypatch):
    """Una pagina solo imagen se lee una vez; la segunda revision usa el cache."""
    from salida import escaneado as m
    img = fitz.open()
    p = img.new_page()
    p.insert_image(p.rect, pixmap=fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 40, 40), 0))
    img.save(tmp_path / "solo_imagen.pdf")
    llamadas = []

    monkeypatch.setattr(m, "_ocrImagen",
                        lambda *a, **k: llamadas.append(1) or ("texto leido por ocr " * 5, 90.0))
    monkeypatch.setattr("ocr.motor_ocr.MotorOCR", lambda cfg: object())
    cache = m.CacheOcr(tmp_path / "cache.json")
    assert m.textoPaginas(tmp_path / "solo_imagen.pdf", {}, cache)[0][0].startswith("texto leido")
    cache2 = m.CacheOcr(tmp_path / "cache.json")
    assert m.textoPaginas(tmp_path / "solo_imagen.pdf", {}, cache2)[0][0].startswith("texto leido")
    assert len(llamadas) == 1


def test_rangos():
    assert rangos([1, 2, 3, 7, 9, 10]) == "1-3, 7, 9-10"
    assert rangos([]) == ""


def test_pantalla_revisar_escaneado(entrega, tmp_path):
    import os
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from gui.escaneado import PantallaEscaneado
    _pdf(tmp_path / "esc.pdf", _paginas(1, 2))
    p = PantallaEscaneado()
    p.e_escaneado.setText(str(tmp_path / "esc.pdf"))
    p.e_lista.setText(str(entrega))
    p._revisar()
    import time
    fin = time.time() + 30
    while (p.ocupado() or p.tabla.rowCount() == 0) and time.time() < fin:
        app.processEvents()
        time.sleep(0.02)
    assert p.tabla.rowCount() == 6
    assert p.tabla.item(0, 2).text() == FALTA
    assert "FALTAN 4" in p.lbl.text()
    p.close()
    p.deleteLater()
