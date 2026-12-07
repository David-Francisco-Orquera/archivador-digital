"""Pruebas del informe Word de liquidacion y cierre (salida/informe_cierre.py), armado desde el
Excel REGISTRO MAESTRO que crea salida/maestro_cierre.py."""
from __future__ import annotations

import datetime as dt
import os

import docx
import openpyxl
import pytest

from pruebas.test_maestro_cierre import paquete  # noqa: F401  (fixture)
from pruebas.test_paquete_cierre import _pdf
from salida.informe_cierre import (Evaluador, finDePlazo, generarInforme, leerMaestro, sumarMeses,
                                   usd)
from salida.maestro_cierre import MODALIDAD_B, crearMaestro
from salida.paquete_cierre import armarPaquete

HOY = dt.date(2026, 11, 30)


def _texto(ruta) -> str:
    d = docx.Document(str(ruta))
    partes = [p.text for p in d.paragraphs]
    for t in d.tables:
        for fila in t.rows:
            partes.extend(c.text for c in fila.cells)
    return "\n".join(partes)


def test_utilidades():
    assert usd(231000) == "231.000,00" and usd(None) == ""
    assert sumarMeses(dt.date(2020, 8, 31), 6) == dt.date(2021, 2, 28)
    fin, base = finDePlazo("ocho meses contados a partir de la suscripción", dt.date(2020, 8, 24), None)
    assert fin == dt.date(2021, 4, 24) and "suscripción" in base
    fin, _ = finDePlazo("1 año contado desde la transferencia", dt.date(2020, 12, 23), dt.date(2021, 2, 2))
    assert fin == dt.date(2022, 2, 2)


def test_evaluador_calcula_formulas_sin_valor_guardado(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LIQ"
    ws["A1"], ws["A2"], ws["A3"] = 100, 50.5, "=SUM(A1:A2)"
    ws["A4"] = "=IF(A3>100,ROUND(A3-A1,2),0)"
    ws["A5"] = "=IFERROR(A1/0,7)"
    wb.save(tmp_path / "f.xlsx")       # recien creado: sin valores calculados guardados
    ev = Evaluador(openpyxl.load_workbook(tmp_path / "f.xlsx"),
                   openpyxl.load_workbook(tmp_path / "f.xlsx", data_only=True))
    assert ev.valor("LIQ", "A3") == pytest.approx(150.5)
    assert ev.valor("LIQ", "A4") == pytest.approx(50.5)
    assert ev.valor("LIQ", "A5") == 7


def test_informe_modalidad_a(paquete, tmp_path):  # noqa: F811
    excel = crearMaestro(paquete, tmp_path / "33-PSM-2020_00_REGISTRO-MAESTRO.xlsx")
    m = leerMaestro(excel)
    assert m["convenio"] == "33-PSM-2020" and m["modalidad"] == "A" and m["monto"] == 231000
    r = generarInforme(excel, elaborado_por=["Ing. Prueba", "Técnico"], hoy=HOY)
    assert r["informe"].name == "33-PSM-2020_INFORME_TECNICO_ECONOMICO_borrador.docx"
    assert r["modalidad"] == "A" and r["marcadores"] >= 5
    t = _texto(r["informe"])
    assert "CONVENIO NRO. 33-PSM-2020" in t and "DATOS GENERALES" in t
    assert "GAD Parroquial Rural de Ambuquí" in t and "231.000,00" in t
    assert "LIQUIDACIÓN DE PLAZOS" in t.upper() and "24/08/2020" in t
    assert "[R1" in t                                       # lo que hay que redactar va marcado
    assert "Elaborado por: Ing. Prueba" in t and "30/11/2026" in t
    # el encabezado de la plantilla lleva el numero del convenio
    d = docx.Document(str(r["informe"]))
    cab = " ".join(p.text for s in d.sections for p in s.header.paragraphs)
    assert "33-PSM-2020" in cab and "{{" not in cab
    # el texto para Claude trae solo los marcadores y sus datos
    md = r["redaccion"].read_text(encoding="utf-8")
    assert md.startswith("# Redacción pendiente") and "## R1 " in md and ".." not in md.split("\n")[3]
    assert len(md) < 40000


def test_no_pisa_un_informe_editado(paquete, tmp_path):  # noqa: F811
    excel = crearMaestro(paquete, tmp_path / "m.xlsx")
    a = generarInforme(excel, hoy=HOY)["informe"]
    assert generarInforme(excel, hoy=HOY)["informe"] == a          # sin tocar: se reemplaza
    os.utime(a, ns=(a.stat().st_atime_ns, a.stat().st_mtime_ns + 5_000_000_000))
    b = generarInforme(excel, hoy=HOY)["informe"]
    assert b.name.endswith("_borrador_2.docx") and a.exists()
    assert "[R" in _texto(b)                                       # sin "elaborado por": marcador


def test_informe_modalidad_b(tmp_path):
    c = tmp_path / "179-GPI-PS-2020"
    _pdf(c / "c.pdf", ["CONVENIO DE COOPERACIÓN INTERINSTITUCIONAL\nIbarra, 23 de diciembre de 2020\n"
                       "entre el GAD Municipal y el Gobierno Provincial de Imbabura por USD 15.395,44"])
    excel = crearMaestro(armarPaquete([c], {}), tmp_path / "m.xlsx", modalidad=MODALIDAD_B)
    r = generarInforme(excel, hoy=HOY)
    assert r["modalidad"] == "B"
    t = _texto(r["informe"])
    assert "COOPERACIÓN INTERINSTITUCIONAL" in t and "Gobierno Provincial" in t


def test_excel_equivocado(tmp_path):
    wb = openpyxl.Workbook()
    wb.save(tmp_path / "otro.xlsx")
    with pytest.raises(Exception):
        generarInforme(tmp_path / "otro.xlsx", hoy=HOY)


def test_pantalla_paso2(paquete, tmp_path, monkeypatch):  # noqa: F811
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    import gui.paquete as gp
    monkeypatch.setattr(gp, "guardar_json", lambda *a, **k: None)
    p = gp.PantallaPaquete()
    p.e_excel.setText(str(crearMaestro(paquete, tmp_path / "m.xlsx")))
    p.e_elaborado.setText("Ing. Prueba; Técnico")
    p._generarInforme()
    assert p.informe and p.informe["informe"].is_file()
    assert p.b_abrir_inf.isEnabled() and "amarillo" in p.lbl_inf.text()
    p._copiarRedaccion()
    assert app.clipboard().text().startswith("# Redacción pendiente")
