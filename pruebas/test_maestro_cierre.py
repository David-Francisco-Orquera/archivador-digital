"""Pruebas del Excel REGISTRO MAESTRO pre-llenado (salida/maestro_cierre.py)."""
from __future__ import annotations

import datetime as dt
import shutil
import subprocess

import openpyxl
import pytest

from pruebas.test_paquete_cierre import CERTIFICACION, OFICIO, PLANILLA, _pdf
from salida.maestro_cierre import (MODALIDAD_A, MODALIDAD_B, crearMaestro, detectarModalidad,
                                   rutaLibre)
from salida.paquete_cierre import armarPaquete

CONVENIO = [
    "CONVENIO DE TRANSFERENCIA DE RECURSOS ECONÓMICOS\nCONVENIO Nro. 33-PSM-2020\n"
    "Ibarra, 24 de agosto de 2020\nComparecen el Gobierno Autónomo Descentralizado Municipal "
    "y el GAD Parroquial Rural de Ambuquí, RUC 1060014050001.\nCLÁUSULA SEGUNDA.- OBJETO: Transferir "
    "los recursos del Presupuesto Participativo 2020 al GAD Parroquial para la ejecución de obras.\n"
    "CLÁUSULA CUARTA.- PLAZO: el plazo es de ocho meses contados a partir de la suscripción.",
    "CLÁUSULA QUINTA.- MONTO: el valor del convenio es de USD 231.000,00 incluido IVA,\n"
    "que se transferirá según la certificación presupuestaria Nro. 000531.\n"
    "CLÁUSULA OCTAVA.- ADMINISTRADOR: el administrador del convenio será el Director de "
    "Participación Ciudadana.",
]
OBRA = ("OFICIO Nro. 0012-2021-ERTC-AMB\nIbarra, 20 de abril de 2021\nCon respecto al CONTRATO N' 003- "
        "MCO-GADAM-2021, CONSTRUCCIÓN DE VARIAS OBRAS DE INFRAESTRUCTURA VIAL EN LA COMUNIDAD DE CHOTA, "
        "adjunto la planilla. Proceso MCO-GADAMB-2021-004.\nAtentamente")


@pytest.fixture
def paquete(tmp_path):
    c = tmp_path / "33-PSM-2020"
    _pdf(c / "carpeta.pdf", CONVENIO + [CERTIFICACION] + PLANILLA[:2] + [OBRA, OFICIO])
    return armarPaquete([c], {})


def _celdas(ws, col: str) -> dict[str, object]:
    return {ws[f"A{r}"].value: ws[f"{col}{r}"].value for r in range(6, 19)}


def test_maestro_prellenado(paquete, tmp_path):
    ruta = crearMaestro(paquete, tmp_path / "m.xlsx")
    wb = openpyxl.load_workbook(ruta)
    assert wb.sheetnames == ["FICHA", "LIQUIDACION", "INVENTARIO_DOCS", "PENDIENTES_VISITA", "VISITAS",
                             "PROCESOS_OBRAS", "LINEA_TIEMPO", "OBSERVACIONES"]
    f = wb["FICHA"]
    valor, estado, fuente = _celdas(f, "B"), _celdas(f, "D"), _celdas(f, "C")
    assert valor["Nro. de convenio"] == "33-PSM-2020"
    assert valor["Beneficiario"] == "GAD Parroquial Rural de Ambuquí"
    assert valor["Fecha de suscripción"].date() == dt.date(2020, 8, 24)
    assert valor["Monto del convenio (USD)"] == 231000
    assert "ocho meses" in valor["Plazo original"]
    assert "Transferir los recursos" in valor["Objeto del convenio"]
    assert "Director de Participación" in valor["Administrador del convenio (GAD Ibarra)"]
    assert "000531" in valor["Certificación presupuestaria"] and "231.000,00" in valor["Certificación presupuestaria"]
    assert estado["Monto del convenio (USD)"] == "Por confirmar"
    assert fuente["Monto del convenio (USD)"].startswith("D01")
    assert f["B11"].fill.fgColor.rgb.endswith("FFF2CC")
    # lo que no se encontro queda vacio y "Por completar" (nunca se inventa)
    assert valor["Modificatorio 1"] is None and estado["Modificatorio 1"] == "Por completar"
    assert f["B24"].value == "=SUM(B21:B23)" and f["B29"].value.startswith("=COUNTIF(INVENTARIO_DOCS")

    inv = wb["INVENTARIO_DOCS"]
    filas = {inv[f"A{r}"].value: r for r in range(7, 20)}
    assert inv[f"E{filas['A06']}"].value == "Existe" and "D01" in inv[f"J{filas['A06']}"].value
    assert inv[f"E{filas['A04']}"].value == "Existe"
    assert inv[f"E{filas['A08']}"].value == "Por confirmar"           # solo citada en el oficio
    assert "citado en" in inv[f"F{filas['A08']}"].value
    assert inv["A22"].value == "B01"                                   # documentos adicionales

    pv = wb["PENDIENTES_VISITA"]
    origenes = [pv[f"E{r}"].value for r in range(6, 30) if pv[f"A{r}"].value]
    assert "A08" in origenes and "A06" not in origenes
    assert pv["F6"].value.startswith("=IFERROR(INDEX(INVENTARIO_DOCS")
    assert any(pv[f"B{r}"].value == "Verificación en campo" for r in range(6, 30))

    po = wb["PROCESOS_OBRAS"]
    assert po["B6"].value == "MCO-GADAMB-2021-004" and po["F6"].value == "003-MCO-GADAM-2021"
    assert po["D6"].value.upper().startswith("CONSTRUCCIÓN DE VARIAS OBRAS")

    lt = wb["LINEA_TIEMPO"]
    fechas = [lt[f"B{r}"].value for r in range(5, 15) if lt[f"B{r}"].value]
    assert fechas == sorted(fechas) and fechas[0].date() == dt.date(2020, 8, 20)
    assert lt["H6"].value.startswith("=IF(B6>=B5")

    ob = wb["OBSERVACIONES"]
    textos = " ".join(str(ob[f"C{r}"].value) for r in range(6, 15))
    assert "DEFINITIVA" in textos and "convenio firmado" not in textos


def test_modalidad_b(tmp_path):
    c = tmp_path / "179-GPI-PS-2020"
    _pdf(c / "c.pdf", ["CONVENIO DE COOPERACIÓN INTERINSTITUCIONAL\nIbarra, 23 de diciembre de 2020\n"
                       "entre el GAD Municipal y el Gobierno Provincial de Imbabura por USD 15.395,44"])
    r = armarPaquete([c], {})
    assert detectarModalidad(r["convenio"], r["docs"]) == MODALIDAD_B
    wb = openpyxl.load_workbook(crearMaestro(r, tmp_path / "m.xlsx"))
    assert wb["LIQUIDACION"]["B11"].value.startswith("FINANCIAMIENTO TOTAL")
    assert wb["FICHA"]["B26"].value == "=LIQUIDACION!C22"
    assert "Gobierno Provincial" in wb["FICHA"]["B7"].value


def test_modalidad_a_por_defecto(paquete):
    assert detectarModalidad(paquete["convenio"], paquete["docs"]) == MODALIDAD_A


def test_no_pisa_un_maestro_editado(paquete, tmp_path):
    import os
    a = rutaLibre(tmp_path, "33-PSM-2020")
    assert a.name == "33-PSM-2020_00_REGISTRO-MAESTRO_borrador.xlsx"
    crearMaestro(paquete, a)
    assert rutaLibre(tmp_path, "33-PSM-2020") == a           # sin tocar: se puede reemplazar
    os.utime(a, ns=(a.stat().st_atime_ns, a.stat().st_mtime_ns + 5_000_000_000))   # el usuario lo edito
    b = rutaLibre(tmp_path, "33-PSM-2020")
    assert b.name == "33-PSM-2020_00_REGISTRO-MAESTRO_borrador_2.xlsx"


@pytest.mark.skipif(not shutil.which("soffice"), reason="sin LibreOffice para recalcular")
def test_formulas_sin_errores(paquete, tmp_path):
    for modalidad in (MODALIDAD_A, MODALIDAD_B):
        ruta = crearMaestro(paquete, tmp_path / f"m{modalidad}.xlsx", modalidad=modalidad)
        salida = tmp_path / f"calc{modalidad}"
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(salida), str(ruta)],
                       check=True, capture_output=True, timeout=120)
        wb = openpyxl.load_workbook(salida / ruta.name, data_only=True)
        errores = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wb for fila in ws.iter_rows() for c in fila
                   if isinstance(c.value, str) and c.value[:2] in ("#R", "#V", "#D", "#N")]
        assert not errores, errores
        assert wb["FICHA"]["B29"].value >= 2           # documentos "Existe"
