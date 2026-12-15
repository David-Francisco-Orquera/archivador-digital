"""Datos FICTICIOS para pruebas y diagnóstico (nunca datos reales). Imitan la forma de las matrices reales."""
from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

from . import sercop as S

AMARILLO = PatternFill("solid", fgColor="FFFF00")
ROSA = PatternFill("solid", fgColor="FFCCFF")


def libro_parroquias(ruta: Path) -> Path:
    wb = openpyxl.Workbook()
    wb.active.title = "RESUMEN"
    ws = wb.create_sheet("PRUEBA NORTE")
    ws["A2"] = "PRESUPUESTO PARTICIPATIVO PARROQUIA PRUEBA NORTE"
    ws["A3"] = "OBRAS  INFRAESTRUCTURA - VIALIDAD"
    ws["A3"].fill = AMARILLO
    ws.append(["No.", "Barrio/\nComunidad", "PRIORIDAD", "SECTOR", 2024, "OBSERVACIONES", 2025, "OBSERVACIONES",
               2026, "OBSERVACIONES", "TOTAL"])
    for c in ws[4]:
        c.font = Font(bold=True)
    ws["I4"].fill = ROSA
    ws.append([1, "BARRIO UNO", "Construcción de casa comunal", "INFRAESTRUCTURA", 1000, "DA-UEC-2099-001 CONSORCIO "
               "FICTICIO ACTA PROVISIONAL", 2000, "DA-UEC-2099-001 EJECUTADO", 0, None, "=E5+G5+I5"])
    ws.append([2, "BARRIO DOS", "Adoquinado calle A", "VIALIDAD", 0, None, 0, None, 3000, "ENVIADO A PROYECTOS",
               "=E6+G6+I6"])
    ws.append([3, "BARRIO TRES", "Cubierta de cancha", "INFRAESTRUCTURA", 500, None, 0, None, 0, None, "=E7+G7+I7"])
    ws.append(["TOTAL OBRAS PARROQUIA", None, None, None, "=SUM(E5:E7)", None, "=SUM(G5:G7)", None, "=SUM(I5:I7)"])
    ws.append([None, None, "TOTAL GENERAL", None, 1500, None, 2000, None, 3000])  # valores ya calculados
    ws.merge_cells("A2:K2")
    for r in range(9, 60):                       # filas vacías con formato al final, como las reales
        ws.cell(r, 1).fill = AMARILLO
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return ruta


def libro_contratos(ruta: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RESUMEN"
    ws.append(["MUNICIPIO FICTICIO"])
    ws.append([])
    ws.append(["DETALLE CONTRATOS"])
    ws.append(["#", "PROCESO", "NÚMERO CONTRATO", "PARROQUIA", "DETALLE", "MONTO TOTAL CONTRATO", "PP", "CONTRATISTA",
               "PLAZO", "ADM", "INICIO", "FIN", "OBSERVACIONES"])
    ws.append([1, "COTO-GADM-IBARRA-2099-001", "DA-UEC-2099-001", "PRUEBA NORTE", "OBRAS VARIAS", 5000, 3000,
               "CONSORCIO FICTICIO", "90 DIAS", "ING. PRUEBA", None, None, "ACTA PROVISIONAL"])
    d = wb.create_sheet("DA-UEC-2099-001")
    d.append(["DA-UEC-2099-001"])
    d.append(["PROCESO", "No. CONTRATO", "NOMBRE", "MONTO"])
    d.append(["COTO-GADM-IBARRA-2099-001", "DA-UEC-2099-001", "OBRAS VARIAS", 5000])
    d.append([])
    d.append(["DETALLE DE PROYECTOS"])
    d.append(["No.", "NOMBRE DEL PROYECTO", "BARRIO/COMUNIDAD", "PARROQUIA", "NÚMERO DE CONTRATO", "AÑO",
              "MONTO PRIORIZADO", "MONTO PRESUPUESTADO", "DIFERENCIA", "OBSERVACIONES"])
    d.append([1, "CONSTRUCCIÓN DE CASA COMUNAL BARRIO UNO", "BARRIO UNO", "PRUEBA NORTE", "DA-UEC-2099-001",
              "2024-2025", 3000, 2990, 10, None])
    wb.save(ruta)
    return ruta


def csv_sercop(ruta: Path) -> Path:
    return S.guardar_csv([
        {"_anio": 2099, "_palabra": "OBRAS", "ocid": "ocds-x-COTO-GADM-IBARRA-2099-001-2783",
         "titulo": "COTO-GADM-IBARRA-2099-001-2783", "descripcion": "OBRAS VARIAS PARROQUIA PRUEBA NORTE",
         "fecha": "2099-01-15T00:00:00-05:00", "monto": "5000.00",
         "comprador": "GOBIERNO AUTONOMO DESCENTRALIZADO DE SAN MIGUEL DE IBARRA", "proveedor": "", "tipo": "Cotización"},
        {"_anio": 2099, "_palabra": "OBRAS", "ocid": "ocds-x-MCO-GADM-IBARRA-2099-003-2783",
         "titulo": "MCO-GADM-IBARRA-2099-003-2783", "descripcion": "CONSTRUCCION CASA COMUNAL BARRIO CUATRO",
         "fecha": "2099-02-01T00:00:00-05:00", "monto": "800.00",
         "comprador": "GOBIERNO AUTONOMO DESCENTRALIZADO DE SAN MIGUEL DE IBARRA", "proveedor": "", "tipo": "Menor Cuantía"},
        {"_anio": 2099, "_palabra": "OBRAS", "ocid": "ocds-x-SIE-HOSP-2099-1", "titulo": "SIE-HOSP-2099-1",
         "descripcion": "COMPRA DE MEDICINAS", "fecha": "2099-03-01", "monto": "10", "comprador": "HOSPITAL FICTICIO IBARRA",
         "proveedor": "", "tipo": "Subasta"}], ruta)


def todo(carpeta: Path) -> dict:
    carpeta = Path(carpeta)
    return {"parroquias": libro_parroquias(carpeta / "PARROQUIAS_PRUEBA.xlsx"),
            "contratos": libro_contratos(carpeta / "CONTRATOS_PRUEBA.xlsx"),
            "sercop": csv_sercop(carpeta / "procesos_prueba.csv")}


def agregar_hoja_pueblos(ruta: Path) -> Path:
    """Agrega al final una hoja de todas las parroquias con otro formato (como la última pestaña real)."""
    wb = openpyxl.load_workbook(ruta)
    ws = wb.create_sheet("PUEBLOS Y NACIONALIDADES")
    ws["A1"] = "PRESUPUESTO PARTICIPATIVO PUEBLOS Y NACIONALIDADES"
    ws.merge_cells("A1:F1")
    ws.append([])
    ws.append(["PARROQUIA", "COMUNIDAD", "PROYECTO", "VALOR 2026", "% EJECUTADO", "OBSERVACIONES"])
    ws.append(["ZONA FICTICIA"])
    ws.append(["PRUEBA NORTE", "COMUNIDAD A", "Cancha de uso múltiple", 4000, 0.5, "COTO-GADM-IBARRA-2099-001 EN EJECUCIÓN AVANCE 50%"])
    ws.append(["PRUEBA SUR", "COMUNIDAD B", "Sistema de riego", 2500, 0, "ENVIADO A PROYECTOS"])
    ws.append(["TOTAL", None, None, "=SUM(D5:D6)", None, None])
    ws["D7"].value = 6500                       # valor ya calculado, como lo deja Excel
    for f in (5, 6, 7):
        ws[f"D{f}"].number_format = '"$"#,##0.00'
        ws[f"E{f}"].number_format = "0%"
    wb.save(ruta)
    return ruta
