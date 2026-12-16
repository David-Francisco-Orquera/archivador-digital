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


def libro_fi(ruta: Path, viejo: bool = False) -> Path:
    """FI inventado con la forma del FI nuevo (D obra, E «proyecto» que a veces está mal, F valor, tabla de
    ejemplo categoría → responsable en J y M) o, con viejo=True, la del FI anterior (E obra, F sector, G valor)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "GOBIERNO AUTÓNOMO DESCENTRALIZADO MUNICIPAL DE PRUEBA"
    ws["A3"] = "FORMATO DE INVERSIÓN PRESUPUESTO PARTICIPATIVO 2026"
    ws["A5"] = "PARROQUIA:   PRUEBA NORTE"
    ws["F5"] = "VALOR $ 20.000,00"
    ws["A6"] = "OBJETIVO: Consolidar las priorizaciones de los barrios, con respecto al Presupuesto Participativo 2025."
    obras = [  # (#, barrio, obra, lo que dice el FI, valor)
        (1, "BARRIO UNO", "Construcción de casa comunal", "INFRAESTRUCTURA", 1000),
        (2, "BARRIO DOS", "Adoquinado de la calle A", "INFRAESTRUCTURA", 3000),
        (3, "BARRIO CUATRO", "Alcantarillado para el barrio", "INFRAESTRUCTURA", 2000),
        (4, "BARRIO CINCO", "Adquisición de laptop", "INFRAESTRUCTURA", 800),
        (5, "BARRIO SEIS", "Colocación de tubo en callejón, acequia seca", "INFRAESTRUCTURA", 700),
        (6, "BARRIO SIETE", "Adquisición de carpas y sillas", "INFRAESTRUCTURA", 600),
        (7, "BARRIO OCHO", "Agua potable para el barrio", "AGUA POTABLE", 900),
        (8, "BARRIO NUEVE", "Proyecto de reforestación con guardabosques", "INFRAESTRUCTURA", 500),
    ]
    catalogo = [("INFRAESTRUCTURA", "OOPP"), ("VIALIDAD", "OOPP"), ("ALCANTARILLADO", "EMAPA"),
                ("AGUA POTABLE", "EMAPA"), ("EQUIPOS TECNOLOGICOS", "TICS"), ("PROYECTO AMBIENTAL", "D. AMBIENTE")]
    if viejo:
        ws.append([])
        ws["A7"], ws["C7"], ws["E7"], ws["F7"], ws["G7"] = "%", "BARRIO", "OBRA", "SECTOR", "VALOR"
        for i, (n, b, o, s, v) in enumerate(obras):
            ws.append(["66 % DE INVERSION" if i == 0 else None, n, b, "OBRA", o, s, v])
        ws.append([None, None, None, None, None, "TOTAL", sum(x[4] for x in obras)])
        wb.save(ruta)
        return ruta
    for c, t in zip("ABCDEFGH", ["%", "#", "BARRIO / COMUNIDAD", "PRIORIDAD", "PROYECTO",
                                 "VALOR PRESUPUESTADO PRIORIZADO", "TOTALES", "OBSERVACIONES"]):
        ws[f"{c}7"] = t
    for i, (n, b, o, s, v) in enumerate(obras):
        f = 8 + i
        for c, x in zip("ABCDEF", ["66 % DE INVERSION" if i == 0 else None, n, b, o, s, v]):
            ws[f"{c}{f}"] = x
        if i < len(catalogo):
            ws[f"J{f}"], ws[f"M{f}"] = catalogo[i]
    f = 8 + len(obras)
    ws[f"E{f}"], ws[f"F{f}"], ws[f"G{f}"] = "TOTAL", sum(x[4] for x in obras), sum(x[4] for x in obras)
    ws[f"A{f + 1}"], ws[f"C{f + 1}"] = "18% PLAN DE SEGURIDAD CIUDADANA", "BARRIOS Y COMUNIDADES"
    ws[f"D{f + 1}"], ws[f"F{f + 1}"] = "Aporte al plan de seguridad de la parroquia", 3600
    ws[f"A{f + 2}"], ws[f"C{f + 2}"] = "6% DE GASTOS ADMINISTRATIVOS", "CONSEJOS URBANOS"
    ws[f"D{f + 2}"], ws[f"F{f + 2}"] = "Pago de asistente administrativo", 700
    ws[f"D{f + 3}"], ws[f"F{f + 3}"] = "Suministros de oficina", 500
    ws[f"E{f + 4}"], ws[f"F{f + 4}"] = "TOTAL", 1200
    ws[f"A{f + 5}"], ws[f"C{f + 5}"] = "10% SECTORES PRIORITARIOS", "GRUPOS DE ATENCIÓN PRIORITARIA"
    ws[f"D{f + 5}"], ws[f"F{f + 5}"] = '"PROYECTO DE PRUEBA PARA ADULTOS MAYORES"', 2000
    ws[f"E{f + 6}"], ws[f"G{f + 6}"] = "TOTAL GENERAL", 20000
    ws[f"A{f + 8}"] = "ELABORADO POR:  PERSONA FICTICIA"
    wb.save(ruta)
    return ruta
