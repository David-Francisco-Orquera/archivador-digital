"""Exportar la base a Excel (personas, filas de las hojas, historial y avance)."""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from .base import Base

AZUL = PatternFill("solid", fgColor="1F4E78")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")


def _hoja(wb, titulo, columnas, anchos):
    ws = wb.create_sheet(titulo)
    ws.append(columnas)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = AZUL
    for i, a in enumerate(anchos, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = a
    ws.freeze_panes = "A2"
    return ws


def exportar_excel(base: Base, destino: Path) -> Path:
    wb = Workbook()
    wb.remove(wb.active)
    personas = base.personas()
    ws = _hoja(wb, "Personas", ["Cédula", "Nombres y apellidos", "Celular", "Otros celulares", "Correo", "Barrio",
                                "Dirección", "Parroquia", "Sexo", "Grupo étnico", "Grupo prioritario",
                                "Veces registrada", "Última fecha", "Eventos", "Revisado por", "Observación"],
               [13, 34, 13, 18, 26, 24, 26, 22, 9, 14, 18, 9, 12, 50, 20, 40])
    for p in personas:
        obs = []
        if not p["cedula"]:
            obs.append("sin cédula")
        elif not p["cedula_valida"]:
            obs.append("cédula no pasa el dígito verificador")
        if p["otros_nombres"]:
            obs.append("también escrito como: " + "; ".join(p["otros_nombres"]))
        ws.append([p["cedula"], p["nombres"], p["celular"], ", ".join(p["otros_celulares"]), p["correo"],
                   p["barrio"], p["direccion"], p["parroquia"], p["sexo"], p["etnia"], p["prioritario"],
                   p["veces"], p["ultima_fecha"], " / ".join(p["eventos"]), ", ".join(p["revisado_por"]),
                   "; ".join(obs)])
        if obs:
            for c in ws[ws.max_row]:
                c.fill = AMARILLO
    ws.auto_filter.ref = ws.dimensions

    ws = _hoja(wb, "Filas de las hojas", ["Documento", "Página", "Fila", "Estado", "Cédula", "Nombres", "Celular",
                                          "Correo", "Barrio", "Dirección", "Parroquia", "Fecha del evento", "Tema",
                                          "Revisado por", "Revisado en"],
               [30, 8, 6, 11, 13, 32, 13, 24, 22, 24, 20, 12, 40, 16, 17])
    for r in base.con.execute(
            "SELECT f.*, h.pagina, h.fecha, h.tema, d.nombre AS doc FROM filas f JOIN hojas h ON h.id=f.hoja "
            "LEFT JOIN documentos d ON d.hash=h.documento ORDER BY d.nombre, h.pagina, f.numero"):
        ws.append([r["doc"], r["pagina"], r["numero"], r["estado"], r["cedula"], r["nombres"], r["celular"],
                   r["correo"], r["barrio"], r["direccion"], r["parroquia"], r["fecha"], r["tema"],
                   r["revisado_por"], (r["revisado_en"] or "")[:16].replace("T", " ")])
    ws.auto_filter.ref = ws.dimensions

    ws = _hoja(wb, "Avance", ["Persona", "Filas revisadas", "Hoy", "Última actividad", "PDF cargados"],
               [24, 15, 8, 18, 13])
    for a in base.avance_por_usuario():
        ws.append([a["usuario"], a["revisadas"], a["hoy"], a["ultima"], a["documentos"]])

    ws = _hoja(wb, "Historial", ["Cuándo", "Quién", "Qué", "Sobre", "Detalle"], [17, 18, 22, 24, 80])
    for h in base.historial(limite=100000):
        ws.append([(h["cuando"] or "")[:19].replace("T", " "), h["usuario"], h["accion"], h["clave"],
                   describir_detalle(h["detalle"])])
    destino = Path(destino)
    wb.save(destino)
    return destino


def describir_detalle(detalle: str) -> str:
    try:
        d = json.loads(detalle or "{}")
    except ValueError:
        return detalle or ""
    partes = []
    for k, v in d.items():
        if isinstance(v, list) and len(v) == 2:
            partes.append(f"{k}: «{v[0]}» → «{v[1]}»")
        else:
            partes.append(f"{k}: {v}")
    return "; ".join(partes)
