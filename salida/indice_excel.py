"""Indice Excel del lote (Fase 4) con openpyxl.

Hoja "Indice": una fila por documento generado (columnas pedidas en 4.5 mas
los motivos de revision y los fragmentos de texto de donde salio cada dato).
Hoja "Errores": archivos que no se pudieron procesar.
Hoja "Resumen": totales del lote.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

COLUMNAS = [
    ("Archivo generado", 48), ("Tipo", 12), ("Número", 26), ("Fecha", 12),
    ("PDF de origen", 36), ("Páginas de origen", 12), ("Confianza", 11), ("Estado", 11),
    ("Carpeta", 16), ("Motivos de revisión", 60), ("Confianza tipo", 10),
    ("Confianza número", 10), ("Confianza fecha", 10), ("Texto del número", 50),
    ("Texto de la fecha", 50), ("Orden y páginas repetidas", 60),
]
_COLOR_ESTADO = {"OK": "C6EFCE", "pendiente": "FFEB9C", "revisado": "BDD7EE"}
_COLOR_ERROR = "FFC7CE"


def escribirIndice(ruta: Path, documentos: list[dict], errores: list[dict],
                   resumen: dict, quitadas: list[dict] | None = None) -> Path:
    """documentos: dicts con las claves de `filaIndice` (ver salida/lote.py).
    quitadas: paginas repetidas que no entraron en ningun documento."""
    wb = Workbook()
    hoja = wb.active
    hoja.title = "Indice"
    _encabezado(hoja, [c for c, _ in COLUMNAS], [a for _, a in COLUMNAS])
    for d in documentos:
        fila = [d["archivo"], d["tipo"], d["numero"], d["fecha"], d["pdf_origen"],
                d["paginas"], d["confianza"], d["estado"], d["carpeta"],
                "; ".join(d["motivos"]), d["confianza_tipo"], d["confianza_numero"],
                d["confianza_fecha"], d["fragmento_numero"], d["fragmento_fecha"],
                "; ".join(d.get("notas", []))]
        hoja.append(fila)
        r = hoja.max_row
        celda = hoja.cell(row=r, column=1)
        celda.hyperlink = f"{d['carpeta']}/{d['archivo']}"  # relativo: funciona al mover la carpeta
        celda.font = Font(color="0563C1", underline="single")
        color = _COLOR_ESTADO.get(d["estado"])
        if color:
            hoja.cell(row=r, column=8).fill = PatternFill("solid", fgColor=color)
        hoja.cell(row=r, column=10).alignment = Alignment(wrap_text=True, vertical="top")
    hoja.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNAS))}{max(hoja.max_row, 1)}"
    hoja.freeze_panes = "B2"

    h_err = wb.create_sheet("Errores")
    _encabezado(h_err, ["PDF de origen", "Error"], [50, 90])
    for e in errores:
        h_err.append([e["archivo"], e["error"]])
        h_err.cell(row=h_err.max_row, column=2).fill = PatternFill("solid", fgColor=_COLOR_ERROR)

    h_rep = wb.create_sheet("Páginas quitadas")
    _encabezado(h_rep, ["PDF de origen", "Página quitada", "Igual a la página", "Similitud del texto",
                        "Motivo"], [50, 14, 16, 14, 60])
    for q in quitadas or []:
        h_rep.append([q["pdf_origen"], q["pagina"] + 1, q["igual_a"] + 1,
                      f"{q.get('similitud', 0):.0%}", q.get("motivo", "")])

    h_res = wb.create_sheet("Resumen")
    _encabezado(h_res, ["Dato", "Valor"], [40, 30])
    for clave, valor in resumen.items():
        h_res.append([clave, valor])

    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return ruta


def _encabezado(hoja, titulos: list[str], anchos: list[int]) -> None:
    hoja.append(titulos)
    for i, ancho in enumerate(anchos, start=1):
        c = hoja.cell(row=1, column=i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
        c.alignment = Alignment(vertical="center", wrap_text=True)
        hoja.column_dimensions[get_column_letter(i)].width = ancho
