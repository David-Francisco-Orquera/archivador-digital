"""Excel con el formato de la casa: encabezado azul con letras blancas, primera fila fija, filtros,
anchos de columna, y celdas AMARILLAS para lo que hay que revisar (azules = corregido a mano).

Origen: base_convenios/bc/excel.py y registro_personas/rp/excel.py.

Uso:
    from piezas import excel
    hojas = [excel.Hoja("Personas",
                        columnas=[("Cédula", 13), ("Nombre", 32), ("Revisar", 40)],
                        filas=[["1710034065", "Ana", ""], ["123", "Luis", "cédula mal"]],
                        amarillas={(1, 0)},          # (fila, columna) desde 0, sin contar encabezado
                        azules=set())]
    excel.guardar(hojas, "salida.xlsx")
    filas = excel.leer_tabla("matriz.xlsx")          # lista de dicts, detecta la fila de encabezados
"""
from __future__ import annotations

import datetime as dt
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

AMARILLO = "FFF2CC"
AZUL = "DDEBF7"
ENCABEZADO = "1F4E78"


@dataclass
class Hoja:
    titulo: str
    columnas: list[tuple[str, float]]          # (título, ancho)
    filas: list[list] = field(default_factory=list)
    amarillas: set[tuple[int, int]] = field(default_factory=set)
    azules: set[tuple[int, int]] = field(default_factory=set)
    formato_fecha: str = "DD/MM/YYYY"


def guardar(hojas: list[Hoja], ruta: str | Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    borde = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    am, az = PatternFill("solid", fgColor=AMARILLO), PatternFill("solid", fgColor=AZUL)
    wb = Workbook()
    wb.remove(wb.active)
    for h in hojas:
        ws = wb.create_sheet(h.titulo[:31])
        ws.append([t for t, _ in h.columnas])
        for j, (_, ancho) in enumerate(h.columnas, start=1):
            c = ws.cell(row=1, column=j)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=ENCABEZADO)
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            c.border = borde
            ws.column_dimensions[get_column_letter(j)].width = ancho
        ws.row_dimensions[1].height = 32
        ws.freeze_panes = "A2"
        for i, fila in enumerate(h.filas):
            ws.append(list(fila))
            for j in range(len(h.columnas)):
                c = ws.cell(row=i + 2, column=j + 1)
                c.border = borde
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if isinstance(c.value, (dt.date, dt.datetime)):
                    c.number_format = h.formato_fecha
                if (i, j) in h.amarillas:
                    c.fill = am
                elif (i, j) in h.azules:
                    c.fill = az
        if h.filas:
            ws.auto_filter.ref = f"A1:{get_column_letter(len(h.columnas))}{len(h.filas) + 1}"
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(ruta))
    return ruta


def guardar_aunque_este_abierto(hojas: list[Hoja], ruta: str | Path) -> Path:
    """Como `guardar`, pero si ese Excel está abierto (Windows no deja reemplazarlo) lo guarda al lado con la hora en
    el nombre. Devuelve dónde quedó: si no es `ruta`, conviene decírselo a la persona."""
    try:
        return guardar(hojas, ruta)
    except PermissionError:
        return guardar(hojas, _al_lado(ruta))


def libro_aunque_este_abierto(wb, ruta: str | Path) -> Path:
    """Lo mismo para un libro de openpyxl armado a mano (con un formato que no es el de la casa)."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(str(ruta))
    except PermissionError:
        ruta = _al_lado(ruta)
        wb.save(str(ruta))
    return ruta


def _al_lado(ruta: str | Path) -> Path:
    ruta = Path(ruta)
    return ruta.with_name(f"{ruta.stem} (nuevo {dt.datetime.now():%Y-%m-%d %H-%M-%S}){ruta.suffix}")


def _norm(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode()
    return " ".join(t.lower().replace(".", " ").split())


def leer_tabla(ruta: str | Path, hoja: str | None = None, buscar_encabezado_en: int = 15,
               obligatorias: tuple[str, ...] = ()) -> list[dict]:
    """Lee una tabla de Excel aunque arriba tenga títulos: toma como encabezado la primera fila con
    al menos 2 textos (o la que tenga todas las 'obligatorias'). Claves = encabezado tal cual.
    Agrega '_fila' con el número de fila de Excel."""
    from openpyxl import load_workbook
    wb = load_workbook(str(ruta), read_only=True, data_only=True)
    try:
        ws = wb[hoja] if hoja else wb.worksheets[0]
        filas = [list(f) for f in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    enc_i = None
    for i, f in enumerate(filas[:buscar_encabezado_en]):
        textos = [_norm(x) for x in f if isinstance(x, str) and x.strip()]
        if obligatorias and all(any(_norm(o) in t for t in textos) for o in obligatorias):
            enc_i = i
            break
        if not obligatorias and len(textos) >= 2:
            enc_i = i
            break
    if enc_i is None:
        return []
    enc = [str(x).strip() if x is not None else f"Columna {j + 1}" for j, x in enumerate(filas[enc_i])]
    r = []
    for k, f in enumerate(filas[enc_i + 1:], start=enc_i + 2):
        if not any(x not in (None, "") for x in f):
            continue
        d = {enc[j]: f[j] for j in range(min(len(enc), len(f)))}
        d["_fila"] = k
        r.append(d)
    return r
