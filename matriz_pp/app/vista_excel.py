"""Modelo de una hoja de Excel para dibujarla en pantalla con SUS colores, celdas combinadas y anchos.
Sin ventana (se prueba con pytest). Los colores de tema de Office se traducen con el tema del propio libro."""
from __future__ import annotations

import colorsys
import datetime as dt
import re
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

import openpyxl

_TEMA_OFFICE = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"]


def colores_tema(wb) -> list[str]:
    """[lt1, dk1, lt2, dk2, accent1..6] del tema del libro (el orden que usa Excel para theme=0..9)."""
    try:
        raiz = ET.fromstring(wb.loaded_theme)
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        esq = raiz.find(".//a:clrScheme", ns)
        val = {}
        for hijo in esq:
            nombre = hijo.tag.split("}")[1]
            c = hijo[0]
            val[nombre] = c.get("lastClr") or c.get("val")
        orden = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
        return [(val.get(k) or _TEMA_OFFICE[i]).upper()[-6:] for i, k in enumerate(orden)]
    except Exception:  # noqa: BLE001
        return list(_TEMA_OFFICE)


def con_matiz(hexa: str, tint: float) -> str:
    """Aplica el 'tint' de Excel (aclara si >0, oscurece si <0) sobre la luminosidad HSL."""
    r, g, b = (int(hexa[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, max(0, min(1, l)), s)
    return "".join(f"{round(x * 255):02X}" for x in (r, g, b))


def color_hex(c, tema: list[str]) -> str | None:
    if c is None:
        return None
    try:
        if c.type == "rgb" and isinstance(c.rgb, str) and len(c.rgb) >= 6:
            v = c.rgb[-6:].upper()
            return None if c.rgb.upper() == "00000000" else v
        if c.type == "theme" and c.theme is not None and 0 <= int(c.theme) < len(tema):
            base = tema[int(c.theme)]
            return con_matiz(base, float(c.tint or 0)) if c.tint else base
        if c.type == "indexed" and c.indexed is not None:
            from openpyxl.styles.colors import COLOR_INDEX
            i = int(c.indexed)
            if i < len(COLOR_INDEX) and i not in (64, 65):
                return COLOR_INDEX[i][-6:].upper()
    except (TypeError, ValueError):
        return None
    return None


def texto_celda(v, formato: str = "") -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "SÍ" if v else "NO"
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) or isinstance(v, int):
        if "%" in (formato or ""):
            return f"{v * 100:.0f} %"
        if isinstance(v, int) or float(v).is_integer():
            n = int(v)
            return str(n) if 1900 <= n <= 2100 or abs(n) < 1000 else f"{n:,}".replace(",", ".")
        return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return str(v)


@dataclass
class Celda:
    texto: str
    fondo: str | None = None
    letra: str | None = None
    negrita: bool = False
    derecha: bool = False


@dataclass
class Hoja:
    nombre: str
    filas: int
    columnas: int
    celdas: dict = field(default_factory=dict)       # (fila, col) 1-based -> Celda
    combinadas: list = field(default_factory=list)   # (fila, col, alto, ancho)
    anchos: dict = field(default_factory=dict)       # col -> ancho en caracteres
    altos: dict = field(default_factory=dict)        # fila -> alto en puntos


def ultima_fila_util(ws) -> int:
    ultima = 0
    for fila in ws.iter_rows():
        if any(c.value is not None for c in fila):
            ultima = fila[0].row
    return ultima


def cargar_hoja(ruta, nombre_hoja: str, extra: int = 2) -> Hoja:
    """Lee una hoja con valores calculados (lo que se ve en Excel) y su formato."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    tema = colores_tema(wb)
    ws = wb[nombre_hoja]
    ultima = ultima_fila_util(ws)
    ncol = 0
    for fila in ws.iter_rows(max_row=ultima):
        for c in fila:
            if c.value is not None:
                ncol = max(ncol, c.column)
    h = Hoja(ws.title, ultima + extra, max(ncol, 1))
    for fila in ws.iter_rows(max_row=h.filas, max_col=h.columnas):
        for c in fila:
            fondo = color_hex(c.fill.fgColor, tema) if c.fill is not None and c.fill.fill_type == "solid" else None
            letra = color_hex(c.font.color, tema) if c.font is not None and c.font.color is not None else None
            if c.value is None and fondo is None:
                continue
            h.celdas[(c.row, c.column)] = Celda(texto_celda(c.value, c.number_format), fondo,
                                                letra if letra not in ("000000",) else None,
                                                bool(c.font and c.font.b), isinstance(c.value, (int, float)))
    for m in ws.merged_cells.ranges:
        if m.min_row <= h.filas and m.min_col <= h.columnas:
            h.combinadas.append((m.min_row, m.min_col, min(m.max_row, h.filas) - m.min_row + 1,
                                 min(m.max_col, h.columnas) - m.min_col + 1))
    for letra_col, dim in ws.column_dimensions.items():
        try:
            col = openpyxl.utils.column_index_from_string(re.sub(r"[^A-Z]", "", letra_col))
        except ValueError:
            continue
        if dim.width:
            h.anchos[col] = dim.width
    for f, dim in ws.row_dimensions.items():
        if dim.height and f <= h.filas:
            h.altos[f] = dim.height
    wb.close()
    return h
