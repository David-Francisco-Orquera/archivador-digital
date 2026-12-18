"""Quitar filas de una hoja de Excel (openpyxl) SIN romper el libro.

`ws.delete_rows` de openpyxl solo corre las celdas: deja las fórmulas, las celdas combinadas, los altos de fila y
los filtros apuntando a las filas viejas (los totales quedan mal). `borrar_filas` hace lo mismo que Excel al
eliminar filas:
- fórmulas de TODO el libro (de esa hoja y las que la nombran, p. ej. 'PRUEBA NORTE'!E5): las filas de abajo suben,
  los rangos SUM(E5:E9) se achican, y una referencia a una celda quitada queda #¡REF! (#REF!) como en Excel;
- nombres definidos, celdas combinadas, altos de fila, autofiltro y validaciones de datos se corren igual.
No toca el archivo original: trabaja sobre el libro abierto (guardarlo con otro nombre).
"""
from __future__ import annotations

import re

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula

_HOJA = re.compile(r"^(?:'((?:[^']|'')+)'|([^'!]+))!")
_CELDA = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_FILAS = re.compile(r"^(\$?)(\d+)$")


class _Mapa:
    def __init__(self, borradas):
        self.b = sorted(set(borradas))
        self.bs = set(self.b)

    def fila(self, r: int) -> int | None:
        if r in self.bs:
            return None
        return r - sum(1 for x in self.b if x < r)

    def rango(self, a: int, z: int) -> tuple[int, int] | None:
        """Rango de filas a..z tras borrar: se achica; None si se borró entero."""
        vivas = [r for r in range(a, z + 1) if r not in self.bs] if z - a < 100000 else None
        if vivas is None:                                    # rangos enormes (A1:A1048576)
            a2 = a
            while a2 in self.bs:
                a2 += 1
            z2 = z
            while z2 in self.bs:
                z2 -= 1
            return (self.fila(a2), self.fila(z2)) if a2 <= z2 else None
        return (self.fila(vivas[0]), self.fila(vivas[-1])) if vivas else None


def _ajustar_ref(ref: str, m: _Mapa) -> str:
    """'E5', '$E$5', 'E5:E9', '5:9'. Devuelve la referencia corrida o '#REF!'."""
    partes = ref.split(":")
    if len(partes) == 1:
        c = _CELDA.match(ref)
        if not c:
            return ref
        n = m.fila(int(c.group(4)))
        return "#REF!" if n is None else f"{c.group(1)}{c.group(2)}{c.group(3)}{n}"
    if len(partes) != 2:
        return ref
    a, z = partes
    ca, cz = _CELDA.match(a), _CELDA.match(z)
    if ca and cz:
        r = m.rango(int(ca.group(4)), int(cz.group(4)))
        if r is None:
            return "#REF!"
        return (f"{ca.group(1)}{ca.group(2)}{ca.group(3)}{r[0]}:"
                f"{cz.group(1)}{cz.group(2)}{cz.group(3)}{r[1]}")
    fa, fz = _FILAS.match(a), _FILAS.match(z)
    if fa and fz:
        r = m.rango(int(fa.group(2)), int(fz.group(2)))
        return "#REF!" if r is None else f"{fa.group(1)}{r[0]}:{fz.group(1)}{r[1]}"
    return ref                                               # columnas enteras (A:A), nombres, etc.


def _ajustar_formula(texto: str, hoja: str, misma_hoja: bool, m: _Mapa) -> str:
    try:
        tok = Tokenizer(texto)
    except Exception:  # noqa: BLE001  (fórmula rara: se deja igual)
        return texto
    cambio = False
    for t in tok.items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE:
            continue
        v = t.value
        h = _HOJA.match(v)
        if h:
            nombre = (h.group(1) or "").replace("''", "'") if h.group(1) is not None else h.group(2)
            if nombre != hoja:
                continue
            nuevo = v[:h.end()] + _ajustar_ref(v[h.end():], m)
        elif misma_hoja:
            nuevo = _ajustar_ref(v, m)
        else:
            continue
        if nuevo != v:
            t.value, cambio = nuevo, True
    return "=" + "".join(t.value for t in tok.items) if cambio else texto


def _rango_celdas(ref: str, m: _Mapa) -> str | None:
    c1, r1, c2, r2 = range_boundaries(ref)
    if r1 is None:
        return ref
    r = m.rango(r1, r2)
    if r is None:
        return None
    a = f"{get_column_letter(c1)}{r[0]}" if c1 else str(r[0])
    z = f"{get_column_letter(c2)}{r[1]}" if c2 else str(r[1])
    return a if a == z else f"{a}:{z}"


def borrar_filas(wb, ws, filas) -> int:
    """Quita de la hoja `ws` las filas indicadas (números de Excel, 1 = primera). Devuelve cuántas quitó."""
    m = _Mapa([int(f) for f in filas if f])
    if not m.b:
        return 0
    hoja = ws.title
    # 1) combinadas: se descombinan y se vuelven a combinar corridas
    combinadas = [str(r) for r in ws.merged_cells.ranges]
    for r in combinadas:
        ws.unmerge_cells(r)
    # 2) altos de fila
    altos = {}
    for r, d in list(ws.row_dimensions.items()):
        n = m.fila(r)
        if n is not None:
            altos[n] = (d.height, d.hidden, d.outlineLevel)
    # 3) correr las celdas (de abajo hacia arriba, por bloques seguidos)
    bloques, ini, fin = [], None, 0
    for r in m.b:
        if ini is not None and r == fin + 1:
            fin = r
            continue
        if ini is not None:
            bloques.append((ini, fin))
        ini = fin = r
    bloques.append((ini, fin))
    for a, z in reversed(bloques):
        ws.delete_rows(a, z - a + 1)
    for r in list(ws.row_dimensions.keys()):
        del ws.row_dimensions[r]
    for n, (alto, oculta, nivel) in altos.items():
        d = ws.row_dimensions[n]
        if alto is not None:
            d.height = alto
        d.hidden, d.outlineLevel = oculta, nivel
    # 4) fórmulas de todo el libro
    for w in wb.worksheets:
        for fila in w.iter_rows():
            for c in fila:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    c.value = _ajustar_formula(v, hoja, w is ws, m)
                elif isinstance(v, ArrayFormula) and v.text:
                    v.text = _ajustar_formula(v.text, hoja, w is ws, m)
                    if w is ws and v.ref:
                        v.ref = _rango_celdas(v.ref, m) or v.ref
    # 5) nombres definidos (globales y de la hoja)
    nombres = list(getattr(wb.defined_names, "values", lambda: [])()) + \
        list(getattr(getattr(ws, "defined_names", {}), "values", lambda: [])())
    for dn in nombres:
        if dn.attr_text and not dn.attr_text.startswith("="):
            dn.attr_text = _ajustar_formula("=" + dn.attr_text, hoja, False, m)[1:]
    # 6) volver a combinar, filtro y validaciones
    for r in combinadas:
        n = _rango_celdas(r, m)
        if n and ":" in n:
            ws.merge_cells(n)
    if ws.auto_filter.ref:
        ws.auto_filter.ref = _rango_celdas(ws.auto_filter.ref, m)
    for dv in list(ws.data_validations.dataValidation):
        nuevos = [x for x in (_rango_celdas(str(r), m) for r in dv.sqref.ranges) if x]
        if nuevos:
            dv.sqref = " ".join(nuevos)
        else:
            ws.data_validations.dataValidation.remove(dv)
    return len(m.b)
