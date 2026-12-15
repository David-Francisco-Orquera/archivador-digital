"""Hojas del Excel de parroquias que NO son de una parroquia (RESUMEN, PUEBLOS Y NACIONALIDADES, o la que llegue):
se leen como una tabla cualquiera para mostrarlas en el tablero y exportarlas con el mismo formato.
No se asume un orden fijo de columnas: se busca la fila de títulos y se adivina qué es dinero, porcentaje o texto.
Sin ventana (se prueba con pytest)."""
from __future__ import annotations

import datetime as dt

import openpyxl

from . import cruce as C
from . import lectura as L

MAX_FILAS = 3000
_DINERO = ("VALOR", "MONTO", "PRESUP", "INVERS", "TOTAL", "PRIORIZ", "ASIGN", "CODIFIC", "DEVENG", "SALDO", "USD", "$")
_ESTADO = ("OBSERV", "ESTADO", "SITUACION")


def es_aparte(titulo: str) -> bool:
    t = L.norm(titulo)
    return t == "RESUMEN" or t.startswith("PUEBLOS")


def nombres(ruta, hojas_leidas=()) -> list[str]:
    """Hojas que el tablero muestra aparte: las de resumen/pueblos y las que no dieron ninguna obra."""
    wb = openpyxl.load_workbook(ruta, read_only=True)
    leidas = {L.norm(h) for h in hojas_leidas}
    out = [ws.title for ws in wb.worksheets if es_aparte(ws.title) or L.norm(ws.title) not in leidas]
    wb.close()
    return out


def _texto(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    return str(v).strip()


def _valores_con_combinadas(ws, ultima_fila: int, ultima_col: int) -> list[list]:
    """Valores de la hoja; en las celdas combinadas el texto se repite a lo ancho (sirve para los títulos)."""
    m = [[None] * ultima_col for _ in range(ultima_fila)]
    fmt = [[""] * ultima_col for _ in range(ultima_fila)]
    for fila in ws.iter_rows(max_row=ultima_fila, max_col=ultima_col):
        for c in fila:
            m[c.row - 1][c.column - 1] = c.value
            fmt[c.row - 1][c.column - 1] = c.number_format or ""
    for r in ws.merged_cells.ranges:
        v = m[r.min_row - 1][r.min_col - 1] if r.min_row <= ultima_fila and r.min_col <= ultima_col else None
        if v is None or r.max_row - r.min_row > 2:      # solo títulos de una o dos filas
            continue
        for f in range(r.min_row, min(r.max_row, ultima_fila) + 1):
            for c in range(r.min_col, min(r.max_col, ultima_col) + 1):
                if m[f - 1][c - 1] is None:
                    m[f - 1][c - 1] = ("↔", v)          # marcado: viene de una combinada
    return m, fmt


def _real(v):
    return v[1] if isinstance(v, tuple) else v


def leer(ruta, hoja: str, grupo_de=None) -> dict:
    """{hoja, titulo, columnas:[{titulo, tipo}], filas:[{tipo, c:[...], e:{col: [estado, grupo]}}]}.
    tipo de fila: dato, seccion o total. tipo de columna: dinero, pct, num o texto."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb[hoja]
    ultima_f = ultima_c = 0
    for fila in ws.iter_rows():
        for c in fila:
            if c.value is not None:
                ultima_f, ultima_c = max(ultima_f, c.row), max(ultima_c, c.column)
    if not ultima_f:
        return {"hoja": hoja, "titulo": "", "columnas": [], "filas": []}
    m, fmt = _valores_con_combinadas(ws, min(ultima_f, MAX_FILAS + 60), ultima_c)

    # fila de títulos: la de más textos (al menos 3) entre las primeras 30, antes de que empiecen los números
    def textos(i):
        return len({_real(v).strip() for v in m[i]           # textos distintos (una combinada cuenta una vez)
                    if isinstance(_real(v), str) and _real(v).strip() and not L.es_anio(_real(v))})

    def numeros(i):
        return sum(1 for v in m[i] if isinstance(v, (int, float)) and not isinstance(v, bool))
    cand = [(textos(i) + sum(1 for v in m[i] if L.es_anio(_real(v))), -i) for i in range(min(30, len(m)))
            if textos(i) + sum(1 for v in m[i] if L.es_anio(_real(v))) >= 3 and numeros(i) <= 1
            or sum(1 for v in m[i] if L.es_anio(_real(v))) >= 2]
    cab = -max(cand)[1] if cand else 0
    titulos = [_texto(_real(v)) for v in m[cab]]
    cab0 = cab
    if cab + 1 < len(m) and numeros(cab + 1) == 0 and textos(cab + 1) >= 2:     # títulos en dos filas
        abajo = [_texto(_real(v)) for v in m[cab + 1]]
        titulos = [(a + " " + b).strip() if b and b != a else a for a, b in zip(titulos, abajo)]
        cab += 1
    vistos = set(titulos)
    arriba = []
    for i in range(cab0):
        for v in m[i]:
            t = _texto(_real(v))
            if t and t not in vistos and t not in arriba:
                arriba.append(t)
    titulo = " · ".join(arriba[:4])

    filas = []
    for i in range(cab + 1, min(len(m), cab + 1 + MAX_FILAS)):
        vals = [None if isinstance(v, tuple) else v for v in m[i]]
        if not any(v not in (None, "") for v in vals):
            continue
        llenos = [v for v in vals if v not in (None, "")]
        hay_total = any("TOTAL" in L.norm(v) for v in llenos if isinstance(v, str))
        if hay_total:
            tipo = "total"
        elif len(llenos) == 1 and isinstance(llenos[0], str):
            tipo = "seccion"
        else:
            tipo = "dato"
        celdas = []
        for j, v in enumerate(vals):
            if isinstance(v, bool):
                celdas.append("SÍ" if v else "NO")
            elif isinstance(v, (int, float)):
                celdas.append(round(float(v), 4))
            else:
                celdas.append(_texto(v))
        filas.append({"tipo": tipo, "c": celdas, "_i": i})

    # tipo de cada columna
    columnas = []
    for j in range(ultima_c):
        nums = [(f["c"][j], fmt[f["_i"]][j]) for f in filas if f["tipo"] != "seccion" and isinstance(f["c"][j], float)]
        t = L.norm(titulos[j])
        if not nums:
            tipo = "texto"
        elif sum(1 for _v, fo in nums if "%" in fo) * 2 >= len(nums) or "%" in titulos[j] or (
                "EJECUT" in t and all(0 <= v <= 1 for v, _f in nums)):
            tipo = "pct"
        elif L.es_anio(titulos[j]) or any(k in t for k in _DINERO) or sum(
                1 for _v, fo in nums if "$" in fo or "0.00" in fo) * 2 >= len(nums):
            tipo = "dinero"
        else:
            tipo = "num"
        columnas.append({"titulo": titulos[j] or "", "tipo": tipo})

    # quitar columnas totalmente vacías
    usadas = [j for j in range(ultima_c) if columnas[j]["titulo"] or any(f["c"][j] not in ("", None) for f in filas)]
    columnas = [columnas[j] for j in usadas]
    estado_cols = [k for k, c in enumerate(columnas) if c["tipo"] == "texto" and any(x in L.norm(c["titulo"]) for x in _ESTADO)]
    for f in filas:
        f["c"] = [f["c"][j] for j in usadas]
        if f["tipo"] == "dato" and grupo_de:
            e = {}
            for k in estado_cols:
                tx = f["c"][k]
                if tx:
                    est = C.estado_de(tx, bool(L.procesos_en(tx) or L.contratos_en(tx)))
                    e[str(k)] = [est or "Sin observación", grupo_de(est)]
            if e:
                f["e"] = e
        del f["_i"]
    return {"hoja": hoja, "titulo": titulo, "columnas": columnas, "filas": filas}


def todas(p, grupo_de=None) -> list[dict]:
    hojas_leidas = {o.hoja for o in p.obras}
    out = []
    for h in nombres(p.ruta_parroquias, hojas_leidas):
        try:
            t = leer(p.ruta_parroquias, h, grupo_de)
        except Exception as e:  # noqa: BLE001
            aviso = f"No se pudo leer la hoja «{h}»: {e}"
            if aviso not in p.avisos:
                p.avisos.append(aviso)
            continue
        if t["filas"]:
            out.append(t)
    return out
