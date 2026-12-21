"""Obras de su matriz (Excel 1) que no aparecen en ningún lado (David 21/12/2026).

«Que de la matriz 1 me digas qué filas, qué proyectos o qué cosas no asoman por ningún lado: ni en Quipux, ni en
convenios, ni en SmartGob.»

Cada obra se busca en lo que el programa ya trajo:
  - Quipux: algún documento quedó unido a esa obra (quipux_web.vincular).
  - Convenios de la página del Municipio: algún convenio quedó unido a esa obra (convenios_web.vincular).
  - SmartGob: tiene certificación, compromiso o pago (por el contrato escrito en la matriz, o por barrio y nombre de
    la obra), igual que el Excel 3.
Lo que no se trajo todavía se dice en el Excel («no se revisó»), para no decir «no aparece» sin haber buscado.
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl

from . import excel3 as E3
from . import formato_tablero as F
from . import lectura as L
from . import pagos_smartgob as PS

NADA = "No aparece en ningún lado"


def _por_obra(lista: list[dict]) -> dict[str, list[dict]]:
    out: dict[str, list[dict]] = {}
    for x in lista or []:
        for i in x.get("ids") or []:
            out.setdefault(i, []).append(x)
    return out


def revisar(p, archivos_smartgob=None, avisos: list | None = None) -> dict:
    """{"filas": [...una por obra...], "revisado": {"quipux": bool, "convenios": bool, "smartgob": bool}}."""
    obras = list(getattr(p, "obras", None) or [])
    qx = _por_obra(getattr(p, "quipux", None) or [])
    cv = _por_obra([c for c in getattr(p, "convenios_web", None) or [] if c.get("es_pp") or c.get("ids")])
    compromisos = []
    archivos = [a for a in (archivos_smartgob or []) if PS._donde_esta(a).exists()]
    if archivos:
        try:
            reps = PS.leer_varios(archivos)
            compromisos = [c for r in reps for c in r.compromisos]
        except Exception as e:  # noqa: BLE001
            if avisos is not None:
                avisos.append(f"No se pudieron leer los Excel de SmartGob: {e}")
    revisado = {"quipux": bool(getattr(p, "quipux", None)), "convenios": bool(getattr(p, "convenios_web", None)),
                "smartgob": bool(compromisos)}
    filas = []
    for o in obras:
        q = qx.get(o.id, [])
        c = cv.get(o.id, [])
        sg = E3.evaluar(o, compromisos, p) if compromisos else None
        en_sg = sg is not None and sg.estado != E3.NO_ESTA
        valores = {a: L.num(v) or 0 for a, v in (o.valores or {}).items()}
        filas.append({
            "obra": o, "quipux": [x.get("numero", "") for x in q], "convenios": [x.get("codigo") or
                                                                              (x.get("titulo") or "")[:40] for x in c],
            "smartgob": (sg.estado + (f" ({sg.como})" if sg.como else "")) if en_sg else "",
            "total": round(sum(valores.values()), 2),
            "anios": ", ".join(str(a) for a, v in sorted(valores.items()) if v),
            "ninguno": not q and not c and not en_sg,
        })
    return {"filas": filas, "revisado": revisado}


def _si_no(lista_o_texto, revisado: bool) -> str:
    if lista_o_texto:
        return "; ".join(lista_o_texto) if isinstance(lista_o_texto, list) else lista_o_texto
    return "No aparece" if revisado else "No se revisó"


COLS = [("Parroquia", "parroquia", 16), ("Hoja", "hoja", 14), ("Fila", "fila", 7), ("Barrio", "barrio", 26),
        ("Obra", "obra", 50), ("Años con valor", "anios", 16), ("Valor en su matriz", "total", 16),
        ("Quipux", "quipux", 30), ("Convenio (página del Municipio)", "convenios", 30),
        ("SmartGob", "smartgob", 34)]


def _fila_excel(r: dict, rev: dict) -> dict:
    o = r["obra"]
    return {"parroquia": o.parroquia, "hoja": o.hoja, "fila": o.fila, "barrio": o.barrio, "obra": o.obra,
            "anios": r["anios"], "total": r["total"], "quipux": _si_no(r["quipux"], rev["quipux"]),
            "convenios": _si_no(r["convenios"], rev["convenios"]), "smartgob": _si_no(r["smartgob"], rev["smartgob"])}


def _hoja(ws, titulo: str, sub: str, filas: list[dict], rev: dict) -> None:
    fila = F._titulo(ws, titulo, sub, len(COLS))
    F._cabecera(ws, fila, COLS)
    cab = fila
    for r in filas:
        fila += 1
        d = _fila_excel(r, rev)
        for j, (_t, k, _a) in enumerate(COLS, 1):
            v = d.get(k)
            fondo = "FDECEC" if r["ninguno"] else ("FFF4D6" if isinstance(v, str) and v.startswith("No ") else None)
            F._celda(ws, fila, j, v, fondo=fondo, negrita=k == "obra", centro=k == "fila",
                     formato='"$" #,##0.00' if k == "total" else None)
    F._fin_tabla(ws, cab, len(COLS), len(filas), col_fija=5)


def excel(res: dict, destino: Path) -> Path:
    rev = res["revisado"]
    filas = res["filas"]
    nada = [r for r in filas if r["ninguno"]]
    faltan = [n for n, k in (("Quipux", "quipux"), ("convenios de la página", "convenios"), ("SmartGob", "smartgob"))
              if not rev[k]]
    aviso = (f" OJO: todavía no se trajo {', '.join(faltan)}; lo de ahí dice «No se revisó»." if faltan else "")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NO APARECEN"
    _hoja(ws, f"Obras de su matriz que no aparecen en ningún lado ({len(nada)} de {len(filas)})",
          "Ni en Quipux, ni en los convenios de la página del Municipio, ni en SmartGob (certificación, compromiso o "
          "pago). Fila = fila de su matriz de parroquias." + aviso + " " + F.generado(), nada, rev)
    _hoja(wb.create_sheet("TODAS"), "Todas las obras: dónde aparece cada una",
          "En rojo, las que no aparecen en ningún lado; en amarillo, dónde falta." + aviso + " " + F.generado(),
          filas, rev)
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"OBRAS QUE NO APARECEN {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    wb.save(ruta)
    return ruta
