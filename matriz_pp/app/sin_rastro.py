"""Revisar mi matriz (Excel 1) contra Quipux, los convenios de la página del Municipio y SmartGob (David 21/12/2026).

«¿Cómo sé que toda la información que ya agarré me dice que mi matriz está bien? Esa matriz salió de algún lado y ya
tomamos todas las fuentes: debe tener sentido.» Cada obra recibe un veredicto:
  - Confirmada: aparece en alguna fuente y nada la contradice.
  - Revisar: aparece, pero algo no cuadra (monto del convenio, lo comprometido en SmartGob, un cambio de priorización
    en Quipux). Se dice qué y con qué números.
  - No aparece en ningún lado.
Y al revés: lo que las fuentes dicen que es del PP de sus parroquias pero NO está en su matriz.

Primera versión (3.43): obras de su matriz que no aparecen en ningún lado.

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
REVISAR = "Revisar"
BIEN = "Confirmada"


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
    from . import uniones as U
    compromisos, rev_sg, inc_sg, conf = [], None, set(), U.leer()
    archivos = [a for a in (archivos_smartgob or []) if PS._donde_esta(a).exists()]
    if archivos:
        try:
            reps = PS.leer_varios(archivos)
            compromisos = [c for r in reps for c in r.compromisos]
            rev_sg = PS.revisadas(reps)
            inc_sg = {(r.anio, k) for r in reps for k in r.incompletas}
        except Exception as e:  # noqa: BLE001
            if avisos is not None:
                avisos.append(f"No se pudieron leer los Excel de SmartGob: {e}")
    revisado = {"quipux": bool(getattr(p, "quipux", None)), "convenios": bool(getattr(p, "convenios_web", None)),
                "smartgob": bool(compromisos)}
    filas = []
    for o in obras:
        motivos: list[str] = []
        q = qx.get(o.id, [])
        c = cv.get(o.id, [])
        sg = E3.evaluar(o, compromisos, p, rev_sg, conf, inc_sg) if compromisos else None
        en_sg = sg is not None and sg.estado not in (E3.NO_ESTA, E3.NO_REVISADA)
        sg_no_revisado = sg is not None and sg.estado == E3.NO_REVISADA      # su parroquia no se bajó de SmartGob
        valores = {a: L.num(v) or 0 for a, v in (o.valores or {}).items()}
        total = sum(valores.values())
        for x in c:                                        # monto del convenio contra la matriz
            cu = str(x.get("cuadra") or "")
            if cu.startswith("No coincide") or cu.startswith("La matriz no tiene"):
                monto = x.get("monto")
                motivos.append(f"Convenio {x.get('codigo') or ''}: " + (f"monto $ {monto:,.2f}; " if monto else "")
                               + cu[0].lower() + cu[1:])
        if en_sg and total > 0 and sg.comprometido > 0:     # lo comprometido en SmartGob contra la matriz
            dif = sg.comprometido - total
            if abs(dif) > max(50.0, 0.10 * total):
                motivos.append(f"SmartGob: comprometido $ {sg.comprometido:,.2f} y la matriz suma $ {total:,.2f} "
                               f"({'más' if dif > 0 else 'menos'} $ {abs(dif):,.2f})")
        if en_sg and total <= 0:
            motivos.append("SmartGob tiene compromisos o pagos, pero la matriz no tiene valor")
        cambios = [x.get("numero", "") for x in q if x.get("tipo") == "Cambio de priorización"]
        if cambios:
            motivos.append(f"Quipux tiene cambio de priorización ({', '.join(cambios[:3])}): ver que la matriz ya lo "
                           "tenga")
        if en_sg and sg.union == "por_confirmar":
            motivos.append(f"SmartGob: unida solo por {sg.como}; confírmela en el tablero (Obras)")
        if sg_no_revisado and not q and not c:
            motivos.append("No aparece en Quipux ni en convenios; en SmartGob no se revisó (su parroquia no se bajó)")
        ninguno = not q and not c and not en_sg and not sg_no_revisado
        filas.append({
            "obra": o, "quipux": [x.get("numero", "") for x in q], "convenios": [x.get("codigo") or
                                                                              (x.get("titulo") or "")[:40] for x in c],
            "smartgob": (sg.estado + (f" ({sg.como})" if sg.como else "")) if en_sg else
                        ("No se revisó (su parroquia no se bajó)" if sg_no_revisado else ""),
            "total": round(total, 2),
            "anios": ", ".join(str(a) for a, v in sorted(valores.items()) if v),
            "ninguno": ninguno, "motivos": motivos,
            "veredicto": NADA if ninguno else (REVISAR if motivos else BIEN),
        })
    return {"filas": filas, "revisado": revisado, "fuera": fuera_de_la_matriz(p, compromisos)}


def fuera_de_la_matriz(p, compromisos: list) -> list[dict]:
    """Lo que las fuentes dicen que es del PP de sus parroquias pero no está en su matriz."""
    out = []
    for c in getattr(p, "convenios_web", None) or []:
        if c.get("es_pp") and not c.get("ids"):
            out.append({"fuente": "Convenio (página del Municipio)", "parroquia": c.get("parroquia", ""),
                        "que": f"{c.get('codigo') or ''} {c.get('titulo') or ''}".strip()[:200],
                        "monto": c.get("monto"), "por_que": c.get("relacion", "")})
    for q in getattr(p, "quipux", None) or []:
        if q.get("tipo") in ("Priorización", "Cambio de priorización") and q.get("parroquia") and not q.get("ids"):
            out.append({"fuente": f"Quipux {q.get('numero', '')}", "parroquia": q["parroquia"],
                        "que": str(q.get("asunto") or "")[:200], "monto": None,
                        "por_que": f"{q['tipo']} de la parroquia que no se pudo unir a ninguna obra de su matriz"})
    if compromisos:
        try:
            _dentro, fuera = PS.cruzar(compromisos, PS.matrices_de(p))
        except Exception:  # noqa: BLE001
            fuera = []
        parroquias = {o.parroquia for o in getattr(p, "obras", None) or []}
        vistos = set()
        for cmp, par, motivo in fuera:
            if par not in parroquias or "está en sus matrices pero" in motivo:
                continue
            clave = cmp.contrato or cmp.compromiso or cmp.certificacion
            if clave in vistos:
                continue
            vistos.add(clave)
            out.append({"fuente": f"SmartGob {cmp.anio}", "parroquia": par,
                        "que": f"{cmp.contrato or ''} {cmp.obra or cmp.desc_cert or cmp.descripcion}".strip()[:200],
                        "monto": cmp.comprometido or cmp.certificado or None, "por_que": motivo})
    return out


def _si_no(lista_o_texto, revisado: bool) -> str:
    if lista_o_texto:
        return "; ".join(lista_o_texto) if isinstance(lista_o_texto, list) else lista_o_texto
    return "No aparece" if revisado else "No se revisó"


COLS = [("Veredicto", "veredicto", 14), ("Qué revisar", "motivos", 60), ("Parroquia", "parroquia", 16), ("Hoja", "hoja", 14), ("Fila", "fila", 7), ("Barrio", "barrio", 26),
        ("Obra", "obra", 50), ("Años con valor", "anios", 16), ("Valor en su matriz", "total", 16),
        ("Quipux", "quipux", 30), ("Convenio (página del Municipio)", "convenios", 30),
        ("SmartGob", "smartgob", 34)]


def _fila_excel(r: dict, rev: dict) -> dict:
    o = r["obra"]
    return {"veredicto": r["veredicto"], "motivos": "; ".join(r["motivos"]), "parroquia": o.parroquia, "hoja": o.hoja, "fila": o.fila, "barrio": o.barrio, "obra": o.obra,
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
            fondo = ("FDECEC" if r["ninguno"] else "FFF4D6" if r["motivos"] else "E6F4EA") if k == "veredicto" else (
                "FDECEC" if r["ninguno"] else ("FFF4D6" if isinstance(v, str) and v.startswith("No ") else None))
            F._celda(ws, fila, j, v, fondo=fondo, negrita=k == "obra", centro=k == "fila",
                     formato='"$" #,##0.00' if k == "total" else None)
    F._fin_tabla(ws, cab, len(COLS), len(filas), col_fija=7)


COLS_FUERA = [("Fuente", "fuente", 26), ("Parroquia", "parroquia", 16), ("Qué es", "que", 70),
              ("Monto", "monto", 15), ("Por qué no está en su matriz", "por_que", 50)]


def excel(res: dict, destino: Path) -> Path:
    rev = res["revisado"]
    filas = res["filas"]
    nada = [r for r in filas if r["ninguno"]]
    revisar = [r for r in filas if r["motivos"] and not r["ninguno"]]
    bien = [r for r in filas if r["veredicto"] == BIEN]
    fuera = res.get("fuera") or []
    faltan = [n for n, k in (("Quipux", "quipux"), ("convenios de la página", "convenios"), ("SmartGob", "smartgob"))
              if not rev[k]]
    aviso = (f" OJO: todavía no se trajo {', '.join(faltan)}; lo de ahí dice «No se revisó»." if faltan else "")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RESUMEN"
    f = F._titulo(ws, "¿Mi matriz tiene sentido?", "Cada obra de su matriz de parroquias comparada con Quipux, los "
                  "convenios de la página del Municipio y SmartGob." + aviso + " " + F.generado(), 3)
    F._cabecera(ws, f, [("", "", 46), ("Obras", "", 10), ("Qué hacer", "", 70)])
    for txt, n, hacer, color in (
            ("Confirmadas (aparecen y nada las contradice)", len(bien), "Nada.", "E6F4EA"),
            ("Para revisar (algo no cuadra)", len(revisar), "Hoja REVISAR: dice qué no cuadra y con qué números.",
             "FFF4D6"),
            ("No aparecen en ningún lado", len(nada), "Hoja NO APARECEN: ¿siguen vigentes? ¿se cambiaron de nombre? "
             "¿se priorizaron en otra obra?", "FDECEC"),
            ("Están en las fuentes pero NO en su matriz", len(fuera), "Hoja NO ESTÁN EN SU MATRIZ: ¿falta agregarlas?",
             "FDECEC")):
        f += 1
        F._celda(ws, f, 1, txt, fondo=color, negrita=True)
        F._celda(ws, f, 2, n, centro=True)
        F._celda(ws, f, 3, hacer)
    f += 1
    F._celda(ws, f, 1, "Total de obras en su matriz", negrita=True)
    F._celda(ws, f, 2, len(filas), centro=True, negrita=True)
    _hoja(wb.create_sheet("REVISAR"), f"Obras para revisar ({len(revisar)})",
          "Aparecen en las fuentes, pero algo no cuadra con su matriz. " + F.generado(), revisar, rev)
    _hoja(wb.create_sheet("NO APARECEN"), f"Obras de su matriz que no aparecen en ningún lado ({len(nada)} de "
          f"{len(filas)})", "Ni en Quipux, ni en los convenios de la página del Municipio, ni en SmartGob "
          "(certificación, compromiso o pago). Fila = fila de su matriz de parroquias." + aviso + " " + F.generado(),
          nada, rev)
    ws4 = wb.create_sheet("NO ESTÁN EN SU MATRIZ")
    f4 = F._titulo(ws4, f"Lo que las fuentes dicen del PP de sus parroquias y no está en su matriz ({len(fuera)})",
                   "Convenios del PP, priorizaciones de Quipux y compromisos de SmartGob que no se pudieron unir a "
                   "ninguna obra de su matriz. " + F.generado(), len(COLS_FUERA))
    F._cabecera(ws4, f4, COLS_FUERA)
    c4 = f4
    for x in fuera:
        f4 += 1
        for j, (_t, k, _a) in enumerate(COLS_FUERA, 1):
            F._celda(ws4, f4, j, x.get(k), formato='"$" #,##0.00' if k == "monto" else None)
    F._fin_tabla(ws4, c4, len(COLS_FUERA), len(fuera), col_fija=2)
    _hoja(wb.create_sheet("TODAS"), "Todas las obras: dónde aparece cada una",
          "Verde = confirmada; amarillo = revisar; rojo = no aparece en ningún lado." + aviso + " " + F.generado(),
          filas, rev)
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"REVISION DE MI MATRIZ {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    wb.save(ruta)
    return ruta
