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
  - Reportes financieros de SmartGob (3.48: cédula, compromisos, certificaciones, reformas...): alguna fila trae
    el número de su certificación, compromiso, contrato o convenio (finanzas.donde_esta).
Lo que no se trajo todavía se dice en el Excel («no se revisó»), para no decir «no aparece» sin haber buscado.

3.50 (David 23/12, su jefa: «¿por qué no encontramos proyectos de lo que sale en la matriz?»): columna SERCOP (el
proceso escrito en su matriz, el que usted confirmó o el mejor candidato de buscar_sercop) y hoja SERCOP CANDIDATOS.
Un proceso escrito o confirmado cuenta como «aparece»; un candidato solo se avisa en «Qué revisar».

3.48 (David 22/12: «si quiero saber de dónde son las celdas que aún no identifica el programa, ¿también me lo
dice?»): hoja CELDAS: cada celda con valor de su matriz (hoja, celda, año, valor) y qué fuente la respalda ESE año,
o «Ninguna fuente».
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

from . import excel3 as E3
from . import formato_tablero as F
from . import lectura as L
from . import buscar_sercop as BS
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


def _anio_de(x: dict) -> str:
    """Año de un documento de Quipux o un convenio («2025-03-01», «01/03/2025» o su campo anio)."""
    import re
    if x.get("anio"):
        return str(x["anio"])
    m = re.search(r"(20\d\d)", str(x.get("fecha") or ""))
    return m.group(1) if m else ""


def _finanzas(p, compromisos, avisos=None) -> tuple[dict, bool]:
    """id de la obra -> [«Compromisos 2025», ...] según los reportes financieros bajados; ¿hay reportes?"""
    try:
        from . import finanzas as FZ
        from . import smartgob as SG
        carpeta = SG.carpeta_finanzas()
        if not any(carpeta.glob("*.xls*")):
            return {}, False
        reportes = FZ.leer_todo(carpeta)
        out: dict = {}
        for d in FZ.donde_esta(FZ.codigos_por_obra(p, compromisos), reportes):
            lista = out.setdefault(d["id"], [])
            if d["reporte"] not in lista:
                lista.append(d["reporte"])
        return out, True
    except Exception as e:  # noqa: BLE001
        if avisos is not None:
            avisos.append(f"No se pudieron leer los reportes financieros: {e}")
        return {}, False


def _por_obra_y_anio(p, compromisos) -> dict:
    """(parroquia, obra) -> {año: n.º de compromisos o certificaciones de SmartGob de ese año}."""
    out: dict = {}
    if not compromisos:
        return out
    try:
        dentro, _f = PS.cruzar(list(compromisos), PS.matrices_de(p))
    except Exception:  # noqa: BLE001
        return out
    for par, lista in dentro.items():
        for c, obras in lista:
            for ob in obras:
                d = out.setdefault((par, ob), {})
                d[str(c.anio)] = d.get(str(c.anio), 0) + 1
    return out


def celdas(o, q: list, c: list, sg_anio: dict, fin: list, sercop: dict | None = None) -> list[dict]:
    """Cada celda con valor de la obra y qué fuente la respalda ese año."""
    out = []
    for a, v in sorted((o.valores or {}).items()):
        valor = L.num(v) or 0
        if not valor:
            continue
        a = str(a)
        fuentes = []
        nq = [x.get("numero", "") for x in q if _anio_de(x) == a]
        if nq:
            fuentes.append(f"Quipux: {', '.join(nq[:3])}{'...' if len(nq) > 3 else ''}")
        nc = [x.get("codigo") or (x.get("titulo") or "")[:30] for x in c if _anio_de(x) == a]
        if nc:
            fuentes.append(f"Convenio: {', '.join(nc[:3])}")
        if sg_anio.get(a):
            fuentes.append(f"SmartGob (auxiliar de egresos): {sg_anio[a]} certificación/compromiso de {a}")
        nf = [r for r in fin if r.endswith(a)]
        if nf:
            fuentes.append(f"Reportes financieros: {', '.join(nf)}")
        if (sercop or {}).get(a):
            fuentes.append(f"SERCOP: {', '.join(sercop[a][:3])}")
        col = (o.col_valor or {}).get(a) or (o.col_valor or {}).get(int(a)) if a.isdigit() else None
        out.append({"hoja": o.hoja, "celda": f"{get_column_letter(col)}{o.fila}" if col else f"fila {o.fila}",
                    "anio": a, "valor": round(valor, 2), "fuentes": fuentes})
    return out


def revisar(p, archivos_smartgob=None, avisos: list | None = None, avance=None) -> dict:
    """{"filas": [...una por obra...], "revisado": {"quipux": bool, "convenios": bool, "smartgob": bool}}."""
    avance = avance or (lambda i, n, texto: None)
    obras = list(getattr(p, "obras", None) or [])
    avance(0, 0, "Revisar mi matriz: leyendo los reportes de SmartGob...")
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
    avance(0, 0, "Revisar mi matriz: buscando en los reportes financieros...")
    fin, hay_fin = _finanzas(p, compromisos, avisos)
    sg_anio = _por_obra_y_anio(p, compromisos)
    revisado = {"quipux": bool(getattr(p, "quipux", None)), "convenios": bool(getattr(p, "convenios_web", None)),
                "smartgob": bool(compromisos), "finanzas": hay_fin, "sercop": bool(getattr(p, "sercop", None))}
    avance(0, 0, "Revisar mi matriz: buscando en el SERCOP las obras sin proceso...")
    try:
        candidatos = BS.buscar(p, conf, avance)
    except Exception as e:  # noqa: BLE001
        candidatos = []
        if avisos is not None:
            avisos.append(f"No se pudo buscar en el SERCOP: {e}")
    por_id = {x["id"]: x for x in candidatos}
    escritos: dict[str, list] = {}
    lista_sercop = getattr(p, "sercop", None) or {}
    sercop_anio: dict[str, dict] = {}                # obra -> {año: procesos que SÍ están en la lista del SERCOP}
    for fl in getattr(p, "filas", None) or []:
        for x in str(fl.get("proceso") or "").split(","):
            if x.strip() and x.strip() not in escritos.setdefault(fl["id"], []):
                escritos[fl["id"]].append(x.strip())
            if x.strip() in lista_sercop and (L.num(fl.get("valor")) or 0):
                sercop_anio.setdefault(fl["id"], {}).setdefault(str(fl.get("anio")), []).append(x.strip())
    filas = []
    for k, o in enumerate(obras, 1):
        if k % 10 == 1 or k == len(obras):
            avance(k, len(obras), "obras revisadas (Revisar mi matriz)")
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
        f_obra = fin.get(o.id, [])
        bs = por_id.get(o.id)
        # un código escrito en la matriz solo prueba algo si ese proceso está de verdad en la lista del SERCOP (3.51)
        mios = escritos.get(o.id, [])
        en_lista = [x for x in mios if x in lista_sercop]
        en_sercop = bool(en_lista) or bool(bs and bs["elegida"])
        txt_sercop = ", ".join(x if x in lista_sercop else f"{x} (escrito en su matriz; no está en la lista bajada)"
                               for x in mios) or (BS.texto_para_revision(bs) if bs else "")
        en_otra = bool(q or c or en_sg or sg_no_revisado or f_obra or en_sercop)
        if mios and not en_otra:
            motivos.append(f"El único dato es el proceso escrito en su matriz ({', '.join(mios[:3])}) y "
                           + ("no está en la lista del SERCOP que se bajó" if lista_sercop
                              else "todavía no se bajó la lista del SERCOP para comprobarlo"))
        # un parecido fuerte se avisa, pero no vuelve dudosa a una obra que cuadra: es una pista, no un error
        pistas = []
        if bs and not bs["elegida"] and bs["candidatos"] and bs["candidatos"][0]["puntaje"] >= BS.FUERTE:
            c0 = bs["candidatos"][0]
            pistas.append(f"Posible en el SERCOP: {c0['proceso']} ({c0['puntaje']} puntos: {c0['por_que']}); "
                           "confírmelo en el tablero (SERCOP)")
        ninguno = not en_otra and not mios
        filas.append({
            "obra": o, "quipux": [x.get("numero", "") for x in q], "convenios": [x.get("codigo") or
                                                                              (x.get("titulo") or "")[:40] for x in c],
            "smartgob": (sg.estado + (f" ({sg.como})" if sg.como else "")) if en_sg else
                        ("No se revisó (su parroquia no se bajó)" if sg_no_revisado else ""),
            "total": round(total, 2),
            "anios": ", ".join(str(a) for a, v in sorted(valores.items()) if v),
            "finanzas": f_obra, "sercop": txt_sercop, "celdas": celdas(o, q, c, sg_anio.get((o.parroquia, o.obra), {}), f_obra,
                                                                       sercop_anio.get(o.id)),
            "ninguno": ninguno, "motivos": motivos, "pistas": pistas,
            "veredicto": NADA if ninguno else (REVISAR if motivos else BIEN),
        })
    return {"filas": filas, "revisado": revisado, "fuera": fuera_de_la_matriz(p, compromisos),
            "candidatos": candidatos, "sercop_sin_obra": BS.al_reves(p, candidatos, conf)}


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
        ("SmartGob", "smartgob", 34), ("Reportes financieros (SmartGob)", "finanzas", 30),
        ("SERCOP", "sercop", 40)]


def _fila_excel(r: dict, rev: dict) -> dict:
    o = r["obra"]
    return {"veredicto": r["veredicto"], "motivos": "; ".join(r["motivos"] + r.get("pistas", [])), "parroquia": o.parroquia, "hoja": o.hoja, "fila": o.fila, "barrio": o.barrio, "obra": o.obra,
            "anios": r["anios"], "total": r["total"], "quipux": _si_no(r["quipux"], rev["quipux"]),
            "convenios": _si_no(r["convenios"], rev["convenios"]), "smartgob": _si_no(r["smartgob"], rev["smartgob"]),
            "finanzas": _si_no(r.get("finanzas"), rev.get("finanzas", False)),
            "sercop": _si_no(r.get("sercop"), rev.get("sercop", False))}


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
    faltan = [n for n, k in (("Quipux", "quipux"), ("convenios de la página", "convenios"), ("SmartGob", "smartgob"),
                             ("reportes financieros de SmartGob", "finanzas"), ("la lista del SERCOP", "sercop"))
              if not rev.get(k)]
    todas_celdas = [(r, x) for r in filas for x in r.get("celdas") or []]
    sin = [(r, x) for r, x in todas_celdas if not x["fuentes"]]
    aviso = (f" OJO: todavía no se trajo {', '.join(faltan)}; lo de ahí dice «No se revisó»." if faltan else "")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RESUMEN"
    f = F._titulo(ws, "¿Mi matriz tiene sentido?", "Cada obra de su matriz de parroquias comparada con Quipux, los "
                  "convenios de la página del Municipio, SmartGob, sus reportes financieros y el SERCOP." + aviso + " " +
                  F.generado(), 3)
    F._cabecera(ws, f, [("", "", 46), ("Obras", "", 10), ("Qué hacer", "", 70)])
    for txt, n, hacer, color in (
            ("Confirmadas (aparecen y nada las contradice)", len(bien), "Nada.", "E6F4EA"),
            ("Para revisar (algo no cuadra)", len(revisar), "Hoja REVISAR: dice qué no cuadra y con qué números.",
             "FFF4D6"),
            ("No aparecen en ningún lado", len(nada), "Hoja NO APARECEN: ¿siguen vigentes? ¿se cambiaron de nombre? "
             "¿se priorizaron en otra obra?", "FDECEC"),
            ("Están en las fuentes pero NO en su matriz", len(fuera), "Hoja NO ESTÁN EN SU MATRIZ: ¿falta agregarlas?",
             "FDECEC"),
            (f"Celdas con valor sin ninguna fuente (de {len(todas_celdas)})", len(sin),
             "Hoja CELDAS: dice la hoja y la celda de su matriz, y de qué fuente sale cada valor (o ninguna).",
             "FDECEC" if sin else "E6F4EA"),
            ("Obras sin proceso con un candidato en el SERCOP", sum(1 for x in res.get("candidatos") or []
                                                                    if x["candidatos"] and not x["elegida"]),
             "Hoja SERCOP CANDIDATOS: el proceso que más se parece y por qué. Confírmelo en el tablero (SERCOP).",
             "FFF4D6"),
            ("Procesos del SERCOP que no están en su matriz", len(res.get("sercop_sin_obra") or []),
             "Hoja SERCOP SIN OBRA: pueden ser obras suyas publicadas con otro nombre; dice a cuál se parecen.",
             "FFF4D6")):
        f += 1
        F._celda(ws, f, 1, txt, fondo=color, negrita=True)
        F._celda(ws, f, 2, n, centro=True)
        F._celda(ws, f, 3, hacer)
    f += 1
    F._celda(ws, f, 1, "Total de obras en su matriz", negrita=True)
    F._celda(ws, f, 2, len(filas), centro=True, negrita=True)
    f += 2
    F._celda(ws, f, 1, "Fuentes en las que se buscó", negrita=True)
    for n, k in (("Quipux", "quipux"), ("Convenios de la página del Municipio", "convenios"),
                 ("SmartGob (auxiliar de egresos)", "smartgob"),
                 ("Reportes financieros de SmartGob (cédula, compromisos, certificaciones, reformas...)", "finanzas"),
                 ("Lista del SERCOP (procesos del Municipio)", "sercop")):
        f += 1
        F._celda(ws, f, 1, n)
        F._celda(ws, f, 3, "Sí, se buscó" if rev.get(k) else "Todavía no se trajo: no se buscó ahí",
                 fondo=None if rev.get(k) else "FFF4D6")
    _hoja(wb.create_sheet("REVISAR"), f"Obras para revisar ({len(revisar)})",
          "Aparecen en las fuentes, pero algo no cuadra con su matriz. " + F.generado(), revisar, rev)
    _hoja(wb.create_sheet("NO APARECEN"), f"Obras de su matriz que no aparecen en ningún lado ({len(nada)} de "
          f"{len(filas)})", "Ni en Quipux, ni en los convenios de la página del Municipio, ni en SmartGob "
          "(certificación, compromiso o pago), ni en el SERCOP. Fila = fila de su matriz de parroquias." + aviso + " " + F.generado(),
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
    wc = wb.create_sheet("CELDAS")
    fc = F._titulo(wc, f"De dónde sale cada valor de su matriz ({len(sin)} de {len(todas_celdas)} sin ninguna fuente)",
                   "Cada celda con valor (obra y año). Rojo = ninguna fuente respalda ese valor ese año. " + aviso + " " +
                   F.generado(), 8)
    cols_c = [("Hoja", "", 16), ("Celda", "", 8), ("Parroquia", "", 16), ("Obra", "", 46), ("Año", "", 7),
              ("Valor", "", 14), ("De dónde sale", "", 80), ("Veredicto de la obra", "", 16)]
    F._cabecera(wc, fc, cols_c)
    cc = fc
    for r, x in sorted(todas_celdas, key=lambda t: (bool(t[1]["fuentes"]), t[1]["hoja"], t[0]["obra"].fila,
                                                    t[1]["anio"])):
        fc += 1
        o = r["obra"]
        rojo = None if x["fuentes"] else "FDECEC"
        for j, v in enumerate((x["hoja"], x["celda"], o.parroquia, o.obra, x["anio"], x["valor"],
                               "; ".join(x["fuentes"]) or "Ninguna fuente", r["veredicto"]), 1):
            F._celda(wc, fc, j, v, fondo=rojo if j in (2, 7) else None, negrita=j == 2, centro=j in (2, 5),
                     formato='"$" #,##0.00' if j == 6 else None)
    F._fin_tabla(wc, cc, len(cols_c), len(todas_celdas), col_fija=3)
    BS.hoja_excel(wb, res.get("candidatos") or [], rev.get("sercop", False))
    BS.hoja_al_reves(wb, res.get("sercop_sin_obra") or [])
    _hoja(wb.create_sheet("TODAS"), "Todas las obras: dónde aparece cada una",
          "Verde = confirmada; amarillo = revisar; rojo = no aparece en ningún lado." + aviso + " " + F.generado(),
          filas, rev)
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"REVISION DE MI MATRIZ {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    wb.save(ruta)
    return ruta
