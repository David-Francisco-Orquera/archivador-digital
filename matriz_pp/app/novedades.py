"""Novedades: lo que las fuentes (SERCOP, SmartGob, FI) dicen de cada obra y todavía no está escrito en la matriz.

Usted marca cuáles se agregan; al «Exportar Excel» la copia de la matriz sale con esas líneas en la OBSERVACIÓN del
año de la obra (celda en celeste = agregado por Matriz PP) y una hoja NOVEDADES con lo agregado. Sus Excel
originales nunca se tocan. Las decisiones (agregar / no agregar) se guardan en Documentos\\Matriz PP\\novedades.json,
así la próxima vez el programa le muestra solo lo NUEVO.

No se cambia ningún valor ni fórmula de la matriz: solo se agrega texto en observaciones.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
from dataclasses import dataclass
from pathlib import Path

from . import lectura as L

AGREGADO = "DDEBF7"          # celeste: igual que «corregido» en los Excel de la casa


@dataclass
class Novedad:
    clave: str
    obra_id: str
    parroquia: str
    hoja: str
    fila: int
    anio: int
    obra: str
    fuente: str              # SERCOP / SmartGob / FI
    texto: str               # la línea que se agregaría
    actual: str = ""         # lo que hoy dice la observación
    decision: str = ""       # "" nueva, "si" agregar, "no" no agregar


def _clave(*partes) -> str:
    return hashlib.sha1("|".join(str(p) for p in partes).encode("utf-8")).hexdigest()[:16]


def _ya_dice(observacion: str, *pistas: str) -> bool:
    obs = L.norm(observacion)
    return any(p and L.norm(p) in obs for p in pistas)


def _por_obra(p) -> dict:
    return {o.id: o for o in p.obras}


def desde_sercop(p) -> list[Novedad]:
    out = []
    obras = _por_obra(p)
    for r in p.filas:
        if not r.get("sercop_desc") or not r.get("proceso"):
            continue
        o = obras.get(r["id"])
        if not o or r["anio"] not in o.col_obs:
            continue
        proceso = r["proceso"].split(",")[0].strip()
        obs = r.get("observacion") or ""
        monto = f"$ {r['sercop_monto']:,.2f}" if r.get("sercop_monto") else ""
        texto = f"SERCOP {proceso}: {r['sercop_tipo'] or 'proceso'}"
        texto += (f", {monto}" if monto else "") + (f", {r['sercop_fecha']}" if r.get("sercop_fecha") else "")
        if _ya_dice(obs, texto) or (_ya_dice(obs, proceso) and (not monto or _ya_dice(obs, monto))):
            continue
        out.append(Novedad(_clave("SERCOP", r["id"], r["anio"], texto), r["id"], o.parroquia, o.hoja, o.fila,
                           r["anio"], o.obra, "SERCOP", texto, obs))
    return out


def desde_smartgob(p, archivos) -> list[Novedad]:
    """Estado real de pago (último reporte de cada año) para cada obra con contrato escrito en la matriz."""
    if not archivos:
        return []
    from . import pagos_smartgob as PS
    reps = PS.leer_varios(archivos)
    por_contrato: dict[str, list] = {}
    for rep in reps:
        for c in rep.compromisos:
            if c.compromiso and c.contrato:
                por_contrato.setdefault(c.contrato, []).append((rep, c))
    out = []
    obras = _por_obra(p)
    vistos = set()
    for r in p.filas:
        o = obras.get(r["id"])
        if not o or r["anio"] not in o.col_obs:
            continue
        for contrato in [x.strip() for x in str(r.get("contrato") or "").split(",") if x.strip()]:
            datos = por_contrato.get(contrato)
            if not datos or (r["id"], contrato) in vistos:
                continue
            vistos.add((r["id"], contrato))
            rep, _ = max(datos, key=lambda d: d[0].anio)
            del_anio = [c for rr, c in datos if rr is rep]
            comp = sum(c.comprometido for c in del_anio)
            pag = sum(c.pagado for c in del_anio)
            plan = sum(c.planillas for c in del_anio)
            tramite = sum(c.sin_pagar for c in del_anio)
            fecha = rep.hasta or str(rep.anio)
            texto = (f"SmartGob al {fecha}: contrato {contrato}, pagado $ {pag:,.2f} de $ {comp:,.2f} comprometido "
                     f"en {rep.anio} ({plan} planilla(s)")
            texto += f", $ {tramite:,.2f} en trámite)" if tramite > 0.05 else ")"
            if pag >= comp - 0.05 and comp > 0:
                texto += ", pagado completo"
            # la obra se anota en el año más reciente que tiene en la matriz con ese contrato
            anio = max((x["anio"] for x in p.filas if x["id"] == r["id"] and contrato in str(x.get("contrato"))
                        and x["anio"] in o.col_obs), default=r["anio"])
            obs = o.observaciones.get(anio, "") if hasattr(o, "observaciones") else ""
            if _ya_dice(obs, texto):
                continue
            out.append(Novedad(_clave("SG", r["id"], contrato, texto), r["id"], o.parroquia, o.hoja, o.fila, anio,
                               o.obra, "SmartGob", texto, str(obs or "")))
    return out


def desde_fi(p) -> list[Novedad]:
    out = []
    obras = {(L.norm(o.parroquia), o.fila): o for o in p.obras}
    for f in p.fi or []:
        if not f.get("fila_matriz") or f.get("valor_fi") is None or f.get("valor_matriz") is None:
            continue
        if abs((f["valor_matriz"] or 0) - f["valor_fi"]) <= 0.009:
            continue
        o = obras.get((L.norm(f["parroquia"]), f["fila_matriz"]))
        if not o or f["anio"] not in o.col_obs:
            continue
        texto = f"FI {f['fi']}: valor {f['anio']} $ {f['valor_fi']:,.2f} (la matriz tiene $ {f['valor_matriz']:,.2f})"
        obs = o.observaciones.get(f["anio"], "") if hasattr(o, "observaciones") else ""
        if _ya_dice(obs, texto):
            continue
        out.append(Novedad(_clave("FI", o.id, f["anio"], texto), o.id, o.parroquia, o.hoja, o.fila, f["anio"],
                           o.obra, "FI", texto, str(obs or "")))
    return out


def desde_convenios(p) -> list[Novedad]:
    """Convenio de la página del Municipio que es de una obra de su matriz (por el nombre) y cuyo código todavía no
    está escrito en la observación."""
    out = []
    obras = _por_obra(p)
    for c in getattr(p, "convenios_web", None) or []:
        if not c.get("es_pp") or not c.get("codigo") or not c.get("ids") or "mismo código" in c.get("relacion", ""):
            continue
        for oid in c["ids"]:
            o = obras.get(oid)
            if not o or not o.col_obs:
                continue
            anios = sorted(o.col_obs)
            anio = c["anio"] if c["anio"] in o.col_obs else max([a for a in anios if a <= c["anio"]] or anios[:1])
            obs = str(o.observaciones.get(anio, "") or "")
            if _ya_dice(obs, c["codigo"]):
                continue
            f = c["fecha"].split("-")
            texto = (f"Convenio {c['codigo']} del {f[2]}/{f[1]}/{f[0]}" if len(f) == 3 else f"Convenio {c['codigo']}")
            if c.get("monto") is not None:
                from .convenios_web import dinero
                texto += f" por $ {dinero(c['monto'])}" + (f", {c['plazo_dias']} días" if c.get("plazo_dias") else "")
            texto += " (página del Municipio)"
            out.append(Novedad(_clave("CONVENIO", oid, anio, c["codigo"]), oid, o.parroquia, o.hoja, o.fila, anio,
                               o.obra, "Convenio", texto, obs))
    return out


def desde_quipux(p) -> list[Novedad]:
    """Quipux de una obra de su matriz (cambio de priorización, priorización, convenio...) cuyo número todavía no
    está escrito en la observación: así el historial queda en la matriz y no se pierde (David 21/12)."""
    out = []
    obras = _por_obra(p)
    for q in getattr(p, "quipux", None) or []:
        if not q.get("ids") or not q.get("numero"):
            continue
        anio_q = int(str(q.get("fecha") or "0")[:4] or 0)
        for oid in q["ids"]:
            o = obras.get(oid)
            if not o or not o.col_obs:
                continue
            anios = sorted(o.col_obs)
            anio = anio_q if anio_q in o.col_obs else max([a for a in anios if a <= anio_q] or anios[:1])
            obs = str(o.observaciones.get(anio, "") or "")
            if _ya_dice(obs, q["numero"]):
                continue
            f = str(q.get("fecha") or "").split("-")
            fecha = f"{f[2]}/{f[1]}/{f[0]}" if len(f) == 3 else ""
            texto = f"Quipux {q['numero']}" + (f" del {fecha}" if fecha else "") + f": {q.get('asunto', '')[:160]}"
            out.append(Novedad(_clave("QUIPUX", oid, anio, q["numero"]), oid, o.parroquia, o.hoja, o.fila, anio,
                               o.obra, q.get("tipo") or "Quipux", texto, obs))
    return out


# ------------------------------------------------------------------ decisiones guardadas
def _archivo() -> Path:
    from piezas import rutas
    return rutas.carpeta_trabajo() / "novedades.json"


def leer_decisiones() -> dict:
    try:
        return json.loads(_archivo().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar_decisiones(cambios: dict) -> None:
    """cambios: clave -> "si" / "no"."""
    todo = leer_decisiones()
    hoy = dt.date.today().isoformat()
    for k, v in cambios.items():
        todo[k] = {"decision": v, "fecha": hoy}
    ruta = _archivo()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(json.dumps(todo, ensure_ascii=False, indent=1), encoding="utf-8")


def calcular(p, archivos_smartgob=()) -> list[Novedad]:
    """Todas las novedades de todas las fuentes, con la decisión que ya se tomó (si hay)."""
    if p is None:
        return []
    todas = desde_sercop(p) + desde_fi(p) + desde_convenios(p) + desde_quipux(p)
    try:
        todas += desde_smartgob(p, list(archivos_smartgob or []))
    except Exception as e:  # noqa: BLE001  (un reporte dañado no impide ver lo demás)
        aviso = f"No se pudieron leer los pagos de SmartGob: {e}"
        if aviso not in p.avisos:
            p.avisos.append(aviso)
    dec = leer_decisiones()
    for n in todas:
        n.decision = (dec.get(n.clave) or {}).get("decision", "")
    todas.sort(key=lambda n: (n.decision != "", n.parroquia, n.fila, n.anio, n.fuente))
    return todas


def nuevas(novs: list[Novedad]) -> list[Novedad]:
    return [n for n in novs if not n.decision]


# ------------------------------------------------------------------ escribir en la copia exportada
def aplicar(wb, novs: list[Novedad], p) -> list[Novedad]:
    """Escribe en el libro (la COPIA que se exporta) las novedades marcadas «si». Devuelve las escritas."""
    from openpyxl.styles import PatternFill
    obras = _por_obra(p)
    hechas = []
    for n in novs:
        if n.decision != "si":
            continue
        o = obras.get(n.obra_id)
        if not o or n.anio not in o.col_obs or o.hoja not in wb.sheetnames:
            continue
        celda = wb[o.hoja].cell(o.fila, o.col_obs[n.anio])
        actual = "" if celda.value is None else str(celda.value)
        if str(celda.value or "").startswith("="):
            continue                                   # nunca se toca una fórmula
        if _ya_dice(actual, n.texto):
            continue
        celda.value = (actual.rstrip() + "\n" if actual.strip() else "") + n.texto
        celda.fill = PatternFill("solid", fgColor=AGREGADO)
        hechas.append(n)
    if hechas:
        _hoja_novedades(wb, hechas)
    return hechas


def _hoja_novedades(wb, hechas: list[Novedad]) -> None:
    from . import formato_tablero as F
    ws = F._hoja(wb, "NOVEDADES AGREGADAS")
    cols = [("Parroquia", "parroquia", 16), ("Fila", "fila", 6), ("Obra", "obra", 46), ("Año", "anio", 6),
            ("Fuente", "fuente", 10), ("Se agregó en la observación", "texto", 80)]
    fila = F._titulo(ws, "Novedades agregadas a la matriz", "Líneas que Matriz PP agregó en las observaciones (celdas en "
                     "celeste), sacadas de las fuentes. " + F.generado(), len(cols))
    F._cabecera(ws, fila, cols)
    cab = fila
    for n in hechas:
        fila += 1
        for j, (_t, k, _a) in enumerate(cols, 1):
            F._celda(ws, fila, j, getattr(n, k), fondo=AGREGADO if k == "texto" else None,
                     centro=k in ("fila", "anio"))
    F._fin_tabla(ws, cab, len(cols), len(hechas), col_fija=3)
