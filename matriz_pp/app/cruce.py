"""Cruce de las matrices del PP con contratos y procesos del SERCOP (prototipo Fase 2)."""
from __future__ import annotations
import csv, re
from difflib import SequenceMatcher
from functools import lru_cache
from .lectura import norm, procesos_en, contratos_en, convenios_en

COMPRADOR = "GOBIERNO AUTONOMO DESCENTRALIZADO DE SAN MIGUEL DE IBARRA"
TIPOS_OBRA = ("COTO", "MCO", "LICO")

ESTADOS = [  # (palabras en la observación, estado) — el primero que coincide gana
    (("NO SE EJECUT",), "NO SE EJECUTÓ"),
    (("SUSPENDID",), "SUSPENDIDO"),
    (("CAMBIAR PRIORIZ", "CAMBIO DE PRIORIZ", "CAMBIAR LA PRIORIZ", "DESEAN CAMBIAR"), "CAMBIO DE PRIORIZACIÓN"),
    (("ACTA DEFINITIVA",), "ACTA DEFINITIVA"),
    (("ACTA PROVISIONAL", "ACTA PROV"), "ACTA PROVISIONAL"),
    (("LIQUIDACION", "LIQUIDADO"), "EN LIQUIDACIÓN"),
    (("EJECUTADO", "TERMINAD", "ENTREGAD", "ADQUIRIDO"), "EJECUTADO"),
    (("AVANCE",), "EN EJECUCIÓN"),
    (("ADJUDICADO", "REGISTRO DE CONTRATO"), "ADJUDICADO"),
    (("PORTAL", "EN PROCESO", "PROCESO DE CONTRAT", "CALIFICACION"), "EN PROCESO SERCOP"),
    (("ENVIADO A PROYECTOS", "ENVIADO A OOPP", "ENVIADO A EMAPA", "ENVIAR A", "SOLICITANDO PROYECTO", "FALTA"), "PENDIENTE (EN ESTUDIOS / ENVIADO)"),
    (("PAGO MENSUAL",), "GASTO CORRIENTE"),
    (("CONVENIO",), "CONVENIO"),
]

def estado_de(obs: str, hay_codigo: bool) -> str:
    t = norm(obs)
    for claves, est in ESTADOS:
        if any(norm(c) in t for c in claves):
            return est
    if hay_codigo:
        return "CON CONTRATO (sin estado escrito)"
    return "SIN ESTADO" if t else ""

def codigo_sercop(titulo: str) -> str:
    """'COTO-GADM-IBARRA-2024-004-2783' -> 'COTO-GADM-IBARRA-2024-004'; 'MCO-GAD-I-001-2020-2783' -> 'MCO-GAD-I-001-2020'."""
    p = procesos_en(titulo)
    return p[0] if p else ""

def leer_sercop(ruta):
    filas = list(csv.DictReader(open(ruta, encoding="utf-8-sig"), delimiter=";"))
    mun = [r for r in filas if r["comprador"].upper().startswith(COMPRADOR)]
    por_codigo = {}
    for r in mun:
        c = codigo_sercop(r["titulo"]) or codigo_sercop(r["ocid"])
        if c:
            r["codigo"] = c
            por_codigo.setdefault(c, r)
    return por_codigo, len(filas), len(mun)

VACIAS = set("""DE DEL LA LAS EL LOS Y EN A AL PARA CON POR SECTOR BARRIO BARRIOS COMUNIDAD COMUNIDADES PARROQUIA
PARROQUIAL PARROQUIAS CANTON IBARRA OBRA OBRAS S N SN""".split())

def fichas(t: str) -> set:
    return set(_fichas(str(t or "")))


@lru_cache(maxsize=50_000)
def _fichas(t: str) -> frozenset:
    return frozenset(w for w in norm(t).split() if w not in VACIAS and len(w) > 2)


@lru_cache(maxsize=500_000)
def _casi_igual(w: str, x: str) -> bool:
    """Igual que ratio() >= 0.85, pero descartando antes por el largo (3.49: era lo más lento del programa)."""
    s = SequenceMatcher(None, w, x)
    return s.real_quick_ratio() >= 0.85 and s.quick_ratio() >= 0.85 and s.ratio() >= 0.85


@lru_cache(maxsize=200_000)
def _parecido(a: str, b: str) -> float:
    fa, fb = _fichas(a), _fichas(b)
    if not fa or not fb:
        return 0.0
    return sum(1 for w in fa if w in fb or any(_casi_igual(w, x) for x in fb)) / len(fa)


def parecido(a: str, b: str) -> float:
    """Parecido por palabras importantes (0 a 1): qué parte de las palabras de 'a' están en 'b'."""
    # palabra igual o casi igual (FEBERERO ~ FEBRERO, BATERIAS ~ BATERÍAS)
    return _parecido(str(a or ""), str(b or ""))

def mejor_detalle(obra, candidatos, estricto=False):
    """Renglón del detalle de contratos más parecido. Barrio y obra pesan 50 % cada uno.
    estricto=True (sin código escrito): exige barrio con nombre propio y que coincida."""
    mejor, puntaje = None, 0.0
    for d in candidatos:
        if norm(d.parroquia) and norm(obra.parroquia) not in norm(d.parroquia) and norm(d.parroquia) not in norm(obra.parroquia):
            continue
        pb = max(parecido(obra.barrio, d.barrio), parecido(obra.barrio, d.obra))
        po = parecido(obra.obra, d.obra)
        if estricto and (not fichas(obra.barrio) or pb < 0.6 or po < 0.5):
            continue
        p = 0.5 * pb + 0.5 * po
        if p > puntaje:
            mejor, puntaje = d, p
    return mejor, round(puntaje, 2)

def cruzar(obras, cab, detalle, sercop):
    filas = []
    por_contrato = {}
    for d in detalle:
        for k in (d.contrato, d.proceso):
            if k:
                por_contrato.setdefault(k, []).append(d)
    usados = set()   # renglones del detalle ya ligados por código escrito: no se sugieren a otra obra
    for o in obras:
        for anio in o.valores:
            obs = o.observaciones.get(anio, "")
            ks = contratos_en(obs) + procesos_en(obs)
            ks += [cab[k]["proceso"] for k in contratos_en(obs) if k in cab]
            cands = [d for k in ks for d in por_contrato.get(k, [])]
            if cands:
                d, p = mejor_detalle(o, cands)
                if d and p >= 0.35:
                    usados.add((d.hoja, d.fila))
    for o in obras:
        for anio, valor in o.valores.items():
            obs = o.observaciones.get(anio, "")
            if not valor and not obs:
                continue
            texto = obs + " " + o.notas
            procs, conts, convs = procesos_en(obs), contratos_en(obs), convenios_en(obs)
            for c in conts:
                if c in cab and cab[c]["proceso"] and cab[c]["proceso"] not in procs:
                    procs.append(cab[c]["proceso"])
            if not conts:
                for p in procs:
                    if p in cab and cab[p]["contrato"]:
                        conts.append(cab[p]["contrato"])
            r = {"id": o.id, "parroquia": o.parroquia, "seccion": o.seccion, "fila": o.fila, "no": o.numero,
                 "barrio": o.barrio, "obra": o.obra, "sector": o.sector, "anio": anio, "valor": valor,
                 "observacion": obs, "notas": o.notas, "contrato": ", ".join(conts), "proceso": ", ".join(procs),
                 "convenio": ", ".join(convs), "estado": estado_de(texto, bool(procs or conts)),
                 "metodo": "", "confianza": "", "detalle_hoja": "", "detalle_obra": "", "priorizado_contrato": None,
                 "sercop_desc": "", "sercop_monto": None, "sercop_fecha": "", "sercop_tipo": "", "revisar": ""}
            avisos = []
            if procs or conts:
                r["metodo"] = "Código escrito en la observación"
                cands = [d for k in conts + procs for d in por_contrato.get(k, [])]
                if cands:
                    d, p = mejor_detalle(o, cands)
                    if d and p >= 0.35:
                        r.update(detalle_hoja=d.hoja, detalle_obra=d.obra, priorizado_contrato=d.priorizado, confianza=p)
                    else:
                        avisos.append("no encuentro esta obra en la hoja del contrato")
                elif conts or any(p.split("-")[0] in TIPOS_OBRA for p in procs):
                    avisos.append("el contrato no tiene hoja de detalle")
            elif valor and not convs:
                d, p = mejor_detalle(o, [d for d in detalle if d.es_pp and (d.hoja, d.fila) not in usados], estricto=True)
                if d and p >= 0.6:
                    r.update(metodo="SUGERIDO por parecido (sin código en la observación)", detalle_hoja=d.hoja,
                             detalle_obra=d.obra, priorizado_contrato=d.priorizado, confianza=p,
                             contrato=d.contrato, proceso=d.proceso)
                    avisos.append("confirmar: el código no está escrito en la matriz")
                    procs = [d.proceso] if d.proceso else []
            if convs and not r["metodo"]:
                r["metodo"] = "Convenio escrito en la observación"
            s = next((sercop[p] for p in procs if p in sercop), None)
            if s:
                r.update(sercop_desc=s["descripcion"], sercop_monto=float(s["monto"] or 0), sercop_fecha=s["fecha"][:10],
                         sercop_tipo=s["tipo"])
            elif procs and any(p.split("-")[0] in TIPOS_OBRA for p in procs):
                avisos.append("proceso no encontrado en la lista del SERCOP")
            if valor and not r["metodo"] and r["estado"] in ("", "SIN ESTADO"):
                avisos.append("tiene valor pero no tiene contrato, proceso ni estado")
            r["_avisos"] = avisos
            filas.append(r)
    # Valor: la hoja del contrato suele sumar varios años de la misma obra; se compara con esa suma
    sumas = {}
    for r in filas:
        if r["detalle_hoja"]:
            k = (r["id"], r["detalle_hoja"], r["detalle_obra"])
            sumas[k] = sumas.get(k, 0) + (r["valor"] or 0)
    for r in filas:
        pc = r["priorizado_contrato"]
        if pc is not None and r["valor"]:
            total = sumas[(r["id"], r["detalle_hoja"], r["detalle_obra"])]
            if abs(pc - r["valor"]) > 1 and abs(pc - total) > 1:
                r["_avisos"].append(f"valor en la matriz {total:,.2f} (años juntos) y en la hoja del contrato {pc:,.2f}")
        r["revisar"] = "; ".join(r.pop("_avisos"))
    return filas

def referenciados(obras, ruta_contratos):
    """Todos los códigos de proceso que aparecen en cualquier celda de las matrices."""
    import openpyxl
    vistos = set()
    for o in obras:
        for t in list(o.observaciones.values()) + [o.notas]:
            vistos.update(procesos_en(t))
    wb = openpyxl.load_workbook(ruta_contratos, data_only=True)
    for ws in wb.worksheets:
        for r in ws.iter_rows(values_only=True):
            for v in r:
                if isinstance(v, str):
                    vistos.update(procesos_en(v))
        vistos.update(procesos_en(ws.title))
    return vistos

def huecos(sercop):
    """Números de proceso que faltan en la secuencia de cada tipo y año (solo obra)."""
    grupos = {}
    for c in sercop:
        m = re.match(r"(COTO|MCO|LICO)-GADM-IBARRA-(\d{4})-(\d{3})$", c) or None
        if m:
            grupos.setdefault((m.group(1), m.group(2)), set()).add(int(m.group(3)))
            continue
        m = re.match(r"(COTO|MCO|LICO)-GAD-I-(\d{3})-(\d{4})$", c)
        if m:
            grupos.setdefault((m.group(1), m.group(3)), set()).add(int(m.group(2)))
    out = []
    for (pref, anio), nums in sorted(grupos.items()):
        faltan = [n for n in range(1, max(nums) + 1) if n not in nums]
        out.append({"tipo": pref, "anio": anio, "encontrados": len(nums), "ultimo": max(nums),
                    "faltan": ", ".join(f"{n:03d}" for n in faltan)})
    return out
