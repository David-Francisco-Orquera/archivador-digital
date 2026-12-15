"""Tercera matriz: PAGOS DE PLANILLAS (fuente: SmartGob). Esqueleto listo para cuando llegue el Excel real.

Idea (ver matriz_pp/DISENO_PAGOS.md):
- Una fila por planilla de cada contrato. La clave es (contrato, n.º de planilla); si la obra no tiene contrato,
  se usa el proceso SERCOP.
- `plantilla()` arma el Excel con una fila por contrato que ya conoce el cruce, para llenar desde SmartGob.
- `fusionar()` junta lo que ya estaba con lo que llega de una fuente nueva SIN pisar lo escrito a mano:
  si un dato cambia, deja el de antes y lo anota en «Revisar».
- `resumen()` dice por contrato y por parroquia: contratado, planillado, pagado y saldo.
Nada de aquí inventa datos de SmartGob: si una columna no llega, queda vacía.
"""
from __future__ import annotations

from pathlib import Path

import openpyxl

from . import formato_tablero as F
from . import lectura as L

HOJA = "PAGOS DE PLANILLAS"

# (título, clave, ancho). Las de «a mano» nunca se pisan al fusionar.
COLUMNAS = [
    ("Parroquia", "parroquia", 14), ("Contrato", "contrato", 17), ("Proceso SERCOP", "proceso", 24),
    ("Obra(s)", "obras", 40), ("Contratista", "contratista", 22), ("Monto contrato", "monto", 14),
    ("N.º planilla", "planilla", 9), ("Tipo", "tipo", 12), ("Período", "periodo", 14),
    ("Valor planilla", "valor", 14), ("Fecha de pago", "fecha_pago", 12), ("¿Pagada?", "pagada", 10),
    ("Valor pagado", "pagado", 14), ("Comprobante SmartGob", "comprobante", 18), ("Fuente", "fuente", 22),
    ("Revisar", "revisar", 30),
]
CLAVES = [k for _t, k, _a in COLUMNAS]
DINERO = {"monto", "valor", "pagado"}
TIPOS = ("anticipo", "avance", "liquidación", "reajuste")


def _txt(v) -> str:
    return "" if v is None else str(v).strip()


def clave(r: dict) -> tuple[str, str]:
    """(contrato o proceso, n.º de planilla) normalizados: así se reconoce la misma planilla en dos fuentes."""
    c = L.contratos_en(r.get("contrato")) or [L.norm(r.get("contrato"))] if _txt(r.get("contrato")) else []
    base = c[0] if c else (L.procesos_en(r.get("proceso")) or [L.norm(r.get("proceso"))])[0]
    n = _txt(r.get("planilla"))
    try:
        n = str(int(float(n)))
    except ValueError:
        n = L.norm(n)
    return base, n


def pagada(r: dict) -> str:
    """«Sí», «No», «Parcial» o "" (sin dato), aunque venga escrito de otra forma."""
    t = L.norm(r.get("pagada"))
    if t in ("SI", "S", "PAGADA", "PAGADO", "X"):
        return "Sí"
    if t.startswith("PARC"):
        return "Parcial"
    if t in ("NO", "N", "PENDIENTE", "IMPAGA"):
        return "No"
    return ""


def contratos_de(p) -> list[dict]:
    """Un renglón por contrato (o proceso) que ya cruzó con la matriz, para empezar la plantilla."""
    out: dict[str, dict] = {}
    for f in p.filas:
        k = f.get("contrato") or f.get("proceso")
        if not k:
            continue
        r = out.setdefault(k, {"parroquia": f["parroquia"], "contrato": f.get("contrato", ""),
                               "proceso": f.get("proceso", ""), "obras": [], "contratista": "",
                               "monto": f.get("sercop_monto") or None, "fuente": "Matriz PP (cruce)"})
        if f["obra"] not in r["obras"]:
            r["obras"].append(f["obra"])
    for r in out.values():
        r["obras"] = "; ".join(r["obras"])
    return sorted(out.values(), key=lambda r: (r["parroquia"], r["contrato"] or r["proceso"]))


def leer(ruta) -> list[dict]:
    """Filas del Excel de pagos (busca la fila de títulos; acepta columnas en otro orden)."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb[HOJA] if HOJA in wb.sheetnames else wb.worksheets[0]
    por_titulo = {L.norm(t): k for t, k, _a in COLUMNAS}
    fila_cab, mapa = None, {}
    for fila in ws.iter_rows(max_row=min(ws.max_row, 30)):
        m = {c.column: por_titulo[L.norm(c.value)] for c in fila if L.norm(c.value) in por_titulo}
        if "contrato" in m.values() and len(m) >= 3:
            fila_cab, mapa = fila[0].row, m
            break
    if not fila_cab:
        return []
    out = []
    for fila in ws.iter_rows(min_row=fila_cab + 1):
        r = {k: None for k in CLAVES}
        for c in fila:
            if c.column in mapa:
                r[mapa[c.column]] = c.value
        if not any(_txt(r[k]) for k in ("contrato", "proceso", "planilla", "valor")):
            continue
        for k in DINERO:
            r[k] = L.num(r[k]) if _txt(r[k]) else None
        out.append(r)
    return out


def fusionar(existentes: list[dict], nuevas: list[dict]) -> tuple[list[dict], int, int]:
    """Junta filas sin pisar lo escrito: llena lo vacío y anota en «Revisar» lo que la fuente dice distinto.
    Devuelve (filas, n_nuevas, n_con_diferencias)."""
    filas = [dict(r) for r in existentes]
    idx = {clave(r): r for r in filas if _txt(r.get("planilla"))}
    sin_planilla = {clave(r)[0]: r for r in filas if not _txt(r.get("planilla"))}
    n_nuevas = n_dif = 0
    for nueva in nuevas:
        k = clave(nueva)
        viejo = idx.get(k)
        if viejo is None and k[0] in sin_planilla:          # el renglón vacío de la plantilla se usa primero
            viejo = sin_planilla.pop(k[0])
            idx[k] = viejo
        if viejo is None:
            fila = {c: nueva.get(c) for c in CLAVES}
            filas.append(fila)
            idx[k] = fila
            n_nuevas += 1
            continue
        difs = []
        for c in CLAVES:
            if c in ("revisar", "fuente"):
                continue
            a, b = viejo.get(c), nueva.get(c)
            if not _txt(b):
                continue
            if not _txt(a):
                viejo[c] = b
            elif (L.num(a) != L.num(b)) if c in DINERO else (L.norm(a) != L.norm(b)):
                difs.append(f"{c}: la fuente dice {b}")
        if _txt(nueva.get("fuente")) and L.norm(nueva["fuente"]) not in L.norm(viejo.get("fuente")):
            viejo["fuente"] = "; ".join(x for x in (_txt(viejo.get("fuente")), _txt(nueva["fuente"])) if x)
        if difs:
            n_dif += 1
            viejo["revisar"] = "; ".join(x for x in (_txt(viejo.get("revisar")), *difs) if x)
    return filas, n_nuevas, n_dif


def resumen(filas: list[dict]) -> dict:
    """Totales por contrato y por parroquia: contratado, planillado, pagado, saldo por pagar."""
    por_contrato: dict[str, dict] = {}
    for r in filas:
        k = clave(r)[0]
        t = por_contrato.setdefault(k, {"parroquia": _txt(r.get("parroquia")), "contratado": 0.0,
                                        "planillado": 0.0, "pagado": 0.0, "planillas": 0, "sin_pagar": 0})
        t["contratado"] = max(t["contratado"], L.num(r.get("monto")) or 0.0)
        if _txt(r.get("planilla")):
            t["planillas"] += 1
            t["planillado"] += L.num(r.get("valor")) or 0.0
            estado = pagada(r)
            if estado in ("Sí", "Parcial"):
                t["pagado"] += L.num(r.get("pagado")) or (L.num(r.get("valor")) if estado == "Sí" else 0.0) or 0.0
            else:
                t["sin_pagar"] += 1
    for t in por_contrato.values():
        t["saldo"] = round(t["contratado"] - t["pagado"], 2)
    por_parroquia: dict[str, dict] = {}
    for t in por_contrato.values():
        q = por_parroquia.setdefault(t["parroquia"], {"contratado": 0.0, "planillado": 0.0, "pagado": 0.0, "saldo": 0.0})
        for c in q:
            q[c] = round(q[c] + t[c], 2)
    return {"contratos": por_contrato, "parroquias": por_parroquia}


def escribir(filas: list[dict], ruta) -> Path:
    """Guarda las filas en el Excel de pagos con el mismo formato que el tablero."""
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = F._hoja(wb, HOJA)
    fila = F._titulo(ws, "Pagos de planillas", "Una fila por planilla. Fuente: SmartGob. "
                     "Lo que usted escriba aquí no se borra cuando el programa vuelve a leer las fuentes.",
                     len(COLUMNAS))
    F._cabecera(ws, fila, COLUMNAS)
    for i, r in enumerate(filas, 1):
        estado = pagada(r)
        fondo = {"Sí": F.GRUPOS["ejecutado"][2], "Parcial": F.REVISAR[1], "No": F.GRUPOS["alerta"][2]}.get(estado)
        for j, (_t, k, _a) in enumerate(COLUMNAS, 1):
            v = estado or r.get(k) if k == "pagada" else r.get(k)
            F._celda(ws, fila + i, j, v, fondo=fondo if k == "pagada" else (F.REVISAR[1] if k == "revisar" and v else None),
                     formato=F.DINERO if k in DINERO else None, centro=k in ("planilla", "pagada"))
    F._fin_tabla(ws, fila, len(COLUMNAS), len(filas))
    wb.save(ruta)
    return ruta


def plantilla(p, ruta) -> Path:
    """Crea (o completa, si ya existe) el Excel de pagos con un renglón por contrato del cruce."""
    ruta = Path(ruta)
    previas = leer(ruta) if ruta.exists() else []
    conocidos = {clave(r)[0] for r in previas}
    nuevas = [r for r in contratos_de(p) if clave(r)[0] not in conocidos]
    return escribir(previas + nuevas, ruta)
