"""Informe de un período: en cada lectura (fecha y hora), cada partido, en qué momento estaba
(previa, inicio, medio tiempo) y si hubo surebet. Excel + resumen corto para Telegram."""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from app.nucleo import ECUADOR, nombre_resultado
from piezas import excel

from .analisis import Resultado, analizar
from .base import Base, fecha


def hora_ec(d: dt.datetime | None) -> str:
    return d.astimezone(ECUADOR).strftime("%d/%m/%Y %H:%M:%S") if d else ""


def resultados(base: Base, desde: dt.datetime, hasta: dt.datetime, monto: float = 100.0,
               max_segundos_cuota: int = 120) -> tuple[list[Resultado], list]:
    todos = []
    lecturas = base.lecturas(desde, hasta)
    for lec in lecturas:
        if lec["error"]:
            continue
        todos += analizar(base.partidos_de_lectura(lec["id"]), fecha(lec["momento"]), monto, max_segundos_cuota)
    return todos, lecturas


COL_SUREBETS = [("Lectura (Ecuador)", 19), ("Momento", 15), ("Minuto", 8), ("Partido", 38), ("Liga", 18),
                ("Empieza (Ecuador)", 19), ("Mercado", 11), ("Ganancia %", 10), ("Ganancia $", 10),
                ("Cuánto poner en cada casa", 60), ("Revisar", 50)]
COL_PARTIDOS = [("Lectura (Ecuador)", 19), ("Momento", 15), ("Minuto", 8), ("Partido", 38), ("Liga", 18),
                ("Empieza (Ecuador)", 19), ("Casas", 7), ("Mercado más cercano", 14), ("Suma 1/cuota", 12),
                ("Resultado", 22)]
COL_LECTURAS = [("Lectura (Ecuador)", 19), ("Liga", 26), ("Motivo", 40), ("Partidos", 9), ("Créditos", 9),
                ("Quedan", 9), ("Error", 50)]


def guardar(res: list[Resultado], lecturas: list, ruta: Path) -> Path:
    sure, amarillas = [], set()
    for r in res:
        p = r.partido
        for a in r.surebets:
            if a.revisar:
                amarillas.add((len(sure), len(COL_SUREBETS) - 1))
            sure.append([hora_ec(r.momento), r.fase, r.minuto, f"{p.local} vs {p.visita}", p.liga,
                         hora_ec(p.inicio), a.mercado, round(a.porcentaje, 2), a.ganancia,
                         "\n".join(f"{nombre_resultado(a.mercado, x.resultado, a.grupo)}: ${x.monto:g} en {x.casa} "
                                   f"(cuota {x.cuota:.2f})" for x in a.apuestas), a.revisar])
    partidos = []
    for r in res:
        p = r.partido
        txt = "SUREBET" if r.surebets else (f"no ({r.mejor_pct:.2f} %)" if r.mejor_suma else "no (faltan cuotas)")
        partidos.append([hora_ec(r.momento), r.fase, r.minuto, f"{p.local} vs {p.visita}", p.liga, hora_ec(p.inicio),
                         len(p.eventos), r.mejor_mercado, round(r.mejor_suma, 4) if r.mejor_suma else "", txt])
    lec = [[hora_ec(fecha(x["momento"])), x["liga"], x["motivo"], x["partidos"], x["costo"], x["restantes"],
            x["error"]] for x in lecturas]
    hojas = [excel.Hoja("Surebets", COL_SUREBETS, sure, amarillas=amarillas),
             excel.Hoja("Todos los partidos", COL_PARTIDOS, partidos,
                        azules={(i, len(COL_PARTIDOS) - 1) for i, r in enumerate(res) if r.surebets}),
             excel.Hoja("Lecturas", COL_LECTURAS, lec,
                        amarillas={(i, len(COL_LECTURAS) - 1) for i, x in enumerate(lecturas) if x["error"]})]
    return excel.guardar(hojas, ruta)


def resumen(res: list[Resultado], lecturas: list, titulo: str) -> str:
    partidos = {r.partido.id for r in res}
    con = [r for r in res if r.surebets]
    lineas = [titulo, f"Lecturas: {len(lecturas)} · partidos vistos: {len(partidos)} · "
                      f"fotos de partido: {len(res)}"]
    por_fase: dict[str, list[int]] = {}
    for r in res:
        x = por_fase.setdefault(r.fase, [0, 0])
        x[0] += 1
        x[1] += bool(r.surebets)
    lineas.append("Por momento: " + "; ".join(f"{f} {s}/{n} con surebet" for f, (n, s) in por_fase.items()))
    if not con:
        cerca = sorted((r for r in res if r.mejor_suma), key=lambda r: r.mejor_suma)[:3]
        lineas.append("NO hubo surebets.")
        for r in cerca:
            lineas.append(f"Lo más cerca: {r.partido.local} vs {r.partido.visita} ({r.fase}, {hora_ec(r.momento)}) "
                          f"{r.mejor_mercado}: {r.mejor_pct:.2f} %")
    else:
        lineas.append(f"SÍ hubo surebets en {len({r.partido.id for r in con})} partidos ({len(con)} fotos):")
        mejores = sorted(((a, r) for r in con for a in r.surebets), key=lambda x: -x[0].porcentaje)[:8]
        for a, r in mejores:
            casas = ", ".join(f"{x.casa} {x.cuota:.2f}" for x in a.apuestas)
            dudosa = " (revisar)" if a.revisar else ""
            lineas.append(f"• {hora_ec(r.momento)} {r.fase}: {r.partido.local} vs {r.partido.visita} "
                          f"{a.mercado} +{a.porcentaje:.2f} % [{casas}]{dudosa}")
    return "\n".join(lineas)


def dia_ecuador(d: dt.date) -> tuple[dt.datetime, dt.datetime]:
    desde = dt.datetime(d.year, d.month, d.day, tzinfo=ECUADOR)
    return desde, desde + dt.timedelta(days=1)
