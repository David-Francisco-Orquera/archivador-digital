"""Informe de un período: en cada lectura (fecha y hora), cada partido, en qué momento estaba
(previa, inicio, medio tiempo) y si hubo surebet. Excel + resumen corto para Telegram."""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from app.nucleo import ECUADOR, nombre_resultado
from piezas import excel

from .analisis import Resultado, analizar
from .base import Base, fecha
from .receptor import PREFIJO

VENTANA_PC = dt.timedelta(minutes=6)     # cuotas de Ecuador "de la misma hora" que una lectura internacional
HUECO_PC = dt.timedelta(minutes=25)      # más que esto sin envíos del grabador = hueco


def hora_ec(d: dt.datetime | None) -> str:
    return d.astimezone(ECUADOR).strftime("%d/%m/%Y %H:%M:%S") if d else ""


def es_pc(lectura) -> bool:
    return str(lectura["liga"]).startswith(PREFIJO)


def pc_cercana(lecturas_pc: list, momento: dt.datetime):
    """La lectura del grabador más cercana a `momento`, si está a menos de VENTANA_PC."""
    mejor = None
    for x in lecturas_pc:
        d = abs(fecha(x["momento"]) - momento)
        if d <= VENTANA_PC and (mejor is None or d < mejor[0]):
            mejor = (d, x)
    return mejor[1] if mejor else None


def analizar_lectura(base: Base, lec, lecturas_pc: list, monto: float, max_segundos_cuota: int) -> list[Resultado]:
    momento = fecha(lec["momento"])
    partidos = base.partidos_de_lectura(lec["id"])
    if es_pc(lec):
        return analizar(partidos, momento, monto, max_segundos_cuota)
    pc = pc_cercana(lecturas_pc, momento)
    if pc is None:
        return analizar(partidos, momento, monto, max_segundos_cuota)
    return analizar(partidos, momento, monto, max_segundos_cuota,
                    extra=base.partidos_de_lectura(pc["id"]), momento_extra=fecha(pc["momento"]))


def resultados(base: Base, desde: dt.datetime, hasta: dt.datetime, monto: float = 100.0,
               max_segundos_cuota: int = 120) -> tuple[list[Resultado], list]:
    todos = []
    lecturas = base.lecturas(desde, hasta)
    lecturas_pc = [x for x in base.lecturas(desde - VENTANA_PC, hasta + VENTANA_PC) if es_pc(x)]
    for lec in lecturas:
        if lec["error"]:
            continue
        todos += analizar_lectura(base, lec, lecturas_pc, monto, max_segundos_cuota)
    return todos, lecturas


def huecos_pc(lecturas: list, desde: dt.datetime, hasta: dt.datetime) -> list[tuple[str, dt.datetime, dt.datetime]]:
    """Ratos sin envíos del grabador (computadora apagada o sin internet). [(pc, desde, hasta)]"""
    por_pc: dict[str, list[dt.datetime]] = {}
    for x in lecturas:
        if es_pc(x):
            por_pc.setdefault(str(x["liga"])[len(PREFIJO):], []).append(fecha(x["momento"]))
    out = []
    for pc, tiempos in por_pc.items():
        puntos = [desde] + sorted(tiempos) + [hasta]
        for a, b in zip(puntos, puntos[1:]):
            if b - a > HUECO_PC:
                out.append((pc, a, b))
    return out


COL_SUREBETS = [("Lectura (Ecuador)", 19), ("Momento", 15), ("Minuto", 8), ("Partido", 38), ("Liga", 18),
                ("Empieza (Ecuador)", 19), ("Mercado", 11), ("Ganancia %", 10), ("Ganancia $", 10),
                ("Cuánto poner en cada casa", 60), ("Revisar", 50)]
COL_PARTIDOS = [("Lectura (Ecuador)", 19), ("Momento", 15), ("Minuto", 8), ("Partido", 38), ("Liga", 18),
                ("Empieza (Ecuador)", 19), ("Casas", 7), ("Mercado más cercano", 14), ("Suma 1/cuota", 12),
                ("Resultado", 22)]
COL_HUECOS = [("Computadora", 20), ("Sin datos desde (Ecuador)", 22), ("Hasta (Ecuador)", 22), ("Horas", 8)]
COL_LECTURAS = [("Lectura (Ecuador)", 19), ("Liga", 26), ("Motivo", 40), ("Partidos", 9), ("Créditos", 9),
                ("Quedan", 9), ("Error", 50)]


def guardar(res: list[Resultado], lecturas: list, ruta: Path, huecos: list | None = None, extra=None) -> Path:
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
        txt = "SUREBET" if r.surebets else ("no (con los montos redondeados no gana)" if r.sin_ganancia else
                                            f"no ({r.mejor_pct:.2f} %)" if r.mejor_suma else "no (faltan cuotas)")
        partidos.append([hora_ec(r.momento), r.fase, r.minuto, f"{p.local} vs {p.visita}", p.liga, hora_ec(p.inicio),
                         len(p.eventos), r.mejor_mercado, round(r.mejor_suma, 4) if r.mejor_suma else "", txt])
    lec = [[hora_ec(fecha(x["momento"])), x["liga"], x["motivo"], x["partidos"], x["costo"], x["restantes"],
            x["error"]] for x in lecturas]
    hojas = [excel.Hoja("Surebets", COL_SUREBETS, sure, amarillas=amarillas),
             excel.Hoja("Todos los partidos", COL_PARTIDOS, partidos,
                        azules={(i, len(COL_PARTIDOS) - 1) for i, r in enumerate(res) if r.surebets}),
             excel.Hoja("Lecturas", COL_LECTURAS, lec,
                        amarillas={(i, len(COL_LECTURAS) - 1) for i, x in enumerate(lecturas) if x["error"]})]
    if huecos is not None:
        filas = [[pc, hora_ec(a), hora_ec(b), round((b - a).total_seconds() / 3600, 1)] for pc, a, b in huecos]
        hojas.insert(2, excel.Hoja("Casas de Ecuador sin datos", COL_HUECOS, filas))
    if extra is not None:
        hojas.insert(1, extra)
    return excel.guardar(hojas, ruta)


SIN_GRABADOR = ("Casas de Ecuador (Bet593, Ecuabet, Sportbet...): SIN DATOS. El servidor no puede leerlas porque "
                "bloquean a los servidores; las manda el Grabador 24/7 de una PC en Ecuador, y todavía no ha "
                "mandado nada. Este informe solo tiene casas internacionales.")


def resumen(res: list[Resultado], lecturas: list, titulo: str, huecos: list | None = None) -> str:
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
    if huecos is None:      # el grabador nunca mandó nada: que se note que faltan las casas de Ecuador
        lineas.append(SIN_GRABADOR)
    else:
        pcs = sum(1 for x in lecturas if es_pc(x))
        if not huecos:
            lineas.append(f"Casas de Ecuador: {pcs} lecturas del grabador, sin huecos.")
        else:
            horas = sum((b - a).total_seconds() for _, a, b in huecos) / 3600
            lineas.append(f"Casas de Ecuador: {pcs} lecturas; {horas:.1f} h sin datos (computadora apagada o sin "
                          "internet):")
            for pc, a, b in huecos[:6]:
                lineas.append(f"  {pc}: {a.astimezone(ECUADOR):%H:%M} a {b.astimezone(ECUADOR):%H:%M}")
    return "\n".join(lineas)


def dia_ecuador(d: dt.date) -> tuple[dt.datetime, dt.datetime]:
    desde = dt.datetime(d.year, d.month, d.day, tzinfo=ECUADOR)
    return desde, desde + dt.timedelta(days=1)
