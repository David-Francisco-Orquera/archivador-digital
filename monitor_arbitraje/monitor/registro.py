"""Registro acumulado: cada surebet encontrada se anota UNA vez (la primera vez que apareció) con cuánto
se habría ganado poniendo el monto (redondeado) en cada casa. Como una surebet gana pase lo que pase,
la ganancia no depende del resultado del partido; cuando el partido ya terminó, queda "cerrada"."""
from __future__ import annotations

import datetime as dt

from app.nucleo import ECUADOR, nombre_resultado

from .analisis import Resultado
from .base import Base, fecha, iso

UTC = dt.timezone.utc
DURA = dt.timedelta(hours=2, minutes=30)     # después de esto el partido ya terminó

ESQUEMA = """
CREATE TABLE IF NOT EXISTS registro (clave TEXT PRIMARY KEY, partido TEXT, liga TEXT, inicio TEXT, mercado TEXT,
                                     casas TEXT, fase TEXT, visto TEXT, ultimo TEXT, porcentaje REAL, monto REAL,
                                     ganancia REAL, apuestas TEXT, revisar TEXT, ecuador INTEGER);
"""


def preparar(base: Base) -> None:
    base.con.executescript(ESQUEMA)


def anotar(base: Base, resultados: list[Resultado], casas_ecuador: set[str] | None = None, monto: float = 100.0) -> int:
    """Anota las surebets nuevas (las repetidas solo actualizan 'ultimo'). Devuelve cuántas son nuevas."""
    preparar(base)
    nuevas = 0
    ec = casas_ecuador or set()
    with base.con:
        for r in resultados:
            p = r.partido
            for a in r.surebets:
                casas = sorted({x.casa for x in a.apuestas})
                dia = p.inicio.astimezone(ECUADOR).date().isoformat() if p.inicio else ""
                clave = "|".join([p.local, p.visita, dia, a.mercado, ",".join(casas)])
                cur = base.con.execute(
                    "INSERT OR IGNORE INTO registro VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (clave, f"{p.local} vs {p.visita}", p.liga, iso(p.inicio), a.mercado, ", ".join(casas), r.fase,
                     iso(r.momento), iso(r.momento), round(a.porcentaje, 2), monto, a.ganancia,
                     "\n".join(f"{nombre_resultado(a.mercado, x.resultado, a.grupo)}: ${x.monto:g} en {x.casa} "
                               f"(cuota {x.cuota:.2f})" for x in a.apuestas), a.revisar,
                     int(any(c in ec for c in casas))))
                if cur.rowcount:
                    nuevas += 1
                else:
                    base.con.execute("UPDATE registro SET ultimo = MAX(ultimo, ?) WHERE clave = ?",
                                     (iso(r.momento), clave))
    return nuevas


def filas(base: Base) -> list:
    preparar(base)
    return base.con.execute("SELECT * FROM registro ORDER BY visto").fetchall()


def cerrada(f, ahora: dt.datetime) -> bool:
    inicio = fecha(f["inicio"])
    return bool(inicio and inicio + DURA < ahora)


def resumen(base: Base, ahora: dt.datetime | None = None) -> str:
    ahora = ahora or dt.datetime.now(UTC)
    todas = filas(base)
    if not todas:
        return "Registro: todavía no hay surebets anotadas."
    cerradas = [f for f in todas if cerrada(f, ahora)]
    seguras = [f for f in cerradas if not f["revisar"]]
    total = sum(f["ganancia"] for f in cerradas)
    lineas = [f"Registro acumulado (desde {fecha(todas[0]['visto']).astimezone(ECUADOR):%d/%m/%Y}):",
              f"• Surebets de partidos ya terminados: {len(cerradas)} → se habría ganado ${total:.2f} "
              f"(poniendo ${todas[0]['monto']:g} en cada una)",
              f"• Sin avisos de revisar: {len(seguras)} → ${sum(f['ganancia'] for f in seguras):.2f}"]
    ec = [f for f in cerradas if f["ecuador"]]
    if ec:
        lineas.append(f"• Con casas de Ecuador: {len(ec)} → ${sum(f['ganancia'] for f in ec):.2f}")
    pend = len(todas) - len(cerradas)
    if pend:
        lineas.append(f"• Partidos que aún no terminan: {pend}")
    semana = [f for f in cerradas if fecha(f["visto"]) > ahora - dt.timedelta(days=7)]
    lineas.append(f"• Últimos 7 días: {len(semana)} → ${sum(f['ganancia'] for f in semana):.2f}")
    return "\n".join(lineas)


COLUMNAS = [("Vista por primera vez (Ecuador)", 22), ("Partido", 38), ("Liga", 18), ("Empieza (Ecuador)", 19),
            ("Momento", 15), ("Mercado", 11), ("Casas", 30), ("Ganancia %", 10), ("Ganancia $", 10),
            ("Cuánto poner en cada casa", 55), ("Estado", 14), ("Revisar", 45)]


def hoja(base: Base, ahora: dt.datetime | None = None):
    from piezas import excel
    ahora = ahora or dt.datetime.now(UTC)
    datos, amarillas = [], set()
    h = lambda t: fecha(t).astimezone(ECUADOR).strftime("%d/%m/%Y %H:%M") if t else ""  # noqa: E731
    for i, f in enumerate(filas(base)):
        if f["revisar"]:
            amarillas.add((i, len(COLUMNAS) - 1))
        datos.append([h(f["visto"]), f["partido"], f["liga"], h(f["inicio"]), f["fase"], f["mercado"], f["casas"],
                      f["porcentaje"], f["ganancia"], f["apuestas"],
                      "terminado" if cerrada(f, ahora) else "por jugarse", f["revisar"]])
    cerradas = [f for f in filas(base) if cerrada(f, ahora)]
    datos.append(["TOTAL (terminados)", "", "", "", "", "", "", "", round(sum(f["ganancia"] for f in cerradas), 2),
                  f"{len(cerradas)} surebets", "", ""])
    return excel.Hoja("Registro acumulado", COLUMNAS, datos, amarillas=amarillas)
