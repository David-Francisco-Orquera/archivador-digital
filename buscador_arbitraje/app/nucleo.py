"""Lógica del buscador de arbitraje, SIN ventana (así se prueba con pytest).

1. Cada lector entrega una lista de `Evento` (una casa, un partido, sus cuotas por mercado).
2. `agrupar` junta el mismo partido de casas distintas (nombres parecidos y hora parecida).
3. `buscar_arbitrajes` toma la mejor cuota de cada resultado entre todas las casas y, si
   la suma de 1/cuota es menor que 1, hay ganancia segura repartiendo el monto.
Solo muestra resultados: nunca apuesta ni inicia sesión en ninguna casa.
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path

from piezas import excel
from piezas.textos import clave

ECUADOR = dt.timezone(dt.timedelta(hours=-5))

# Resultados que debe tener cada mercado para cubrir todos los casos.
#   1X2      : local, empate, visita (fútbol a 90 minutos)
#   GANADOR  : local o visita, sin empate (tenis, básquet con prórroga, etc.)
#   TOTAL x  : más o menos de x (misma línea en todas las casas)
RESULTADOS = {"1X2": ("1", "X", "2"), "GANADOR": ("1", "2"), "TOTAL": ("MAS", "MENOS")}
GIRAR = {"1": "2", "2": "1"}   # si una casa pone a los equipos al revés

# Palabras que no ayudan a reconocer a un equipo.
_RELLENO = {"FC", "CF", "SC", "CD", "AC", "UD", "CA", "CLUB", "DE", "DEL", "LA", "EL", "THE", "AFC", "SAD",
            "FK", "SK", "BK", "IF", "SV", "VFB", "VFL", "CS", "SA"}
# Palabras que distinguen equipos distintos del mismo club: si una la tiene y la otra no, no es el mismo.
_DISTINTOS = {"U17", "U18", "U19", "U20", "U21", "U23", "SUB", "W", "FEM", "FEMENINO", "WOMEN", "MUJERES",
              "RESERVAS", "RESERVES", "II", "B"}


@dataclass
class Evento:
    casa: str
    deporte: str
    local: str
    visita: str
    inicio: dt.datetime | None = None            # con zona horaria
    liga: str = ""
    cuotas: dict[str, dict[str, float]] = field(default_factory=dict)   # {"1X2": {"1": 2.1, ...}}
    general: bool = False                         # leído con el lector general: confirmar en la casa

    def poner(self, mercado: str, resultado: str, cuota) -> None:
        try:
            c = float(str(cuota).replace(",", "."))
        except ValueError:
            return
        if c > 1.0:
            self.cuotas.setdefault(mercado, {})[resultado] = c


def mercado_total(linea) -> str:
    """'2.5' -> 'TOTAL 2.5' (misma forma para todas las casas)."""
    v = float(str(linea).replace(",", "."))
    return f"TOTAL {v:g}"


def tipo_mercado(mercado: str) -> str:
    return "TOTAL" if mercado.startswith("TOTAL ") else mercado


# ---------------------------------------------------------------- emparejar partidos
def nombre_equipo(t: str) -> str:
    palabras = [p for p in clave(t).split() if p not in _RELLENO]
    return " ".join(palabras) or clave(t)


def parecido_equipo(a: str, b: str) -> float:
    a, b = nombre_equipo(a), nombre_equipo(b)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    pa, pb = set(a.split()), set(b.split())
    if (pa & _DISTINTOS) != (pb & _DISTINTOS):   # "Emelec" y "Emelec Sub 20" no son el mismo
        return 0.0
    if pa <= pb or pb <= pa:          # "Barcelona" y "Barcelona Guayaquil"
        return 0.9
    return SequenceMatcher(None, a, b).ratio()


def mismo_partido(a: Evento, b: Evento, minimo: float = 0.8, minutos: int = 45) -> str:
    """'' si no es el mismo; 'igual' si coincide; 'girado' si una casa puso local/visita al revés."""
    if a.inicio and b.inicio and abs((a.inicio - b.inicio).total_seconds()) > minutos * 60:
        return ""
    if a.deporte and b.deporte and clave(a.deporte) != clave(b.deporte):
        return ""
    if min(parecido_equipo(a.local, b.local), parecido_equipo(a.visita, b.visita)) >= minimo:
        return "igual"
    if min(parecido_equipo(a.local, b.visita), parecido_equipo(a.visita, b.local)) >= minimo:
        return "girado"
    return ""


@dataclass
class Grupo:
    """El mismo partido en varias casas. `girados` = posiciones de las casas que lo tienen al revés."""
    base: Evento
    eventos: list[Evento] = field(default_factory=list)
    girados: set[int] = field(default_factory=set)

    @property
    def casas(self) -> list[str]:
        return [e.casa for e in self.eventos]


def agrupar(eventos: list[Evento]) -> list[Grupo]:
    """Junta el mismo partido de casas distintas. Solo devuelve los que están en 2 casas o más."""
    grupos: list[Grupo] = []
    for ev in eventos:
        puesto = False
        for g in grupos:
            if ev.casa in g.casas:
                continue
            como = mismo_partido(g.base, ev)
            if como:
                g.eventos.append(ev)
                if como == "girado":
                    g.girados.add(len(g.eventos) - 1)
                puesto = True
                break
        if not puesto:
            grupos.append(Grupo(base=ev, eventos=[ev]))
    return [g for g in grupos if len(set(g.casas)) >= 2]


# ---------------------------------------------------------------- arbitraje
@dataclass
class Apuesta:
    resultado: str
    casa: str
    cuota: float
    monto: float = 0.0


@dataclass
class Arbitraje:
    grupo: Grupo
    mercado: str
    apuestas: list[Apuesta]
    suma: float                     # suma de 1/cuota (menor que 1 = hay ganancia)
    monto_total: float = 0.0
    ganancia: float = 0.0           # en dólares, en el peor resultado, con los montos redondeados
    revisar: str = ""

    @property
    def porcentaje(self) -> float:
        return (1 / self.suma - 1) * 100

    @property
    def evento(self) -> str:
        return f"{self.grupo.base.local} vs {self.grupo.base.visita}"


def nombre_resultado(mercado: str, r: str, g: Grupo) -> str:
    if r == "1":
        return f"Gana {g.base.local}"
    if r == "2":
        return f"Gana {g.base.visita}"
    if r == "X":
        return "Empate"
    linea = mercado.split(" ", 1)[1] if " " in mercado else ""
    return f"Más de {linea}" if r == "MAS" else f"Menos de {linea}"


def repartir(apuestas: list[Apuesta], monto: float, redondeo: float = 1.0) -> float:
    """Reparte el monto para cobrar lo mismo pase lo que pase. Devuelve la ganancia del peor caso."""
    suma = sum(1 / a.cuota for a in apuestas)
    for a in apuestas:
        exacto = monto * (1 / a.cuota) / suma
        a.monto = round(round(exacto / redondeo) * redondeo, 2) if redondeo else round(exacto, 2)
    puesto = sum(a.monto for a in apuestas)
    return round(min(a.monto * a.cuota for a in apuestas) - puesto, 2)


def buscar_arbitrajes(eventos: list[Evento], monto: float = 100.0, minimo_pct: float = 0.0,
                      redondeo: float = 1.0, sospechoso_pct: float = 10.0,
                      ahora: dt.datetime | None = None, solo_con_ganancia: bool = True) -> list[Arbitraje]:
    """Todas las combinaciones con ganancia, de mayor a menor. No usa partidos que ya empezaron.
    Las que con los montos redondeados ya no ganan se dejan fuera (David 2026-12-18), salvo solo_con_ganancia=False."""
    ahora = ahora or dt.datetime.now(dt.timezone.utc)
    futuros = [e for e in eventos if e.inicio is None or e.inicio > ahora]
    hallados: list[Arbitraje] = []
    for g in agrupar(futuros):
        mercados = {m for e in g.eventos for m in e.cuotas}
        for mercado in sorted(mercados):
            necesarios = RESULTADOS.get(tipo_mercado(mercado))
            if not necesarios:
                continue
            mejor: dict[str, Apuesta] = {}
            for i, ev in enumerate(g.eventos):
                for r, c in ev.cuotas.get(mercado, {}).items():
                    if i in g.girados and tipo_mercado(mercado) != "TOTAL":
                        r = GIRAR.get(r, r)
                    if r in necesarios and (r not in mejor or c > mejor[r].cuota):
                        mejor[r] = Apuesta(r, ev.casa, c)
            if any(r not in mejor for r in necesarios):
                continue
            apuestas = [mejor[r] for r in necesarios]
            if len({a.casa for a in apuestas}) < 2:
                continue        # todo en una sola casa: casi siempre es un error de lectura
            suma = sum(1 / a.cuota for a in apuestas)
            if suma >= 1:
                continue
            arb = Arbitraje(g, mercado, apuestas, suma, monto)
            if arb.porcentaje < minimo_pct:
                continue
            arb.ganancia = repartir(apuestas, monto, redondeo)
            if solo_con_ganancia and arb.ganancia <= 0:
                continue
            avisos = []
            if arb.porcentaje >= sospechoso_pct:
                avisos.append("ganancia muy alta: revise que sea el mismo partido y el mismo mercado")
            if g.girados:
                avisos.append("una casa tiene local y visita al revés")
            if arb.ganancia <= 0:
                avisos.append("con el redondeo ya no deja ganancia")
            generales = sorted({e.casa for e in g.eventos if e.general} & {a.casa for a in apuestas})
            if generales:
                avisos.append("cuotas leídas con el lector general en " + ", ".join(generales)
                              + ": confirme partido y cuota en la casa")
            arb.revisar = "; ".join(avisos)
            hallados.append(arb)
    return sorted(hallados, key=lambda a: a.porcentaje, reverse=True)


# ---------------------------------------------------------------- mostrar y guardar
def hora(d: dt.datetime | None) -> str:
    return d.astimezone(ECUADOR).strftime("%d/%m %H:%M") if d else ""


def fila(a: Arbitraje) -> dict:
    g = a.grupo
    return {
        "ganancia_pct": f"{a.porcentaje:.2f} %",
        "ganancia": f"$ {a.ganancia:.2f}",
        "evento": a.evento,
        "deporte": g.base.deporte,
        "inicio": hora(g.base.inicio),
        "mercado": a.mercado,
        "apuestas": "\n".join(f"{nombre_resultado(a.mercado, x.resultado, g)}: ${x.monto:g} en {x.casa} "
                              f"(cuota {x.cuota:.2f})" for x in a.apuestas),
        "retorno": retorno(a),
        "revisar": a.revisar,
    }


def retorno(a: Arbitraje) -> str:
    """Cuánto se invierte y, según el resultado, cuánto se cobra y cuánto se gana (con los montos redondeados)."""
    invertido = sum(x.monto for x in a.apuestas)
    lineas = [f"Inviertes ${invertido:,.2f} en total"]
    for x in a.apuestas:
        cobra = x.monto * x.cuota
        lineas.append(f"{nombre_resultado(a.mercado, x.resultado, a.grupo)}: cobras ${cobra:,.2f} "
                      f"(${x.monto:g} x {x.cuota:.2f}) y ganas ${cobra - invertido:,.2f}")
    return "\n".join(lineas)


COLUMNAS = [("ganancia_pct", "Ganancia %", 11), ("ganancia", "Ganancia $", 11), ("evento", "Partido", 40),
            ("deporte", "Deporte", 14), ("inicio", "Empieza (Ecuador)", 16), ("mercado", "Mercado", 12),
            ("apuestas", "Cuánto poner en cada casa", 60),
            ("retorno", "Inversión y retorno", 60), ("revisar", "Revisar", 45)]


def guardar_excel(arbitrajes: list[Arbitraje], estado: list[dict], ruta) -> Path:
    filas = [fila(a) for a in arbitrajes]
    datos = [[f[c] for c, _, _ in COLUMNAS] for f in filas]
    amarillas = {(i, len(COLUMNAS) - 1) for i, f in enumerate(filas) if f["revisar"]}
    casas = [[e["casa"], e["estado"], e.get("eventos", 0), e.get("detalle", "")] for e in estado]
    hojas = [excel.Hoja("Arbitrajes", [(t, w) for _, t, w in COLUMNAS], datos, amarillas=amarillas),
             excel.Hoja("Casas leídas", [("Casa", 18), ("Estado", 16), ("Partidos", 10), ("Detalle", 70)], casas,
                        amarillas={(i, 1) for i, e in enumerate(estado) if e["estado"] != "Leída"})]
    return excel.guardar(hojas, ruta)


def texto_a_fecha(t: str) -> dt.datetime | None:
    """Fecha ISO de las casas ('2026-12-16T01:00:00Z') o '16/12/2026 20:00' (hora de Ecuador)."""
    t = (t or "").strip()
    if not t:
        return None
    try:
        d = dt.datetime.fromisoformat(t.replace("Z", "+00:00"))
    except ValueError:
        m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})\s+(\d{1,2}):(\d{2})", t)
        if not m:
            return None
        dd, mm, aa, hh, mi = map(int, m.groups())
        d = dt.datetime(aa, mm, dd, hh, mi)
    return d if d.tzinfo else d.replace(tzinfo=ECUADOR)
