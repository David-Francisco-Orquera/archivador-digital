"""Buscar VARIOS temas de una sola vez para armar un informe (1.4), SIN ventana (así se prueba con pytest).

David 27/12/2026: «usar el buscador de Quipux con contexto para explorar del 2023 al 2026 y ver qué podemos hacer con
los dos informes que me piden». Con la búsqueda normal había que escribir un tema, esperar y repetir.

La lista de temas es texto que se puede corregir. Una línea por tema:
    3 | mesa de diálogo          -> informe 3, busca esa frase en el asunto y en el texto
    3, 6 | de: Persona Uno       -> informes 3 y 6, documentos que firma esa persona
    6 | para: Persona Uno        -> informe 6, documentos que le llegan
    # esto es un comentario
Cada tema terminado se guarda: si se detiene o se corta la sesión, al volver a buscar sigue con lo que falta."""
from __future__ import annotations

import datetime as dt
import json
import re
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

from piezas import excel, rutas
from piezas import quipux as Q

from . import historia

MAX_PAGINAS = 12               # por tema y por año: un tema muy general no puede comerse toda la tarde
TITULOS = {"3": "Estrategias de gobernabilidad implementadas",
           "6": "Actividades y resultados relacionados con la estabilidad institucional"}
TEMAS_INICIALES = """\
# Una línea por tema:  número del informe | lo que se busca.  Borre o agregue los que quiera.
# Con «de:» busca lo que firma una persona y con «para:» lo que le llega.
3 | mesa de diálogo
3 | mesas de trabajo
3 | asamblea ciudadana
3 | audiencia pública
3 | veeduría
3 | silla vacía
3 | rendición de cuentas
3, 6 | conflictos sociales
3, 6 | conflictividad
6 | estabilidad institucional
6 | acuerdos y compromisos
6 | acta de compromiso
6 | mediación
6 | paro nacional
6 | articulación interinstitucional
"""


@dataclass(frozen=True)
class Tema:
    informes: tuple[str, ...]
    texto: str = ""
    de: str = ""
    para: str = ""

    def nombre(self) -> str:
        return self.texto or (f"de: {self.de}" if self.de else f"para: {self.para}")

    def consulta(self, desde: str, hasta: str) -> Q.Consulta:
        return Q.Consulta(texto=self.texto, remitente=self.de, destinatario=self.para, desde=desde, hasta=hasta)


def leer_temas(texto: str) -> tuple[list[Tema], list[str]]:
    """(temas, líneas que no se entienden)."""
    temas, malas = [], []
    for linea in str(texto or "").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#"):
            continue
        nums, sep, que = linea.partition("|")
        que = " ".join(que.split())
        informes = tuple(dict.fromkeys(re.findall(r"\w+", nums)))
        m = re.match(r"(de|para)\s*:\s*(.+)$", que, re.I)
        util = m.group(2).strip() if m else que
        if not sep or not informes or len(util) < 3:           # Quipux pide al menos 3 letras
            malas.append(linea)
            continue
        t = Tema(informes, **({m.group(1).lower(): util} if m else {"texto": util}))
        if t not in temas:
            temas.append(t)
    return temas, malas


# ------------------------------------------------------------------ la lista de temas de la persona
def ruta_temas() -> Path:
    return rutas.carpeta_trabajo() / "temas para informes.txt"


def temas_guardados() -> str:
    try:
        return ruta_temas().read_text(encoding="utf-8")
    except OSError:
        return TEMAS_INICIALES


def guardar_temas(texto: str) -> None:
    ruta_temas().write_text(texto, encoding="utf-8")


# ------------------------------------------------------------------ el avance (para seguir donde quedó)
def ruta_avance() -> Path:
    return rutas.carpeta_trabajo() / "avance de los informes.json"


def _clave(t: Tema, desde: str, hasta: str, url: str) -> str:
    c = t.consulta(desde, hasta)
    if hasta[:4] == f"{dt.date.today():%Y}":        # «hasta hoy»: mañana sigue con lo que falta, no empieza de cero
        hasta = hasta[:4]
    return "|".join([url, Q.norm(c.texto), Q.norm(c.remitente), Q.norm(c.destinatario), desde, hasta])


def leer_avance() -> dict:
    try:
        d = json.loads(ruta_avance().read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def _guardar_avance(d: dict) -> None:
    p = ruta_avance()
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    tmp.replace(p)


def faltan(temas: list[Tema], desde: str, hasta: str, url: str) -> list[Tema]:
    hechos = leer_avance()
    return [t for t in temas if _clave(t, desde, hasta, url) not in hechos]


# ------------------------------------------------------------------ juntar
def juntar(por_tema: list[tuple[Tema, list[dict]]]) -> list[dict]:
    """Cada documento UNA vez, con los temas y los informes en que salió. Primero los que salen en más temas."""
    out: dict[str, dict] = {}
    for t, docs in por_tema:
        for d in docs:
            k = d.get("numero") or d.get("id")
            x = out.setdefault(k, {**d, "lo_tienen": list(d.get("lo_tienen") or []), "temas": [], "informes": []})
            if t.nombre() not in x["temas"]:
                x["temas"].append(t.nombre())
            for i in t.informes:
                if i not in x["informes"]:
                    x["informes"].append(i)
            for p in d.get("lo_tienen") or []:
                if p not in x["lo_tienen"]:
                    x["lo_tienen"].append(p)
    return sorted(out.values(), key=lambda d: (len(d["temas"]), d.get("fecha", ""), d.get("numero", "")), reverse=True)


# ------------------------------------------------------------------ buscar (en segundo plano)
def buscar(t, conectar, con, temas: list[Tema], desde: str, hasta: str, al_avanzar=None, de_nuevo: bool = False) -> dict:
    """Busca los temas uno tras otro con UNA sola entrada a Quipux. `conectar` = nucleo.conectar."""
    con = conectar(t, con)
    con.sesion.parado = lambda: bool(t is not None and t.parar)
    avance = {} if de_nuevo else leer_avance()
    por_tema, problemas, sin_hacer, corte = [], [], [], ""
    for n, tema in enumerate(temas, 1):
        k = _clave(tema, desde, hasta, con.url)
        if k in avance:
            por_tema.append((tema, avance[k]["documentos"]))
            problemas += avance[k]["problemas"]
            continue
        if corte:
            sin_hacer.append(tema.nombre())
            continue
        parcial: list[dict] = []

        def avisar(i, total, texto, n=n, tema=tema):
            if t is not None:
                t.avisar(n - 1, len(temas), f"«{tema.nombre()}» · {texto}")

        def avanza(docs, _p, tema=tema, parcial=parcial):
            parcial[:] = docs
            if al_avanzar is not None:
                al_avanzar(juntar(por_tema + [(tema, docs)]), problemas)
        try:
            docs, malos = Q.buscar(con.sesion, con.ruta, con.campos, tema.consulta(desde, hasta), aviso=avisar,
                                   al_avanzar=avanza, max_paginas=MAX_PAGINAS)
        except Q.QuipuxError as e:                    # se detuvo o se cerró la sesión: queda lo que ya vino
            corte = str(e)
            sin_hacer.append(tema.nombre())
            if parcial:
                por_tema.append((tema, list(parcial)))
            continue
        malos = [f"«{tema.nombre()}» {m}" for m in malos]
        por_tema.append((tema, docs))
        problemas += malos
        if not any("página" in m and "solo" not in m for m in malos):     # con un error de red se repite la próxima vez
            avance[k] = {"documentos": docs, "problemas": malos}
            _guardar_avance(avance)
    if corte:
        problemas.append(f"Se cortó: {corte}")
    return {"documentos": juntar(por_tema), "problemas": problemas, "sin_hacer": sin_hacer, "temas": temas,
            "cuantos": [(x.nombre(), x.informes, docs) for x, docs in por_tema], "desde": desde, "hasta": hasta,
            "url": con.url}


# ------------------------------------------------------------------ Excel
def guardar_excel(r: dict, ruta) -> Path:
    """Una hoja por informe (para marcar qué sirve), una con los trámites y otra con cuántos salieron por año."""
    docs, url = r["documentos"], r.get("url", Q.URL)
    anios = [str(a) for a in range(int(r["desde"][:4]), int(r["hasta"][:4]) + 1)]
    cols = [("¿Sirve?", 9), ("Año", 7), ("Fecha", 12), ("Número", 30), ("Asunto", 80), ("De (firma)", 34),
            ("Para", 34), ("Tipo", 14), ("Estado", 14), ("Lo tiene ahora", 36), ("Referencia", 24),
            ("Temas en que salió", 40), ("Enlace (lo marca leído)", 30)]
    hojas = [excel.Hoja("LEAME", [("Qué trae este archivo", 130)], [[x] for x in _leame(r)])]
    informes = list(dict.fromkeys(i for t in r["temas"] for i in t.informes))
    for i in informes:
        suyos = [d for d in docs if i in d["informes"]]
        hojas.append(excel.Hoja(f"INFORME {i}"[:31], cols, [
            ["", str(d.get("fecha", ""))[:4], d.get("fecha", ""), d.get("numero", ""), d.get("asunto", ""),
             d.get("de", ""), d.get("para", ""), d.get("tipo_doc", ""), d.get("estado", ""),
             "; ".join(d.get("lo_tienen") or []), d.get("referencia", ""), "; ".join(d["temas"]), Q.link(d, url)]
            for d in suyos], amarillas={(n, 0) for n in range(len(suyos))}))
    tram = []
    for i in informes:
        for t in historia.resumen([d for d in docs if i in d["informes"]], {}, "")["tramites"]:
            tram.append([i, t.titulo, historia.dmy(t.desde), historia.dmy(t.hasta), len(t.docs), t.situacion,
                         ", ".join(f"{n} ({c})" for n, c in t.lleva), "\n".join(t.historia)[:32000]])
    hojas.append(excel.Hoja("TRAMITES", [("Informe", 9), ("Trámite (asunto del primero)", 60), ("Desde", 12),
                                         ("Hasta", 12), ("Documentos", 11), ("Situación", 50),
                                         ("Lo lleva (firma)", 40), ("Historia", 110)], tram))
    cuenta = []
    for nombre, inf, suyos in r["cuantos"]:
        por = Counter(str(d.get("fecha", ""))[:4] for d in suyos)
        cuenta.append([", ".join(inf), nombre] + [por.get(a, 0) for a in anios] + [len(suyos)])
    hojas.append(excel.Hoja("TEMAS", [("Informe", 10), ("Tema buscado", 44)] + [(a, 8) for a in anios]
                            + [("Total", 9)], cuenta))
    return excel.guardar(hojas, ruta)


def _leame(r: dict) -> list[str]:
    t = [f"Búsqueda en Quipux del {r['desde']} al {r['hasta']}, hecha el {dt.datetime.now():%d/%m/%Y %H:%M}.",
         f"{len(r['documentos'])} documentos distintos. Los que salen en más temas van primero.",
         "Es la lista de Quipux (número, fecha, asunto, quién firma y a quién va): NO se leyó el texto de los documentos.",
         "Un documento sale aquí porque nombra el tema; eso no prueba que la actividad se hizo ni qué resultado tuvo.",
         "En «¿Sirve?» puede poner SI en los que correspondan al informe."]
    for i, titulo in TITULOS.items():
        if any(i in x.informes for x in r["temas"]):
            t.append(f"Hoja «INFORME {i}»: {titulo}.")
    if r["sin_hacer"]:
        t.append("FALTÓ BUSCAR: " + "; ".join(r["sin_hacer"]))
    return t + [f"OJO: {p}" for p in r["problemas"]]
