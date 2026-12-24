"""Buscar en el SERCOP las obras de su matriz que no tienen proceso escrito (David y su jefa, 23/12/2026).

«A veces en el SERCOP un proyecto le cambian de nombre con lo que envían en un principio en el convenio. Lo que no
se encuentra: primero separar por sectores y segundo ver palabras parecidas de tanto lo que hay en el SERCOP como lo
que dice el convenio.»

Para cada obra con valor y sin código de proceso en su matriz se buscan los procesos del Municipio en la lista del
SERCOP y se les pone un puntaje de 0 a 100:
  - 25  el proceso nombra la parroquia de la obra (si nombra otras parroquias y no la suya, no es candidato)
  - 15  mismo sector (vialidad, agua potable, alcantarillado, infraestructura, seguridad...)
  - 30  palabras de la obra que están en el proceso, por su raíz, con sinónimos (adoquinado = adoquín,
        casa barrial = casa comunal, techado = cubierta, videovigilancia = cámaras...) y aunque estén mal escritas
        (EDUACTIVA = EDUCATIVA); con 4 palabras iguales ya es el máximo
  - 10  3 palabras iguales o más (suelen ser nombres: «Agustín Cueva Dávila», «Obispo Mosquera»)
  - 10  el barrio de la obra está en el proceso
  -  5  otra obra de su misma parroquia ya tiene escrito ese proceso (un proceso suele llevar varias obras)
  -  5  monto parecido (±15 %)
  El año del proceso tiene que estar entre un año antes y dos después de los años con valor de la obra.
Solo se muestran los de 40 puntos o más; 60 o más = candidato fuerte. Nada se une solo: usted dice «Sí, es esa» o
«No es», y se guarda con las demás uniones en Documentos\\Matriz PP\\datos\\uniones_confirmadas.json. Lo que dice
«No es» no se vuelve a proponer. Esto NO cambia su matriz ni el Excel 3: solo informa.
"""
from __future__ import annotations

import re
from functools import lru_cache

from . import clasificar as K
from . import cruce as C
from . import lectura as L
from . import uniones as U

FUERTE, MINIMO, TOPE = 60, 40, 3

# palabra -> raíz común (lo mismo dicho de otra forma)
SINONIMOS = {
    "ADOQUINADO": "ADOQUIN", "ADOQUINADOS": "ADOQUIN", "ADOQUINAMIENTO": "ADOQUIN", "ADOQUINES": "ADOQUIN",
    "READOQUINADO": "ADOQUIN", "ASFALTADO": "ASFALTO", "ASFALTICA": "ASFALTO", "ASFALTICO": "ASFALTO",
    "PAVIMENTO": "ASFALTO", "PAVIMENTACION": "ASFALTO", "EMPEDRADOS": "EMPEDRADO", "LASTRADO": "LASTRE",
    "BORDILLOS": "BORDILLO", "ACERAS": "ACERA", "VEREDA": "ACERA", "VEREDAS": "ACERA",
    "VIDEOVIGILANCIA": "CAMARA", "VIGILANCIA": "CAMARA", "CAMARAS": "CAMARA", "VIDEO": "CAMARA",
    "ALARMAS": "ALARMA", "TECHADO": "CUBIERTA", "TECHO": "CUBIERTA", "VICERA": "CUBIERTA", "VISERA": "CUBIERTA",
    "CUBIERTAS": "CUBIERTA", "BARRIAL": "COMUNAL", "COMUNALES": "COMUNAL", "CASAS": "CASA", "SEDE": "COMUNAL",
    "CERRAMIENTOS": "CERRAMIENTO", "CERCA": "CERRAMIENTO", "CERCO": "CERRAMIENTO", "MALLA": "CERRAMIENTO",
    "GRADERIOS": "GRADERIO", "GRADAS": "GRADERIO", "CANCHAS": "CANCHA", "POLIDEPORTIVO": "CANCHA",
    "LUMINARIAS": "LUZ", "LUMINARIA": "LUZ", "ILUMINACION": "LUZ", "ALUMBRADO": "LUZ",
    "BATERIAS": "BATERIA", "SANITARIAS": "SANITARIO", "SANITARIA": "SANITARIO", "BANOS": "SANITARIO",
    "BANO": "SANITARIO", "ESCUELA": "EDUCATIVA", "COLEGIO": "EDUCATIVA", "EDUCATIVAS": "EDUCATIVA",
    "UNIDADES": "UNIDAD", "PARQUES": "PARQUE", "INFANTILES": "INFANTIL", "JUEGOS": "INFANTIL",
    "ALCANTARILLADOS": "ALCANTARILLADO", "COLECTOR": "ALCANTARILLADO", "SERVIDAS": "ALCANTARILLADO",
    "VIAS": "VIA", "CALLES": "CALLE", "AULAS": "AULA",
}
# palabras que no dicen qué obra es (trámite, verbos de obra, lugares genéricos)
VACIAS = set("""CONSTRUCCION CONSTRUCCIONES ADQUISICION MANTENIMIENTO IMPLEMENTACION ADECUACION ADECUACIONES
READECUACION ARREGLO MEJORAMIENTO INTERVENCION REMODELACION AMPLIACION TERMINACION CONTINUACION CULMINACION
REHABILITACION REPARACION COLOCACION INSTALACION PRIMERA SEGUNDA TERCERA ETAPA FASE PROYECTO PROYECTOS VARIOS VARIAS
SECTORES PRESUPUESTO PARTICIPATIVO PARROQUIAS URBANAS RURALES RURAL URBANA CANTON IBARRA MIGUEL GOBIERNO AUTONOMO
DESCENTRALIZADO MUNICIPAL GADM PROVINCIA IMBABURA ENTRE DESDE HASTA TOTAL TODO TODA SUS LAS LOS DEL PARA CON POR
OBRA OBRAS APORTE COMPRA""".split()) | C.VACIAS
# las 12 parroquias de Ibarra (como las nombra el SERCOP), además de las de su matriz
PARROQUIAS_IBARRA = ["SAN FRANCISCO", "SAGRARIO", "CARANQUI", "ALPACHACA", "PRIORATO", "AMBUQUI", "ANGOCHAGUA",
                     "LA CAROLINA", "LA ESPERANZA", "LITA", "SALINAS", "SAN ANTONIO"]
_PAQUETE = re.compile(r"\b(VARIOS|VARIAS|PROYECTOS|PRESUPUESTO PARTICIPATIVO)\b")


@lru_cache(maxsize=50_000)
def raiz(w: str) -> str:
    w = SINONIMOS.get(w, w)
    for suf in ("AMIENTO", "ACIONES", "ACION", "ADOS", "ADAS", "ADO", "ADA", "ES", "S"):
        if len(w) > len(suf) + 4 and w.endswith(suf):
            return SINONIMOS.get(w[:-len(suf)], w[:-len(suf)])
    return w


@lru_cache(maxsize=50_000)
def raices(texto: str) -> frozenset:
    return frozenset(raiz(w) for w in L.norm(texto).split() if len(w) >= 4 and not w.isdigit() and w not in VACIAS)


@lru_cache(maxsize=20_000)
def _sectores(texto: str) -> frozenset:
    return frozenset(K.puntajes(texto))


@lru_cache(maxsize=20_000)
def sector(texto: str) -> str:
    s = K.puntajes(texto)
    return max(s, key=s.get) if s else ""


def _variantes(par: str) -> list[str]:
    n = U.parroquia(par)                           # sin «EL» delante (SAGRARIO = EL SAGRARIO)
    v = {n, re.sub(r"^(LA|LAS|LOS) ", "", n)}
    if n.startswith("SAN ANTONIO"):
        v.add("SAN ANTONIO")
    return [x for x in v if len(x) >= 4]


@lru_cache(maxsize=200_000)
def _nombra(par: str, texto_norm: str) -> bool:
    return any(re.search(r"\b" + re.escape(x) + r"\b", texto_norm) for x in _variantes(par))


def anio_de(codigo: str, fila: dict) -> int | None:
    m = re.search(r"-(20\d\d)-", f"-{codigo}-") or re.search(r"(20\d\d)", str(fila.get("_anio") or fila.get("fecha")
                                                                                  or ""))
    return int(m.group(1)) if m else None


def clave(par: str, obra: str, proceso: str) -> str:
    """Una unión = una obra de su matriz (parroquia + nombre) + un proceso del SERCOP. No depende de la fila."""
    return "|".join(["SERCOP", U.parroquia(par), L.norm(obra)[:120], proceso])


def _procesos_escritos(p) -> dict[str, set]:
    """parroquia -> procesos escritos en su matriz (o en contratos y convenios) para alguna obra."""
    out: dict[str, set] = {}
    for f in getattr(p, "filas", None) or []:
        for x in str(f.get("proceso") or "").split(","):
            if x.strip():
                out.setdefault(U.parroquia(f.get("parroquia", "")), set()).add(x.strip())
    return out


def obras_sin_proceso(p) -> list:
    """Obras con valor en algún año y sin ningún código de proceso (ni escrito ni sugerido)."""
    con = {f["id"] for f in getattr(p, "filas", None) or [] if str(f.get("proceso") or "").strip()}
    return [o for o in getattr(p, "obras", None) or []
            if o.id not in con and any((L.num(v) or 0) > 0 for v in (o.valores or {}).values())]


@lru_cache(maxsize=500)
def _otras(par: str, todas: tuple) -> tuple:
    mia = U.parroquia(par)
    return tuple(x for x in todas if U.parroquia(x) not in mia and mia not in U.parroquia(x))


@lru_cache(maxsize=20_000)
def _tramos(desc: str) -> tuple:
    """Raíces de cada parte del texto (separadas por comas) junto con la siguiente. Un proceso suele llevar varias
    obras: «cerramiento» de una y «casa comunal» de otra no son la misma obra (3.53, foto de David 24/12)."""
    partes = [raices(x) for x in re.split(r"[,;]", desc) if x.strip()]
    return tuple(a | b for a, b in zip(partes, partes[1:])) or tuple(partes)


def _nombra_barrio(barrio: str, parroquia: str, texto_norm: str, rt: frozenset) -> float:
    """1 = nombra el barrio, 0.5 = una parte. Con números tiene que ser el mismo: 16 de Abril no es 28 de Abril."""
    n = L.norm(barrio)
    m = re.search(r"\b\d+( DE)? [A-Z]+", n)
    if m:
        return 1.0 if re.search(r"\b" + re.escape(m.group(0)) + r"\b", texto_norm) else 0.0
    rb = raices(barrio) - raices(parroquia)
    return 1.0 if rb and rb <= rt else (0.5 if rb & rt else 0.0)


def puntuar(o, codigo: str, s: dict, escritos: set, todas_parroquias: list[str]) -> tuple[int, list[str]]:
    """(puntaje, motivos) de un proceso del SERCOP para una obra. Puntaje 0 = no es candidato."""
    desc = str(s.get("descripcion") or s.get("titulo") or "")
    nd = L.norm(desc)
    anios = [int(a) for a, v in (o.valores or {}).items() if str(a).isdigit() and (L.num(v) or 0) > 0]
    a = anio_de(codigo, s)
    if anios and a and not (min(anios) - 1 <= a <= max(anios) + 2):
        return 0, []
    nombra = _nombra(o.parroquia, nd)
    if not nombra and any(_nombra(x, nd) for x in _otras(o.parroquia, tuple(todas_parroquias))):
        return 0, []                               # nombra otras parroquias y no la suya
    ro, rt = raices(o.obra), raices(desc)
    comunes = max(({w for w in ro if w in tr or (len(w) >= 6 and any(C._casi_igual(w, x) for x in tr))}
                   for tr in _tramos(desc)), key=len, default=set())
    pal = min(1.0, len(comunes) / min(len(ro), 4)) if ro else 0.0
    barrio = _nombra_barrio(o.barrio, o.parroquia, nd, rt)
    so = sector(o.obra)
    mismo_sector = bool(so) and so in _sectores(desc)
    otra = codigo in escritos
    total = sum(L.num(v) or 0 for v in (o.valores or {}).values())
    monto = L.num(s.get("monto")) or 0
    parecido_monto = bool(total and monto and abs(monto - total) <= 0.15 * total)
    if not (comunes or barrio or (nombra and mismo_sector and parecido_monto)):
        return 0, []                               # solo misma parroquia y sector no dice qué obra es (3.51)
    puntos = round(25 * nombra + 15 * mismo_sector + 30 * pal + 10 * (len(comunes) >= 3) + 10 * barrio + 5 * otra
                   + 5 * parecido_monto)
    motivos = []
    if nombra:
        motivos.append(f"nombra la parroquia {o.parroquia}")
    if barrio:
        motivos.append("nombra el barrio" if barrio == 1 else "nombra parte del barrio")
    if mismo_sector:
        motivos.append(f"mismo sector ({so.lower()})")
    if comunes:
        motivos.append("palabras: " + ", ".join(sorted(comunes)).lower())
    if otra:
        motivos.append("otra obra de su parroquia ya tiene este proceso")
    if parecido_monto:
        motivos.append("monto parecido")
    if _PAQUETE.search(nd):
        motivos.append("es un proceso con varias obras")
    return puntos, motivos


def _memoria(p, sercop: dict) -> dict:
    """Puntajes ya calculados de este proyecto (3.51: decir «Sí» o «No» no vuelve a comparar todo desde cero)."""
    m = getattr(p, "_puntajes_sercop", None)
    if m is None or m[0] is not sercop or m[1] != len(sercop):
        m = (sercop, len(sercop), {})
        try:
            p._puntajes_sercop = m
        except AttributeError:
            pass
    return m[2]


def buscar(p, confirmadas: dict | None = None, avance=None) -> list[dict]:
    """Una fila por obra sin proceso: sus candidatos del SERCOP (los mejores primero) y lo que usted ya dijo."""
    avance = avance or (lambda i, n, texto: None)
    sercop = getattr(p, "sercop", None) or {}
    if not sercop:
        return []
    conf = U.leer() if confirmadas is None else confirmadas
    escritos = _procesos_escritos(p)
    pars = sorted({o.parroquia for o in getattr(p, "obras", None) or []} | set(PARROQUIAS_IBARRA))
    obras = obras_sin_proceso(p)
    out = []
    puntajes = _memoria(p, sercop)
    for i, o in enumerate(obras, 1):
        if i % 20 == 1 or i == len(obras):
            avance(i, len(obras), "obras buscadas en el SERCOP")
        mias = escritos.get(U.parroquia(o.parroquia), set())
        cands, elegida = [], None
        if o.id not in puntajes:
            puntajes[o.id] = {}
            for codigo, s in sercop.items():
                puntos, motivos = puntuar(o, codigo, s, mias, pars)
                if puntos >= MINIMO:
                    puntajes[o.id][codigo] = (puntos, motivos)
        prefijo = clave(o.parroquia, o.obra, "")
        dichas = {k[len(prefijo):] for k in conf if k.startswith(prefijo) and U.respuesta(conf, k) == "si"}
        for codigo in list(puntajes[o.id]) + sorted((dichas - set(puntajes[o.id])) & set(sercop)):
            s = sercop[codigo]
            k = prefijo + codigo
            resp = U.respuesta(conf, k)
            if resp == "no":
                continue
            puntos, motivos = puntajes[o.id].get(codigo) or puntuar(o, codigo, s, mias, pars)
            c = {"proceso": codigo, "descripcion": str(s.get("descripcion") or s.get("titulo") or ""),
                 "fecha": str(s.get("fecha") or "")[:10], "monto": L.num(s.get("monto")),
                 "tipo": str(s.get("tipo") or ""), "puntaje": puntos, "por_que": "; ".join(motivos),
                 "clave": k, "respuesta": resp}
            if resp == "si":
                elegida = c
            cands.append(c)
        cands.sort(key=lambda c: (c["respuesta"] != "si", -c["puntaje"], c["proceso"]))
        cands = cands[:TOPE]
        total = round(sum(L.num(v) or 0 for v in (o.valores or {}).values()), 2)
        estado = ("Confirmada por usted" if elegida else "Candidato fuerte" if cands and cands[0]["puntaje"] >= FUERTE
                  else "Candidato posible" if cands else "Sin candidato")
        out.append({"id": o.id, "parroquia": o.parroquia, "hoja": o.hoja, "fila": o.fila, "barrio": o.barrio,
                    "obra": o.obra, "sector": sector(o.obra),
                    "anios": ", ".join(str(a) for a, v in sorted((o.valores or {}).items()) if (L.num(v) or 0) > 0),
                    "valor": total, "estado": estado, "elegida": elegida["proceso"] if elegida else "",
                    "candidatos": cands})
    return out


# ------------------------------------------------------------------ pedir al portal solo lo que falta (3.52)
def busquedas(obras, anio: int | None = None, hoy: int | None = None) -> list[tuple[int, str]]:
    """[(año, texto)] para pedir al portal SOLO por las obras que faltan (David 24/12: «x proyecto del 2026 falta,
    entonces solo buscar de esos años... y buscar palabras clave de esa obra»).

    El nombre cambia en el camino, pero la parroquia y el barrio casi nunca: primero va la parroquia (trae todo lo
    que la nombra ese año), luego el barrio y al final las 2 palabras más propias de la obra. Años: los que tienen
    valor en la matriz y el siguiente (a veces se publica un año después). anio = solo las obras de ese año."""
    import time

    from .quipux_web import clave_barrio
    hoy = hoy or time.localtime().tm_year
    veces: dict[str, int] = {}
    for o in obras:
        for r in raices(o.obra):
            veces[r] = veces.get(r, 0) + 1
    niveles: list[dict] = [{}, {}, {}]
    for o in obras:
        anios = [int(a) for a, v in (o.valores or {}).items() if str(a).isdigit() and (L.num(v) or 0) > 0]
        if anio is not None:
            anios = [a for a in anios if a == anio]
        anios = sorted({b for a in anios for b in (a, a + 1) if b <= hoy})
        if not anios:
            continue
        lugar = set(L.norm(o.parroquia).split()) | set(L.norm(o.barrio).split())
        propias = sorted({w for w in L.norm(o.obra).split() if len(w) >= 5 and not w.isdigit() and w not in VACIAS
                          and w not in lugar and w not in SINONIMOS},
                         key=lambda w: (veces.get(raiz(w), 0), -len(w), w))[:2]
        parroquia = min(_variantes(o.parroquia), key=len, default="")
        barrio = re.sub(r"^(DE|DEL|EN) (LA |EL |LOS |LAS )?", "", clave_barrio(o.barrio))
        if "IBARRA" in barrio or (parroquia and parroquia in barrio):
            barrio = ""                            # «Bellavista de Caranqui» ya sale al buscar «Caranqui»
        for nivel, textos in zip(niveles, ([parroquia], [barrio], propias)):
            for x in textos:
                if len(x) >= 4:
                    for a in anios:
                        nivel[(a, x)] = None
    return list(dict.fromkeys(x for n in niveles for x in n))


def cuantas_se_hallaron(p, obras, ruta_csv) -> dict:
    """Después de buscar: cuántas de las obras que faltaban tienen ahora un proceso parecido."""
    from types import SimpleNamespace
    sercop, _n, _m = C.leer_sercop(ruta_csv)
    r = resumen(buscar(SimpleNamespace(obras=list(obras), filas=getattr(p, "filas", None) or [], sercop=sercop)))
    fuertes = r["Candidato fuerte"] + r["Confirmada por usted"]
    return {"obras": len(obras), "fuertes": fuertes, "posibles": r["Candidato posible"],
            "nada": len(obras) - fuertes - r["Candidato posible"]}


def al_reves(p, lista: list[dict], confirmadas: dict | None = None) -> list[dict]:
    """Procesos del SERCOP que nombran una parroquia de la matriz (o se parecen a una obra) y NO están en la matriz,
    con las obras que faltan que más se les parecen. Lo dijo David: «los que están en el SERCOP y no en ningún otro
    lado pueden ser los que nos faltan»."""
    sercop = getattr(p, "sercop", None) or {}
    escritos = {x for v in _procesos_escritos(p).values() for x in v} | {x["elegida"] for x in lista if x["elegida"]}
    pars = sorted({o.parroquia for o in getattr(p, "obras", None) or []})
    anios = [int(a) for o in getattr(p, "obras", None) or [] for a, v in (o.valores or {}).items()
             if str(a).isdigit() and (L.num(v) or 0) > 0]
    conf = U.leer() if confirmadas is None else confirmadas
    parecidas: dict[str, list] = {}
    memoria = _memoria(p, sercop)
    for x in lista:
        if x["elegida"]:
            continue
        for codigo, (puntos, motivos) in memoria.get(x["id"], {}).items():
            if U.respuesta(conf, clave(x["parroquia"], x["obra"], codigo)) != "no":
                parecidas.setdefault(codigo, []).append((puntos, x, motivos))
    out = []
    for codigo, s in sercop.items():
        a = anio_de(codigo, s)
        if codigo in escritos or not anios or (a and not min(anios) <= a <= max(anios) + 1):
            continue
        desc = str(s.get("descripcion") or s.get("titulo") or "")
        mias = [x for x in pars if _nombra(x, L.norm(desc))]
        obras = sorted(parecidas.get(codigo, []), key=lambda t: (-t[0], t[1]["fila"]))[:TOPE]
        if mias or obras:
            out.append({"proceso": codigo, "anio": a, "descripcion": desc, "monto": L.num(s.get("monto")),
                        "fecha": str(s.get("fecha") or "")[:10], "parroquias": ", ".join(mias),
                        "obras": [{"puntaje": n, "parroquia": x["parroquia"], "hoja": x["hoja"], "fila": x["fila"],
                                   "barrio": x["barrio"], "obra": x["obra"], "por_que": "; ".join(m)}
                                  for n, x, m in obras]})
    return sorted(out, key=lambda x: (-(x["obras"][0]["puntaje"] if x["obras"] else 0), -(x["anio"] or 0),
                                      x["proceso"]))


def resumen(lista: list[dict]) -> dict:
    n = {"Confirmada por usted": 0, "Candidato fuerte": 0, "Candidato posible": 0, "Sin candidato": 0}
    for x in lista:
        n[x["estado"]] = n.get(x["estado"], 0) + 1
    return n


def texto_para_revision(x: dict) -> str:
    """Lo que va en la columna SERCOP de «Revisar mi matriz»."""
    if x["elegida"]:
        return f"{x['elegida']} (confirmado por usted)"
    if x["candidatos"]:
        c = x["candidatos"][0]
        return f"Posible: {c['proceso']} ({c['puntaje']} puntos; confírmelo en el tablero, SERCOP)"
    return ""


# ------------------------------------------------------------------ Excel (hoja dentro de «Revisar mi matriz»)
COLS = [("Estado", "estado", 18), ("Parroquia", "parroquia", 16), ("Hoja", "hoja", 14), ("Fila", "fila", 7),
        ("Barrio", "barrio", 24), ("Obra en su matriz", "obra", 46), ("Sector", "sector", 16),
        ("Años con valor", "anios", 14), ("Valor en su matriz", "valor", 15), ("Puntaje", "puntaje", 9),
        ("Proceso del SERCOP", "proceso", 30), ("Qué dice el SERCOP", "descripcion", 70),
        ("Monto SERCOP", "monto", 15), ("Fecha", "fecha", 11), ("Por qué se parece", "por_que", 50)]


def hoja_excel(wb, lista: list[dict], hay_sercop: bool) -> None:
    from . import formato_tablero as F
    ws = wb.create_sheet("SERCOP CANDIDATOS")
    n = resumen(lista)
    sub = ("Obras con valor y sin código de proceso en su matriz, buscadas en la lista del SERCOP por sector, "
           "parroquia, barrio y palabras parecidas. " + ", ".join(f"{k}: {v}" for k, v in n.items()) +
           ". Confírmelas en el tablero (SERCOP): nada se une solo. " + F.generado()) if hay_sercop else (
           "Todavía no hay lista del SERCOP (recuadro 4 de la ventana): no se buscó. " + F.generado())
    f = F._titulo(ws, f"Obras sin proceso: candidatos en el SERCOP ({len(lista)})", sub, len(COLS))
    F._cabecera(ws, f, COLS)
    cab = f
    color = {"Confirmada por usted": "E6F4EA", "Candidato fuerte": "E6F4EA", "Candidato posible": "FFF4D6",
             "Sin candidato": "FDECEC"}
    filas = 0
    for x in lista:
        for j, c in enumerate(x["candidatos"] or [{}]):
            f += 1
            filas += 1
            d = {**x, **{k: c.get(k) for k in ("proceso", "descripcion", "monto", "fecha", "por_que", "puntaje")}}
            if j:
                d["estado"] = "  otra opción"
            for col, (_t, k, _a) in enumerate(COLS, 1):
                F._celda(ws, f, col, d.get(k), fondo=color.get(d["estado"]) if k == "estado" else None,
                         negrita=k == "obra" and not j, centro=k in ("fila", "puntaje"),
                         formato='"$" #,##0.00' if k in ("valor", "monto") else None)
    F._fin_tabla(ws, cab, len(COLS), filas, col_fija=6)


COLS_REVES = [("Proceso del SERCOP", "proceso", 30), ("Año", "anio", 7), ("Fecha", "fecha", 11),
              ("Qué dice el SERCOP", "descripcion", 70), ("Monto SERCOP", "monto", 15),
              ("Parroquias que nombra", "parroquias", 22), ("¿Cuál obra de su matriz puede ser?", "obra", 60),
              ("Puntaje", "puntaje", 9), ("Por qué se parece", "por_que", 50)]


def hoja_al_reves(wb, lista: list[dict]) -> None:
    from . import formato_tablero as F
    ws = wb.create_sheet("SERCOP SIN OBRA")
    con = sum(1 for x in lista if x["obras"])
    f = F._titulo(ws, f"Procesos del SERCOP que no están en su matriz ({len(lista)})",
                  f"Pueden ser obras suyas publicadas con otro nombre: {con} se parecen a una obra que no tiene proceso. "
                  "Si es la misma, confírmela en el tablero (SERCOP). " + F.generado(), len(COLS_REVES))
    F._cabecera(ws, f, COLS_REVES)
    cab = f
    for x in lista:
        f += 1
        mejor = x["obras"][0] if x["obras"] else {}
        d = {**x, "puntaje": mejor.get("puntaje"), "por_que": mejor.get("por_que"),
             "obra": "\n".join(f"{o['parroquia']}, fila {o['fila']}, {o['barrio']}: {o['obra']} ({o['puntaje']})"
                               for o in x["obras"]) or "Ninguna se parece"}
        for col, (_t, k, _a) in enumerate(COLS_REVES, 1):
            F._celda(ws, f, col, d.get(k), centro=k in ("anio", "puntaje"),
                     fondo=("E6F4EA" if (d["puntaje"] or 0) >= FUERTE else "FFF4D6") if k == "obra" and x["obras"]
                     else None, formato='"$" #,##0.00' if k == "monto" else None)
    F._fin_tabla(ws, cab, len(COLS_REVES), len(lista), col_fija=2)
