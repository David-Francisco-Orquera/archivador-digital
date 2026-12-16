"""Clasificar las obras de un Formato de Inversión (FI) por área y responsable (vialidad, infraestructura, EMAPA…).

Se decide por lo que dice la OBRA (y su sección), no por la columna que trae el FI, que muchas veces está mal.
Ayudan además:
- la misma obra en la matriz de la parroquia (su sector, su observación y el detalle del contrato), y
- lo aprendido: cada corrección que el usuario hace en el tablero se guarda en Documentos y se usa la próxima vez.
Si el FI trae a un lado una tabla «categoría → responsable», se usa esa tabla; si no, la de CATALOGO.
Sin ventana (se prueba con pytest)."""
from __future__ import annotations

import json
import re
from pathlib import Path

import openpyxl

from . import cruce as C
from . import lectura as L

# (categoría, responsable, palabras). «*» al final = cualquier final de palabra; si no, palabra o frase entera.
# Peso: 4 frase muy clara, 3 palabra propia del área, 2 cosa típica, 1 palabra débil.
CATALOGO = [
    ("ALCANTARILLADO", "EMAPA", [("ALCANTARILL*", 4), ("TUBO*", 3), ("TUBERIA*", 2), ("ACEQUIA*", 3),
                                 ("COLECTOR*", 3), ("SUMIDERO*", 3), ("AGUAS SERVIDAS", 4), ("AGUAS LLUVIA*", 4),
                                 ("POZO* DE REVISION", 4), ("CANAL*", 2)]),
    ("AGUA POTABLE", "EMAPA", [("AGUA POTABLE", 5), ("SISTEMA DE AGUA", 4), ("RED DE AGUA", 4), ("MEDIDOR*", 3)]),
    ("VIALIDAD", "OOPP", [("ADOQUIN*", 3), ("EMPEDRAD*", 3), ("ASFALT*", 3), ("PAVIMENT*", 2), ("LASTRAD*", 3),
                          ("BORDILLO*", 3), ("CUNETA*", 3), ("APERTURA DE VIA*", 4), ("VIA", 1), ("VIAS", 1),
                          ("CALLE", 1), ("CALLES", 1), ("CAMINO*", 1), ("ACERA*", 2), ("PUENTE*", 2)]),
    ("INFRAESTRUCTURA", "OOPP", [("CASA COMUNAL", 3), ("CASA BARRIAL", 3), ("SEDE", 2), ("CUBIERTA*", 2),
                                 ("TECHADO", 2), ("CANCHA*", 2), ("POLIDEPORTIVO*", 2), ("CERRAMIENTO*", 2),
                                 ("PARQUE*", 2), ("GRADERIO*", 2), ("BATERIA* SANITARIA*", 3), ("AULA*", 2),
                                 ("JUEGOS*", 2), ("BIOSALUDABLE*", 2), ("GRUTA*", 2), ("PLAZOLETA*", 2),
                                 ("PARADA DE BUS*", 3), ("VISERA*", 2), ("CERAMICA*", 2), ("PISOS", 2),
                                 ("JARDINERA*", 2), ("LUMINARIA*", 2), ("ILUMINACION", 2), ("ALUMBRADO", 2),
                                 ("ESCENARIO*", 2), ("ESPACIO DEPORTIVO", 2), ("MINIDEPARTAMENTO*", 2),
                                 ("CONSTRUCCION*", 1), ("ADECUACION*", 1), ("READECUACION*", 1),
                                 ("REMODELACION*", 1), ("AMPLIACION*", 1), ("MANTENIMIENTO*", 1)]),
    ("SEGURIDAD", "D. SEG. CIUDADANA", [("SEGURIDAD", 3), ("CAMARA*", 3), ("ALARMA*", 3), ("VIDEOVIGILANCIA", 4),
                                        ("BOTON* DE PANICO", 4)]),
    ("GAP", "D. INCLUSION SOCIAL", [("ATENCION PRIORITARIA", 4), ("SECTORES PRIORITARIOS", 4), ("ADULTO* MAYOR*", 4),
                                    ("DISCAPACIDAD*", 4), ("NINOS", 3), ("NINEZ", 3), ("JOVENES", 2),
                                    ("CAMINAMOS JUNTOS", 4)]),
    ("EQUIPOS TECNOLOGICOS", "TICS", [("LAPTOP*", 4), ("COMPUTADOR*", 4), ("IMPRESORA*", 3), ("PROYECTOR*", 3),
                                      ("TABLET*", 3), ("EQUIPOS TECNOLOGICOS", 4), ("EQUIPO* DE COMPUTO", 4)]),
    ("ADQUISICION DE TERRENOS", "D. PLANIFICACION", [("ADQUISICION DE TERRENO*", 6), ("COMPRA DE TERRENO*", 6), ("TERRENO*", 4), ("PREDIO*", 3)]),
    ("PROYECTO ECONOMICO", "D. ECONOMICO", [("EMPRENDIM*", 4), ("PRODUCTIV*", 3), ("ECONOMIC*", 3),
                                            ("MICROEMPRES*", 4), ("FERIA*", 2)]),
    ("PROYECTO CULTURAL", "D. CULTURA", [("INSTRUMENTO* MUSICAL*", 4), ("MUSICA*", 3), ("DANZA*", 3),
                                         ("CULTURA*", 3), ("TRAJE*", 2), ("VESTIMENTA*", 2)]),
    ("PROYECTO AMBIENTAL", "D. AMBIENTE", [("GUARDABOSQUE*", 4), ("REFOREST*", 4), ("AMBIENT*", 3), ("ARBOL*", 3),
                                           ("VIVERO*", 3), ("RECICLAJE", 3)]),
    ("MATERIALES ASEO, OFICINA", "D. ADMINISTRATIVA", [("SUMINISTRO*", 3), ("ASEO", 3), ("OFICINA", 2),
                                                       ("PAPELERIA", 3), ("SERVICIOS BASICOS", 4),
                                                       ("ASISTENTE ADMINISTRATIVO", 4), ("GASTOS ADMINISTRATIVOS", 3)]),
    ("MUEBLES, EQUIPOS DE AMPLIFICACIÓN", "D. PARTICIPACION CIUDADANA", [
        ("CARPA*", 4), ("SILLA*", 3), ("MESA*", 3), ("MUEBLE*", 3), ("AMPLIFICACION", 4), ("PARLANTE*", 4),
        ("EQUIPO* DE SONIDO", 4), ("MICROFONO*", 3), ("VAJILLA*", 3), ("MENAJE", 3)]),
]
NINGUNA = "INFRAESTRUCTURA"          # si nada coincide, se propone esta y se marca para revisar


def _patron(p: str) -> re.Pattern:
    partes = [re.escape(w[:-1]) + r"\w*" if w.endswith("*") else re.escape(w) for w in p.split()]
    return re.compile(r"\b" + r"\s+".join(partes) + r"\b")


_PATRONES = {cat: [(_patron(p), peso) for p, peso in palabras] for cat, _r, palabras in CATALOGO}


def _clave(t: str) -> str:
    return L.norm(t)


# ------------------------------------------------------------------ lo aprendido (en Documentos, nunca en el repo)
def ruta_aprendido() -> Path:
    from piezas import rutas
    return rutas.carpeta_datos() / "clasificacion_aprendida.json"


def aprendido() -> dict:
    try:
        return json.loads(ruta_aprendido().read_text(encoding="utf-8")).get("obras", {})
    except (OSError, ValueError):
        return {}


def aprender(obra: str, categoria: str) -> dict:
    """Guarda la corrección del usuario: la próxima vez esa obra (o una casi igual) va a esa categoría."""
    obras = aprendido()
    if categoria:
        obras[_clave(obra)] = categoria
    else:
        obras.pop(_clave(obra), None)
    r = ruta_aprendido()
    r.parent.mkdir(parents=True, exist_ok=True)
    r.write_text(json.dumps({"obras": obras}, ensure_ascii=False, indent=1), encoding="utf-8")
    return obras


# ------------------------------------------------------------------ puntaje
def puntajes(texto: str) -> dict[str, float]:
    """Puntaje por categoría. Lo que aparece primero en la frase pesa más (suele ser lo que se hace)."""
    t = _clave(texto)
    out = {}
    largo = max(len(t), 1)
    for cat, pats in _PATRONES.items():
        s = 0.0
        for rx, peso in pats:
            for m in rx.finditer(t):
                s += peso * (1.5 if m.start() < largo * 0.25 else 1.0)
        if s:
            out[cat] = s
    return out


def clasificar(obra: str, seccion: str = "", contexto: str = "", fi_dice: str = "", sector_matriz: str = "",
               catalogo: dict | None = None, aprendidas: dict | None = None) -> dict:
    """{categoria, responsable, confianza (alta/media/baja), motivo, fi_dice, distinto}."""
    catalogo = catalogo or {c: r for c, r, _p in CATALOGO}
    aprendidas = aprendido() if aprendidas is None else aprendidas
    k = _clave(obra)

    def salida(cat, conf, motivo):
        dice = fi_dice.strip()
        return {"categoria": cat, "responsable": catalogo.get(cat) or dict((c, r) for c, r, _p in CATALOGO).get(cat, ""),
                "confianza": conf, "motivo": motivo, "fi_dice": dice,
                "distinto": bool(dice) and _clave(dice) != _clave(cat)}

    if k in aprendidas:
        return salida(aprendidas[k], "alta", "usted la corrigió antes")
    parecida = max(((C.parecido(obra, o), o) for o in aprendidas), default=(0, ""))
    if parecida[0] >= 0.85:
        return salida(aprendidas[parecida[1]], "alta", "casi igual a una obra que usted corrigió")

    s = puntajes(obra)
    for cat, v in puntajes(seccion).items():
        s[cat] = s.get(cat, 0) + 0.6 * v
    for cat, v in puntajes(contexto).items():
        s[cat] = s.get(cat, 0) + 0.5 * v
    sm = _clave(sector_matriz)
    for cat in _PATRONES:
        if sm and sm == _clave(cat):
            s[cat] = s.get(cat, 0) + 2
    if not s:
        dice = _clave(fi_dice)
        cat = next((c for c in _PATRONES if _clave(c) == dice), NINGUNA)
        return salida(cat, "baja", "no se reconoció ninguna palabra; revisar")
    orden = sorted(s.items(), key=lambda x: -x[1])
    cat, top = orden[0]
    seg = orden[1][1] if len(orden) > 1 else 0
    conf = "alta" if top >= 3 and top >= 1.8 * seg else "media" if top > seg else "baja"
    palabras = list(dict.fromkeys(m.group(0).lower() for rx, _p in _PATRONES[cat] for m in rx.finditer(_clave(obra))))[:3]
    motivo = ("por «" + "», «".join(palabras) + "»") if palabras else "por la sección o el contrato"
    if conf != "alta" and len(orden) > 1:
        motivo += f"; también podría ser {orden[1][0].lower()}"
    return salida(cat, conf, motivo)


# ------------------------------------------------------------------ leer el FI
def catalogo_en_fi(ruta) -> dict:
    """Si el FI trae a un lado la tabla «categoría → responsable», la devuelve; si no, {}."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb.worksheets[0]
    conocidas = {_clave(c) for c in _PATRONES}
    pares = {}
    for fila in ws.iter_rows(max_row=min(ws.max_row, 200)):
        txt = [(c.column, str(c.value).strip()) for c in fila if isinstance(c.value, str) and c.value.strip()]
        for i, (col, t) in enumerate(txt):
            if _clave(t) in conocidas and i + 1 < len(txt) and col >= 8 and len(txt[i + 1][1]) <= 40:
                pares[t.strip()] = txt[i + 1][1]
    return pares if len(pares) >= 3 else {}


def _contexto_matriz(fila_fi: dict, parroquia: str, p) -> tuple[str, str]:
    """(sector, texto) de la obra parecida en la matriz de esa parroquia: observaciones y detalle del contrato."""
    if p is None:
        return "", ""
    mejor, o_mejor = 0.0, None
    for o in p.obras:
        if L.norm(o.parroquia) != L.norm(parroquia):
            continue
        v = max(C.parecido(fila_fi["obra"], o.obra), C.parecido(o.obra, fila_fi["obra"]))
        if L.norm(o.barrio) == L.norm(fila_fi["barrio"]):
            v += 0.15
        if v > mejor:
            mejor, o_mejor = v, o
    if o_mejor is None or mejor < 0.55:
        return "", ""
    extra = [*o_mejor.observaciones.values()]
    extra += [f"{r['detalle_obra']} {r['detalle_hoja']}" for r in p.filas if r["id"] == o_mejor.id]
    return o_mejor.sector, " ".join(str(x) for x in extra if x)


def clasificar_fi(ruta, p=None) -> dict:
    """Todas las obras del FI con su categoría propuesta, y el total por categoría y por responsable."""
    parroquia, anio, total, filas = L.leer_fi(ruta)
    propio = catalogo_en_fi(ruta)
    catalogo = {c: r for c, r, _p in CATALOGO}
    for c, r in propio.items():
        catalogo[next((k for k in catalogo if _clave(k) == _clave(c)), c)] = r
    apr = aprendido()
    out = []
    for f in filas:
        sector, texto = _contexto_matriz(f, parroquia, p)
        c = clasificar(f["obra"], f["seccion"], texto, f["sector"], sector, catalogo, apr)
        out.append({**f, **c})
    por_cat, por_resp = {}, {}
    for f in out:
        por_cat[f["categoria"]] = round(por_cat.get(f["categoria"], 0) + (f["valor"] or 0), 2)
        por_resp[f["responsable"]] = round(por_resp.get(f["responsable"], 0) + (f["valor"] or 0), 2)
    return {"fi": Path(ruta).name, "parroquia": parroquia, "anio": anio, "total": total, "filas": out,
            "por_categoria": por_cat, "por_responsable": por_resp, "catalogo": catalogo,
            "catalogo_del_fi": bool(propio)}


def areas(resultados: list[dict]) -> list[list[str]]:
    """[[área, responsable], …] para el selector del tablero: las del catálogo (con lo que traiga cada FI)."""
    cat = {c: r for c, r, _p in CATALOGO}
    for r in resultados:
        cat.update(r.get("catalogo") or {})
    return [[c, r] for c, r in cat.items()]


def exportar(ruta_fi, salida, p=None) -> Path:
    """COPIA del FI (sin tocar sus hojas) + hoja «FI CLASIFICADO» con el formato del tablero."""
    import shutil

    from . import formato_tablero as F
    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(ruta_fi, salida)
    wb = openpyxl.load_workbook(salida)
    F.hoja_fi_clasificado(wb, [clasificar_fi(ruta_fi, p)])
    wb.save(salida)
    return salida
