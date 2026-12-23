"""Más información financiera de SmartGob (3.47, pedido de David 22/12: «que explore bien SmartGob y me dé más
información financiera: dónde está el dinero o con qué se pagó»).

`smartgob.Recorrido.bajar_finanzas` baja, una vez por año, los otros reportes de Reportes Presupuesto (cédula
presupuestaria, registros de compromisos, certificaciones, reformas, disponibilidad, estado de ejecución) a
Documentos\\Matriz PP\\SmartGob\\Finanzas, y el avance del POA (consulta pública). Este módulo los LEE tal como
vengan (cada reporte tiene sus columnas: se busca la fila de títulos) y arma «FINANZAS SMARTGOB <fecha>.xlsx»:
  - RESUMEN: qué se bajó, de qué año, cuántas filas y cuántas son del Presupuesto Participativo.
  - una hoja por reporte con las filas del PP (partidas que dicen PARTICIPATIVO o que salen en los auxiliares
    de egresos de sus obras); si un reporte no tiene ninguna, va entero.
  - DÓNDE ESTÁ CADA OBRA: cada obra de su matriz con los números de su certificación, compromiso, contrato o
    convenio (los que se saben por el auxiliar de egresos) y en qué fila de qué reporte aparecen.
  - AVANCE POA: las actividades del POA del PP (planificado y ejecutado por mes).
"""
from __future__ import annotations

import datetime as dt
import json
import re
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from . import formato_tablero as F
from . import lectura as L

PALABRA_PP = "PARTICIPATIVO"


# ------------------------------------------------------------------ leer un reporte cualquiera
def _es_texto(v) -> bool:
    return isinstance(v, str) and bool(v.strip()) and not re.fullmatch(r"[\d.,\s$-]+", v.strip())


def tabla(filas: list[list]) -> tuple[list[str], list[list]]:
    """(títulos, filas) de un reporte: la fila de títulos es la primera (de las 40 primeras) con más textos
    cortos; las filas vacías y los títulos repetidos (cada página del reporte los repite) se saltan."""
    mejor, idx = 0, None
    for i, f in enumerate(filas[:40]):
        n = sum(1 for v in f if _es_texto(v) and len(str(v)) < 60)
        if n >= 3 and n > mejor:
            mejor, idx = n, i
    if idx is None:
        return [], [list(f) for f in filas if any(v not in (None, "") for v in f)]
    cab = [str(v).strip() if v not in (None, "") else f"Columna {j + 1}" for j, v in enumerate(filas[idx])]
    clave = [L.norm(c) for c in cab]
    datos = []
    for f in filas[idx + 1:]:
        f = list(f) + [None] * (len(cab) - len(f))
        if not any(v not in (None, "") for v in f):
            continue
        if [L.norm(v) for v in f[:len(cab)]] == clave:
            continue
        datos.append(f[:max(len(cab), len(f))])
    # columnas que nunca traen nada se quitan
    usadas = [j for j in range(len(cab)) if any(j < len(f) and f[j] not in (None, "") for f in datos)]
    return [cab[j] for j in usadas], [[f[j] if j < len(f) else None for j in usadas] for f in datos]


def nombre_y_anio(ruta: Path) -> tuple[str, str]:
    m = re.match(r"(.+?) (20\d\d)$", ruta.stem)
    return (m.group(1), m.group(2)) if m else (ruta.stem, "")


def leer_todo(carpeta: Path) -> list[dict]:
    """Cada reporte bajado: {'nombre', 'anio', 'ruta', 'titulos', 'filas', 'error'}."""
    from .pagos_smartgob import filas_de_xlsx
    out = []
    for ruta in sorted(Path(carpeta).glob("*.xls*")):
        if ruta.name.startswith("~$"):
            continue
        nombre, anio = nombre_y_anio(ruta)
        d = {"nombre": nombre, "anio": anio, "ruta": ruta, "titulos": [], "filas": [], "error": ""}
        try:
            d["titulos"], d["filas"] = tabla(filas_de_xlsx(ruta))
        except Exception as e:  # noqa: BLE001  (un reporte raro no para a los demás)
            d["error"] = str(e)
        out.append(d)
    return out


# ------------------------------------------------------------------ qué filas son del PP y de qué obra
def _texto_fila(f: list) -> str:
    return " ".join(str(v) for v in f if v not in (None, ""))


def partidas_pp(compromisos) -> set[str]:
    """Códigos de partida (como «7.5.01.05.003») que usan los compromisos del PP."""
    out = set()
    for c in compromisos:
        cod = str(getattr(c, "partida", "") or "").split(" - ")[0].strip()
        if re.search(r"\d+\.\d+", cod):
            out.add(cod)
    return out


# Certificaciones y compromisos se numeran aparte y se escriben igual: la certificación 0000051-2025 y el compromiso
# 0000051-2025 son cosas distintas. Por eso cada número va con su clase (3.51; antes se mezclaban obras).
CERT, COMP = "certificación", "compromiso"
_RX_NUMERO = re.compile(r"(?<![\w/.,-])(\d{1,8})\s*[-/]\s*(20\d\d)(?![\w/-])")
_RX_SOLO = re.compile(r"0\d{4,8}")


def _clase(texto) -> str:
    """Lo último que nombra el texto: certificación, compromiso o ''."""
    t = L.norm(texto)
    a, b = t.rfind("CERTIFICA"), t.rfind("COMPROM")
    return "" if a == b else (CERT if a > b else COMP)


def clave_numero(clase: str, numero) -> tuple | None:
    """(clase, número sin ceros, año) de «0000041-2025»."""
    m = _RX_NUMERO.fullmatch(str(numero or "").strip())
    return (clase, m.group(1).lstrip("0"), m.group(2)) if m and m.group(1).strip("0") else None


def numeros_pp(compromisos) -> set[tuple]:
    """Números de certificación y compromiso del PP."""
    out = set()
    for c in compromisos:
        out |= {clave_numero(CERT, getattr(c, "certificacion", "")), clave_numero(COMP, getattr(c, "compromiso", ""))}
    return out - {None}


def numeros_de_fila(f: list, titulos: list, nombre: str = "", anio: str = "") -> set[tuple]:
    """Las certificaciones y compromisos que nombra una fila. La clase sale de lo que dice la celda antes del número
    («COMPROMISO: 0000030-2025»), del título de la columna o del reporte. Si no se sabe, no cuenta: el número propio
    de una reforma no es un compromiso."""
    out = set()
    for j, v in enumerate(f):
        if not isinstance(v, str) or not any(ch.isdigit() for ch in v):
            continue
        titulo = _clase(titulos[j]) if j < len(titulos) else ""
        solo = _RX_SOLO.fullmatch(v.strip())                  # «0000041» sin año: el del reporte
        hallados = [(solo.group(0), anio, 0)] if solo and anio else [
            (m.group(1), m.group(2), m.start()) for m in _RX_NUMERO.finditer(v)]
        entera = solo or _RX_NUMERO.fullmatch(v.strip())
        for n, a, ini in hallados:
            clase = _clase(v[max(0, ini - 40):ini]) or ((titulo or _clase(nombre)) if entera else "")
            if clase and n.strip("0"):
                out.add((clase, n.lstrip("0"), a))
    return out


def es_pp(texto: str, partidas: set[str], numeros=frozenset(), de_fila=frozenset()) -> bool:
    return PALABRA_PP in L.norm(texto) or any(p in texto for p in partidas) or bool(set(numeros) & set(de_fila))


def codigos_por_obra(proyecto, compromisos) -> list[dict]:
    """Por cada obra de su matriz: parroquia, obra y los números conocidos (certificación, compromiso, contrato o
    convenio), sacados del cruce que ya hace MatrizPP con el auxiliar de egresos y de lo que dice la matriz.
    «claves» = certificaciones y compromisos; «codigos» = contratos y convenios; «numeros» = todos, para mostrar."""
    from . import uniones as U
    from .pagos_smartgob import cruzar, matrices_de
    por_id: dict = {}
    por_nombre: dict = {}
    for o in getattr(proyecto, "obras", None) or []:
        d = {"id": o.id, "parroquia": o.parroquia, "obra": o.obra, "barrio": o.barrio, "fila": o.fila,
             "numeros": set(), "claves": {}, "codigos": {}}
        por_id[o.id] = d
        por_nombre.setdefault((o.parroquia, o.obra), []).append(d)
    try:
        dentro, _fuera = cruzar(list(compromisos), matrices_de(proyecto))
    except Exception:  # noqa: BLE001
        dentro = {}
    for par, lista in dentro.items():
        for c, obras in lista:
            for ob in obras:
                for d in por_nombre.get((par, ob), []):
                    for clase, n in ((CERT, c.certificacion), (COMP, c.compromiso)):
                        k = clave_numero(clase, n)
                        if k:
                            d["claves"][k] = f"{clase} {str(n).strip()}"
                    if c.contrato:
                        d["codigos"][U.normalizar(c.contrato)] = str(c.contrato).strip()
    for f in getattr(proyecto, "filas", None) or []:        # lo escrito en la matriz: solo para ESA fila
        d = por_id.get(f.get("id"))
        if d is None:
            continue
        for texto in (f.get("contrato"), f.get("convenio")):
            for c in L.contratos_en(texto) + L.convenios_en(texto):
                if c:
                    d["codigos"].setdefault(U.normalizar(c), c)
    for d in por_id.values():
        d["numeros"] = set(d["claves"].values()) | set(d["codigos"].values())
    return list(por_id.values())


def fila_legible(f: list, titulos: list) -> str:
    """«Fecha: 29/01/2025 · Beneficiario: ... · Pagado: 75.58»: cada dato con su título, sin vacíos ni ceros."""
    out = []
    for j, v in enumerate(f):
        if v in (None, "", 0):
            continue
        if isinstance(v, (dt.date, dt.datetime)):
            v = f"{v:%d/%m/%Y}"
        elif isinstance(v, float):
            v = f"{v:,.2f}"
        v = " ".join(str(v).split())
        v = v[:157] + "..." if len(v) > 160 else v            # que un texto largo no tape los montos del final
        titulo = " ".join(str(titulos[j]).split()) if j < len(titulos) else ""
        out.append(v if not titulo or re.fullmatch(r"Columna \d+", titulo) else f"{titulo}: {v}")
    return " · ".join(out)


def donde_esta(obras: list[dict], reportes: list[dict]) -> list[dict]:
    """En qué fila de qué reporte sale cada número. Cada fila se lee una sola vez y se busca por índice."""
    from . import uniones as U
    por_numero: dict = {}
    por_codigo: dict = {}
    raros = {c for d in obras for c in d["codigos"] if c not in U.codigos_en(c)}     # p. ej. SP-048-PSM-2024
    raros_n = {c: f" {L.norm(c)} " for c in raros if L.norm(c)}
    for r in reportes:
        nombre = f"{r['nombre']} {r['anio']}".strip()
        vistas = set()
        for f in r["filas"]:
            t = _texto_fila(f)
            if t in vistas or sum(1 for v in f if v not in (None, "")) < 2:   # repetida, o solo un subtítulo
                continue
            vistas.add(t)
            t = fila_legible(f, r.get("titulos") or [])
            for k in numeros_de_fila(f, r.get("titulos") or [], r["nombre"], r["anio"]):
                por_numero.setdefault(k, []).append((nombre, t))
            codigos = {U.normalizar(c) for c in U.codigos_en(t)}
            if raros_n:
                tn = f" {L.norm(t)} "
                codigos |= {c for c, n in raros_n.items() if n in tn}
            for c in codigos:
                por_codigo.setdefault(c, []).append((nombre, t))
    out = []
    for d in obras:
        halladas: dict = {}
        for claves, indice in ((d["claves"], por_numero), (d["codigos"], por_codigo)):
            for k, visto in sorted(claves.items(), key=lambda x: x[1]):
                for donde in indice.get(k, []):
                    halladas.setdefault(donde, []).append(visto)   # una fila sale una vez, con todos sus números
        for (nombre, t), nums in halladas.items():
            out.append({"id": d["id"], "parroquia": d["parroquia"], "barrio": d["barrio"], "obra": d["obra"],
                        "numero": "; ".join(nums), "reporte": nombre, "fila": t[:1200]})
    return out


def leer_poa(ruta: Path, parroquias=()) -> list[dict]:
    """Actividades del POA (consulta pública) del PP: las que dicen PARTICIPATIVO o nombran una parroquia suya."""
    try:
        datos = json.loads(Path(ruta).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []
    pars = [L.norm(p) for p in parroquias if p]
    out = []
    for x in datos if isinstance(datos, list) else []:
        t = L.norm(f"{x.get('actividad', '')} {x.get('pdot', '')}")
        if PALABRA_PP in t or any(p and p in t for p in pars):
            out.append(x)
    return out


# ------------------------------------------------------------------ Excel
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]


_NO_ES_DINERO = re.compile(r"\b(ANO|PERIODO|MES|NRO|NO|NUM|NUMERO|N|ORDEN|CODIGO|RUC|CI|CEDULA|CANTIDAD|DIAS)\b")


def _hoja_tabla(wb, nombre: str, titulo: str, sub: str, cab: list[str], filas: list[list]) -> None:
    ws = F._hoja(wb, nombre[:31])
    fila = F._titulo(ws, titulo, sub, max(1, len(cab)))
    cols = [(c, "", max(10, min(45, len(c) + 4))) for c in cab]
    F._cabecera(ws, fila, cols)
    titulos = [L.norm(c) for c in cab] + [""] * max((len(f) for f in filas), default=0)
    for i, f in enumerate(filas, 1):
        for j, v in enumerate(f, 1):
            if isinstance(v, str):
                v = ILLEGAL_CHARACTERS_RE.sub("", v)          # signos invisibles que Excel no acepta
            formato = ("dd/mm/yyyy" if isinstance(v, (dt.date, dt.datetime)) else
                       F.DINERO if isinstance(v, (int, float)) and not _NO_ES_DINERO.search(titulos[j - 1]) else None)
            F._celda(ws, fila + i, j, v, formato=formato)
    F._fin_tabla(ws, fila, len(cab), len(filas), col_fija=1)


def armar_excel(carpeta: Path, destino: Path, proyecto=None, compromisos=()) -> Path:
    reportes = leer_todo(carpeta)
    poa = Path(carpeta) / "Avance POA.json"
    if not reportes and not poa.exists():
        raise RuntimeError("Todavía no hay reportes financieros bajados: pulse «Actualizar SmartGob» (Paso 2).")
    partidas, numeros = partidas_pp(compromisos), numeros_pp(compromisos)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # RESUMEN
    resumen = []
    hojas = []
    usados: set = set()
    for r in reportes:
        pp = [f for f in r["filas"] if es_pp(_texto_fila(f), partidas, numeros, numeros_de_fila(f, r["titulos"], r["nombre"],
                                                                                               r["anio"]))]
        r["pp"] = pp
        nombre = f"{r['nombre']} {r['anio']}".strip()[:31]
        while nombre in usados:
            nombre = nombre[:29] + f"_{len(usados)}"
        usados.add(nombre)
        hojas.append((nombre, r))
        bajado = dt.datetime.fromtimestamp(r["ruta"].stat().st_mtime).strftime("%d/%m/%Y")
        resumen.append([r["nombre"], r["anio"], len(r["filas"]), len(pp), bajado,
                        r["error"] or ("" if pp else "Ninguna fila dice PARTICIPATIVO ni una partida del PP: va entero"),
                        r["ruta"].name])
    ws = F._hoja(wb, "RESUMEN")
    fila = F._titulo(ws, "Información financiera de SmartGob",
                     "Reportes de Reportes Presupuesto bajados por MatrizPP. " + F.generado(), 7)
    cols = [("Reporte", "", 28), ("Año", "", 7), ("Filas", "", 8), ("Del PP", "", 8), ("Bajado", "", 11),
            ("Nota", "", 50), ("Archivo", "", 34)]
    F._cabecera(ws, fila, cols)
    for i, f in enumerate(resumen, 1):
        for j, v in enumerate(f, 1):
            F._celda(ws, fila + i, j, v, centro=j in (2, 3, 4, 5))
    F._fin_tabla(ws, fila, len(cols), len(resumen), col_fija=1)
    # DÓNDE ESTÁ CADA OBRA
    if proyecto is not None:
        obras = codigos_por_obra(proyecto, compromisos)
        filas = donde_esta(obras, reportes)
        sin = [d for d in obras if not d["numeros"]]
        ws = F._hoja(wb, "DONDE ESTA CADA OBRA")
        fila = F._titulo(ws, "Dónde aparece cada obra en los reportes financieros",
                         "Por los números de su certificación, compromiso, contrato o convenio. "
                         f"{len(sin)} obras no tienen todavía ningún número conocido.", 6)
        cols = [("Parroquia", "", 16), ("Barrio", "", 24), ("Obra", "", 40), ("Número", "", 30), ("Reporte", "", 26),
                ("Lo que dice la fila", "", 90)]
        F._cabecera(ws, fila, cols)
        for i, d in enumerate(filas, 1):
            for j, k in enumerate(("parroquia", "barrio", "obra", "numero", "reporte", "fila"), 1):
                F._celda(ws, fila + i, j, ILLEGAL_CHARACTERS_RE.sub("", str(d[k] or "")), negrita=k == "numero")
        F._fin_tabla(ws, fila, len(cols), len(filas), col_fija=4)
    # una hoja por reporte
    for nombre, r in hojas:
        filas = r["pp"] or r["filas"]
        sub = (f"{len(r['pp'])} de {len(r['filas'])} filas son del Presupuesto Participativo." if r["pp"]
               else f"Todas las filas ({len(r['filas'])}): ninguna dice PARTICIPATIVO.")
        if r["error"]:
            sub = f"No se pudo leer: {r['error']}"
        _hoja_tabla(wb, nombre, f"{r['nombre']} {r['anio']}", sub, r["titulos"] or
                    [f"Columna {j + 1}" for j in range(max((len(f) for f in filas), default=1))], filas)
    # AVANCE POA
    if poa.exists():
        pars = proyecto.parroquias() if proyecto is not None and hasattr(proyecto, "parroquias") else ()
        act = leer_poa(poa, pars)
        cab = ["Período", "Código", "Actividad", "Dirección responsable"] + \
              [f"{m.capitalize()} {t}" for m in MESES for t in ("planificado", "ejecutado")] + \
              ["Total planificado", "Total ejecutado"]
        filas = [[x.get("periodo"), x.get("codigo_actividad"), x.get("actividad"), x.get("direccion_responsable")] +
                 [x.get(f"{m}_{t}") for m in MESES for t in ("planificado", "ejecutado")] +
                 [x.get("total_acumulado_planificado"), x.get("total_acumulado_ejecutado")] for x in act]
        _hoja_tabla(wb, "AVANCE POA", "Avance del POA (consulta pública de SmartGob)",
                    f"{len(act)} actividades del Presupuesto Participativo o de sus parroquias.", cab, filas)
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"FINANZAS SMARTGOB {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    wb.save(ruta)
    return ruta
