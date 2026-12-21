"""Lógica del programa, SIN ventana (se prueba con pytest): cargar las matrices, cruzar con contratos y SERCOP,
buscar posibles errores y exportar una COPIA del Excel con el mismo formato, más hojas nuevas al final.
Nunca se modifica el Excel original."""
from __future__ import annotations

import collections
import datetime as dt
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment

from . import clasificar as K
from . import convenios_web as CW
from . import quipux_web as QX
from . import cruce as C
from . import formato_tablero as F
from . import fuentes as FU
from . import lectura as L
from . import otras_hojas as OH
from . import reparar as R

VERDE, AMARILLO, NARANJA, AZUL = "E2EFDA", "FFF2CC", "FCE4D6", "1F4E78"
PISTAS_PP = ["ALPACHACA", "CARANQUI", "PRIORATO", "SAGRARIO", "SAN FRANCISCO", "AMBUQUI", "ANGOCHAGUA", "CAROLINA",
             "ESPERANZA", "LITA", "SALINAS", "SAN ANTONIO", "PRESUPUESTO PARTICIPATIVO", "CASA COMUNAL",
             "CASA BARRIAL", "BARRIO"]


@dataclass
class Proyecto:
    ruta_parroquias: Path
    ruta_contratos: Path | None = None
    ruta_sercop: Path | None = None
    rutas_fi: list = field(default_factory=list)
    obras: list = field(default_factory=list)
    filas: list = field(default_factory=list)          # cruce: una por obra y año
    no_en_matriz: list = field(default_factory=list)
    numeracion: list = field(default_factory=list)
    hallazgos: list = field(default_factory=list)
    fi: list = field(default_factory=list)              # comparación FI vs matriz
    fi_clasificado: list = field(default_factory=list)  # obras de cada FI por área y responsable
    avisos: list = field(default_factory=list)
    n_sercop: int = 0
    n_municipio: int = 0
    sercop: dict = field(default_factory=dict)          # código de proceso -> fila del SERCOP
    convenios_web: list = field(default_factory=list)   # convenios de sus parroquias en la página del Municipio
    quipux: list = field(default_factory=list)          # Quipux del PP (historial: priorizaciones, cambios)

    def parroquias(self) -> list[str]:
        return sorted({o.parroquia for o in self.obras})

    def hoja_de(self, parroquia: str) -> str:
        return next((o.hoja for o in self.obras if o.parroquia == parroquia), parroquia)

    def anios(self) -> list[int]:
        return sorted({r["anio"] for r in self.filas})


def color_fila(r: dict) -> str | None:
    if r["metodo"].startswith("SUGERIDO"):
        return NARANJA
    if r["revisar"]:
        return AMARILLO
    if r["sercop_desc"]:
        return VERDE
    return None


def cargar(t, ruta_parroquias, ruta_contratos=None, ruta_sercop=None, rutas_fi=()) -> Proyecto:
    def paso(i, texto):
        if t is not None:
            t.avisar(i, 6, texto)
    p = Proyecto(Path(ruta_parroquias), Path(ruta_contratos) if ruta_contratos else None,
                 Path(ruta_sercop) if ruta_sercop else None, [Path(x) for x in rutas_fi])
    paso(1, "Leyendo las hojas de cada parroquia")
    p.obras, p.avisos = L.leer_parroquias(p.ruta_parroquias)
    cab, det = {}, []
    if p.ruta_contratos:
        paso(2, "Leyendo contratos y convenios")
        cab, det, _ = L.leer_contratos(p.ruta_contratos)
    sercop = {}
    if p.ruta_sercop and p.ruta_sercop.exists():
        paso(3, "Leyendo procesos del SERCOP")
        sercop, p.n_sercop, p.n_municipio = C.leer_sercop(p.ruta_sercop)
        p.sercop = sercop
    paso(4, "Cruzando")
    p.filas = C.cruzar(p.obras, cab, det, sercop)
    if sercop:
        ref = C.referenciados(p.obras, p.ruta_contratos) if p.ruta_contratos else {
            x for o in p.obras for tx in o.observaciones.values() for x in L.procesos_en(tx)}
        p.no_en_matriz = procesos_no_en_matriz(sercop, ref)
        p.numeracion = C.huecos(sercop)
    paso(5, "Buscando posibles errores en las matrices")
    p.hallazgos = buscar_hallazgos(p.ruta_parroquias, p.obras)
    if p.ruta_contratos:
        p.hallazgos += formulas_rotas(p.ruta_contratos)
    for f in p.rutas_fi:
        paso(6, f"Comparando {f.name}")
        try:
            p.fi += comparar_fi(f, p.obras)
        except Exception as e:  # noqa: BLE001
            p.avisos.append(f"No se pudo leer el FI {f.name}: {e}")
    reclasificar(p)
    aplicar_convenios(p)
    aplicar_quipux(p)
    return p


def aplicar_convenios(p: Proyecto, datos: dict | None = None) -> None:
    """Convenios de la página del Municipio: cuáles son de sus obras (PP) y, con eso, qué procesos del SERCOP que
    no están en la matriz son de una obra del PP. Lo que no se parece a nada queda como «no es del PP»."""
    try:
        p.convenios_web = CW.vincular(CW.leer() if datos is None else datos, p)
    except Exception as e:  # noqa: BLE001
        p.convenios_web = []
        p.avisos.append(f"No se pudieron leer los convenios de la página del Municipio: {e}")
    pp = [c for c in p.convenios_web if c["es_pp"]]
    for x in p.no_en_matriz:
        x.pop("convenio", None)
        x["pista"] = re.sub(r"^Parece la obra del convenio [^;]*(; )?", "", x.get("pista") or "")
        c = CW.para_sercop(pp, x["descripcion"]) if pp else None
        if c:
            x["convenio"] = c["codigo"] or c["titulo"][:60]
            x["pista"] = (f"Parece la obra del convenio {x['convenio']} de {c['parroquia']}"
                          + ("; " + x["pista"] if x["pista"] else ""))


def aplicar_quipux(p: Proyecto, datos: dict | None = None) -> None:
    """Quipux del Presupuesto Participativo (lo que se trajo de Quipux) unidos a sus parroquias y obras."""
    try:
        p.quipux = QX.vincular(QX.leer() if datos is None else datos, p)
    except Exception as e:  # noqa: BLE001
        p.quipux = []
        p.avisos.append(f"No se pudieron leer los Quipux: {e}")


def reclasificar(p: Proyecto) -> None:
    """Vuelve a clasificar las obras de cada FI (después de una corrección del usuario, usa lo aprendido)."""
    p.fi_clasificado = []
    for f in p.rutas_fi:
        try:
            r = K.clasificar_fi(f, p)
            if r["filas"]:
                p.fi_clasificado.append(r)
        except Exception as e:  # noqa: BLE001
            p.avisos.append(f"No se pudo clasificar el FI {f.name}: {e}")


def procesos_no_en_matriz(sercop: dict, referenciados: set) -> list[dict]:
    out = []
    for c, s in sorted(sercop.items(), key=lambda x: x[1]["fecha"]):
        if c.split("-")[0] in C.TIPOS_OBRA and c not in referenciados:
            d = L.norm(s["descripcion"])
            pistas = [x for x in PISTAS_PP if re.search(r"\b" + L.norm(x) + r"\b", d)]
            out.append({"proceso": c, "fecha": s["fecha"][:10], "tipo": s["tipo"], "descripcion": s["descripcion"],
                        "monto": float(s["monto"] or 0), "proveedor": s["proveedor"],
                        "pista": ("Menciona " + ", ".join(pistas)) if pistas else ""})
    return out


# ------------------------------------------------------------------ posibles errores
def formulas_rotas(ruta) -> list[str]:
    wb = openpyxl.load_workbook(ruta)
    out = []
    for ws in wb.worksheets:
        if ws.title == R.HOJA_CAMBIOS:
            continue
        rotas, propias = [], []
        for fila in ws.iter_rows():
            for c in fila:
                if isinstance(c.value, str) and c.value.startswith("="):
                    if "#REF!" in c.value:
                        rotas.append(c.coordinate)
                    elif re.search(r"(?<![A-Z$])\$?" + re.sub(r"(\d+)", r"\\$?\1", c.column_letter) + r"\$?" + str(c.row) + r"(?!\d)",
                                   c.value[1:]):
                        propias.append(f"{c.coordinate} ({c.value})")
        if rotas:
            out.append(f"{Path(ruta).name} › {ws.title}: fórmulas rotas (#REF!) en {', '.join(rotas[:12])}"
                       + (f" y {len(rotas) - 12} más" if len(rotas) > 12 else ""))
        if propias:
            out.append(f"{Path(ruta).name} › {ws.title}: fórmula que se usa a sí misma (referencia circular): "
                       + ", ".join(propias[:5]))
    return out


def buscar_hallazgos(ruta, obras) -> list[str]:
    out = []
    wb = openpyxl.load_workbook(ruta, data_only=True)
    for ws in wb.worksheets:
        if ws.title.strip().upper() in ("RESUMEN",) or ws.title.upper().startswith("PUEBLOS"):
            continue
        mias = [o for o in obras if o.hoja == ws.title]
        if not mias:
            continue
        fila_total = None
        for fila in ws.iter_rows():
            if any(isinstance(c.value, str) and L.norm(c.value) in ("TOTAL GENERAL", "TOTAL PARROQUIAL") for c in fila[:4]):
                fila_total = fila[0].row
                break
        if fila_total is None:
            out.append(f"{ws.title}: no se encontró la fila «TOTAL GENERAL» para comparar sumas.")
            continue
        cols = {}
        for o in mias:
            cols.update(o.col_valor)
        for anio, col in sorted(cols.items()):
            suma = round(sum(o.valores.get(anio, 0) for o in mias), 2)
            total = L.num(ws.cell(fila_total, col).value)
            if total is None:
                continue
            if abs(suma - total) > 1:
                out.append(f"{ws.title} {anio}: las filas suman {suma:,.2f} pero el TOTAL GENERAL dice {total:,.2f} "
                           f"(diferencia {suma - total:,.2f}). Revise qué filas incluye la fórmula del total.")
    if norm_hoja := [ws.title for ws in wb.worksheets if L.norm(ws.title) == "LA ESPERENZA"]:
        out.append(f"La hoja se llama «{norm_hoja[0]}»; el programa la trata como LA ESPERANZA.")
    out += formulas_rotas(ruta)
    return out


# ------------------------------------------------------------------ FI vs matriz
def comparar_fi(ruta_fi, obras) -> list[dict]:
    p_fi, a_fi, tot_fi, fi = L.leer_fi(ruta_fi)
    cand = [o for o in obras if L.norm(o.parroquia) == L.norm(p_fi)]
    pares = []
    for r in fi:
        for o in cand:
            pb = max(C.parecido(r["barrio"], o.barrio), C.parecido(o.barrio, r["barrio"]))
            po = max(C.parecido(r["obra"], o.obra), C.parecido(o.obra, r["obra"]))
            igual = 1.0 if abs((o.valores.get(a_fi) or 0) - r["valor"]) < 0.5 else 0.0
            if pb >= 0.5 or po >= 0.5 or (igual and po >= 0.25):
                pares.append((0.4 * pb + 0.4 * po + 0.2 * igual, r["fila"], o.fila, r, o, po, igual))
    pares.sort(key=lambda x: -x[0])
    usados_fi, usados_m, asig = set(), set(), {}
    for p, ffi, fm, r, o, po, igual in pares:
        if ffi not in usados_fi and fm not in usados_m and (p >= 0.45 or (igual and po >= 0.25)):
            asig[ffi] = (o, p, po)
            usados_fi.add(ffi)
            usados_m.add(fm)
    out = []
    for r in fi:
        o, p, po = asig.get(r["fila"], (None, None, None))
        vm = o.valores.get(a_fi) if o else None
        nota = []
        if not o:
            nota.append("no se encontró en la matriz")
        elif vm is None:
            nota.append(f"la matriz no tiene columna {a_fi}")
        elif abs((vm or 0) - r["valor"]) > 0.009:
            nota.append(f"diferencia {r['valor'] - (vm or 0):,.2f}")
        if o and po is not None and po < 0.3:
            nota.append("mismo barrio, pero la obra escrita es distinta (¿cambio de priorización?)")
        out.append({"fi": Path(ruta_fi).name, "parroquia": p_fi, "anio": a_fi, "fila_fi": r["fila"],
                    "seccion": r["seccion"], "barrio_fi": r["barrio"], "obra_fi": r["obra"], "valor_fi": r["valor"],
                    "fila_matriz": o.fila if o else None, "barrio_matriz": o.barrio if o else "",
                    "obra_matriz": o.obra if o else "", "valor_matriz": vm, "revisar": "; ".join(nota)})
    for o in cand:
        if o.fila not in usados_m and o.valores.get(a_fi):
            out.append({"fi": Path(ruta_fi).name, "parroquia": p_fi, "anio": a_fi, "fila_fi": None, "seccion": "",
                        "barrio_fi": "", "obra_fi": "", "valor_fi": None, "fila_matriz": o.fila,
                        "barrio_matriz": o.barrio, "obra_matriz": o.obra, "valor_matriz": o.valores[a_fi],
                        "revisar": "en la matriz tiene valor, pero no está en el FI"})
    return out


# ------------------------------------------------------------------ exportar
def recortar_filas_vacias(ws, margen: int = 10) -> int:
    """Quita las filas vacías con formato del final (algunas hojas llegan a la fila 3300 sin datos)."""
    ultima = 0
    for fila in ws.iter_rows():
        if any(c.value is not None for c in fila):
            ultima = fila[0].row
    sobra = ws.max_row - (ultima + margen)
    if sobra > 20:
        ws.delete_rows(ultima + margen + 1, sobra)
        return sobra
    return 0


def exportar(p: Proyecto, salida, novedades=None) -> Path:
    """COPIA del Excel de parroquias con el mismo formato y fórmulas + notas del SERCOP + hojas nuevas al final
    (RESUMEN TABLERO, CRUCE SERCOP, SERCOP NO EN MATRIZ, POSIBLES ERRORES, FI VS MATRIZ y TABLERO <hoja> para las
    hojas que no son de una parroquia, como PUEBLOS Y NACIONALIDADES) con el formato del tablero."""
    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    tmp = salida.with_suffix(".tmp.xlsx")
    shutil.copyfile(p.ruta_parroquias, tmp)
    wb = openpyxl.load_workbook(tmp)
    por_id = {o.id: o for o in p.obras}
    for r in p.filas:
        if not r["sercop_desc"]:
            continue
        o = por_id.get(r["id"])
        if not o or r["anio"] not in o.col_obs:
            continue
        celda = wb[o.hoja].cell(o.fila, o.col_obs[r["anio"]])
        texto = (f"SERCOP {r['proceso']}\n{r['sercop_desc'][:180]}\nMonto: {r['sercop_monto']:,.2f}  "
                 f"Fecha: {r['sercop_fecha']}  Tipo: {r['sercop_tipo']}")
        if celda.comment is None:
            celda.comment = Comment(texto, "Matriz PP", width=320, height=130)
    if novedades:                                  # lo que usted marcó «agregar» en Novedades
        from . import novedades as N
        N.aplicar(wb, novedades, p)
    for ws in wb.worksheets:
        recortar_filas_vacias(ws)
    # hojas nuevas al final, con el formato del tablero (mismos estados, colores y palabras)
    d = datos_web(p)
    F.hoja_resumen(wb, d, p.anios())
    F.hoja_cruce(wb, p.filas, lambda r: etapa(r["estado"])[1])
    if p.no_en_matriz:
        F.hoja_no_en_matriz(wb, p.no_en_matriz)
    if p.hallazgos:
        F.hoja_errores(wb, p.hallazgos)
    if p.fi:
        F.hoja_fi(wb, p.fi)
    if p.fi_clasificado:
        F.hoja_fi_clasificado(wb, p.fi_clasificado)
    for t in d.get("otras_hojas", []):            # RESUMEN, PUEBLOS… con el formato del tablero
        F.hoja_tabla(wb, t)
    wb.save(salida)
    tmp.unlink(missing_ok=True)
    return salida


def exportar_contratos(p: Proyecto, salida) -> Path | None:
    """COPIA de contratos y convenios con el mismo formato + nota del SERCOP en cada proceso que se encontró."""
    if not p.ruta_contratos:
        return None
    salida = Path(salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(p.ruta_contratos, salida)
    wb = openpyxl.load_workbook(salida)
    for ws in wb.worksheets:
        for fila in ws.iter_rows(max_row=min(ws.max_row, 400)):
            for c in fila:
                if not isinstance(c.value, str) or c.comment is not None:
                    continue
                for cod in L.procesos_en(c.value):
                    s = p.sercop.get(cod)
                    if s:
                        c.comment = Comment(f"SERCOP {cod}\n{s['descripcion'][:180]}\nMonto: {float(s['monto'] or 0):,.2f}"
                                            f"  Fecha: {s['fecha'][:10]}  Tipo: {s['tipo']}", "Matriz PP",
                                            width=320, height=120)
                        break
    try:
        wb.calculation.fullCalcOnLoad = True
    except AttributeError:
        pass
    wb.save(salida)
    return salida


def exportar_todo(p: Proyecto, carpeta, novedades=None) -> list[Path]:
    """Todas las matrices cargadas salen corregidas y con sus fuentes (hoy 2; a futuro las 5 de la Dirección).
    Los FI son solo datos de entrada: no se exportan."""
    hora = dt.datetime.now().strftime("%Y-%m-%d %H%M")
    carpeta = Path(carpeta)
    hechos = [exportar(p, carpeta / f"{nombre_base(p.ruta_parroquias)} actualizado {hora}.xlsx", novedades)]
    c = exportar_contratos(p, carpeta / f"{nombre_base(p.ruta_contratos)} actualizado {hora}.xlsx") \
        if p.ruta_contratos else None
    return hechos + ([c] if c else [])


def nombre_base(ruta) -> str:
    """«PARROQUIAS_AVANCE reparado 2026-12-11 1520» → «PARROQUIAS_AVANCE» (para no encadenar nombres)."""
    return re.sub(r"\s+(reparado|actualizado)\b.*$", "", Path(ruta).stem) or Path(ruta).stem


# ------------------------------------------------------------------ reparar
def plan_reparacion(p: Proyecto) -> list:
    arreglos = R.diagnosticar(p.ruta_parroquias, p.obras, "P")
    if p.ruta_contratos:
        arreglos += R.diagnosticar(p.ruta_contratos, (), "C")
    return arreglos


def aplicar_reparacion(p: Proyecto, carpeta, decisiones: dict | None = None, recalcular=None) -> dict:
    """Crea copias reparadas (nunca toca los originales), las recalcula con Excel si se puede y
    devuelve sus rutas para que el programa pase a usarlas."""
    from piezas import office
    recalcular = recalcular or office.recalcular_excel
    hora = dt.datetime.now().strftime("%Y-%m-%d %H%M")
    carpeta = Path(carpeta)
    arreglos = plan_reparacion(p)
    out = {"parroquias": None, "contratos": None, "cambios": [], "recalculado": True}
    for clave, ruta in (("parroquias", p.ruta_parroquias), ("contratos", p.ruta_contratos)):
        mios = [a for a in arreglos if ruta and a.archivo == ruta.name]
        if not ruta or not mios:
            continue
        base = nombre_base(ruta)
        destino, hechos = R.reparar(ruta, carpeta / f"{base} reparado {hora}.xlsx", mios, decisiones)
        out[clave] = destino
        out["cambios"] += [dict(h, archivo=ruta.name) for h in hechos]
        try:
            out["recalculado"] = bool(recalcular(destino)) and out["recalculado"]
        except Exception:  # noqa: BLE001
            out["recalculado"] = False
    return out


def resumen(p: Proyecto) -> list[dict]:
    out = []
    for par in p.parroquias():
        fs = [r for r in p.filas if r["parroquia"] == par and r["valor"]]
        out.append({"parroquia": par, "obras": len({r["id"] for r in p.filas if r["parroquia"] == par}),
                    "con_valor": len(fs), "verde": sum(1 for r in fs if color_fila(r) == VERDE),
                    "revisar": sum(1 for r in p.filas if r["parroquia"] == par and r["revisar"]),
                    "sugeridas": sum(1 for r in fs if r["metodo"].startswith("SUGERIDO")),
                    "sin_contrato": sum(1 for r in fs if not r["metodo"]),
                    "valor": float(sum(r["valor"] for r in fs)),
                    "estados": collections.Counter(r["estado"] or "(sin observación)" for r in fs)})
    return out


# ------------------------------------------------------------------ datos para la página (tablero)
ETAPAS = ["Priorizada", "Proyectos", "Proceso SERCOP", "Adjudicada", "En ejecución", "Acta provisional",
          "Acta definitiva"]
_ETAPA = {"": 0, "SIN ESTADO": 0, "PENDIENTE (EN ESTUDIOS / ENVIADO)": 1, "EN PROCESO SERCOP": 2,
          "ADJUDICADO": 3, "CON CONTRATO (sin estado escrito)": 3, "EN EJECUCIÓN": 4, "EJECUTADO": 5,
          "ACTA PROVISIONAL": 5, "EN LIQUIDACIÓN": 5, "ACTA DEFINITIVA": 6}
_GRUPO_ESPECIAL = {"CONVENIO": "convenio", "GASTO CORRIENTE": "gasto", "CAMBIO DE PRIORIZACIÓN": "alerta",
                   "SUSPENDIDO": "alerta", "NO SE EJECUTÓ": "alerta"}


def etapa(estado: str) -> tuple[int | None, str]:
    """(paso 0..6 o None, grupo): grupo = ejecutado / en_marcha / pendiente / alerta / convenio / gasto."""
    if estado in _GRUPO_ESPECIAL:
        return None, _GRUPO_ESPECIAL[estado]
    paso = _ETAPA.get(estado, 0)
    return paso, "ejecutado" if paso >= 5 else "en_marcha" if paso >= 2 else "pendiente"


def datos_web(p: Proyecto) -> dict:
    """Todo lo que la página necesita, ya agrupado por obra (una obra = una fila de la matriz)."""
    por_id: dict[str, dict] = {}
    for o in p.obras:
        por_id[o.id] = {"id": o.id, "parroquia": o.parroquia, "hoja": o.hoja, "fila": o.fila, "seccion": o.seccion,
                        "barrio": o.barrio, "obra": o.obra, "sector": o.sector, "anios": [], "total": 0.0,
                        "col_valor": {str(k): v for k, v in o.col_valor.items()}}
    for r in p.filas:
        o = por_id.get(r["id"])
        if o is None:
            continue
        paso, grupo = etapa(r["estado"])
        o["anios"].append({"anio": r["anio"], "valor": r["valor"], "estado": r["estado"] or "Sin observación",
                           "paso": paso, "grupo": grupo, "observacion": r["observacion"], "contrato": r["contrato"],
                           "proceso": r["proceso"], "convenio": r["convenio"], "metodo": r["metodo"],
                           "detalle_hoja": r["detalle_hoja"], "detalle_obra": r["detalle_obra"],
                           "priorizado_contrato": r["priorizado_contrato"], "sercop_desc": r["sercop_desc"],
                           "sercop_monto": r["sercop_monto"], "sercop_fecha": r["sercop_fecha"],
                           "sercop_tipo": r["sercop_tipo"], "revisar": r["revisar"], "color": color_fila(r) or ""})
        o["total"] += r["valor"] or 0
    obras = [o for o in por_id.values() if o["anios"]]
    for o in obras:
        o["anios"].sort(key=lambda a: a["anio"])
        con_valor = [a for a in o["anios"] if a["valor"]] or o["anios"]
        ultimo = con_valor[-1]
        o["estado"], o["paso"], o["grupo"] = ultimo["estado"], ultimo["paso"], ultimo["grupo"]
        o["revisar"] = sum(1 for a in o["anios"] if a["revisar"])
        o["con_sercop"] = any(a["sercop_desc"] for a in o["anios"])
    try:
        resumen = L.leer_resumen(p.ruta_parroquias)
    except Exception:  # noqa: BLE001
        resumen = {}
    try:
        avance = L.leer_avance_anios(p.ruta_parroquias)
    except Exception:  # noqa: BLE001
        avance = {}
    otras = OH.todas(p, lambda e: etapa(e)[1])
    parroquias = []
    for par in p.parroquias():
        mias = [o for o in obras if o["parroquia"] == par]
        grupos = collections.Counter()
        for o in mias:
            for a in o["anios"]:
                grupos[a["grupo"]] += a["valor"] or 0
        parroquias.append({"nombre": par, "hoja": p.hoja_de(par), "obras": len(mias),
                           "total": round(sum(grupos.values()), 2), "grupos": dict(grupos),
                           "revisar": sum(o["revisar"] for o in mias),
                           "con_sercop": sum(1 for o in mias if o["con_sercop"]),
                           "resumen": resumen.get(L.norm(par)),
                           "avance_anios": {str(k): v for k, v in avance.get(p.hoja_de(par), {}).items()}})
    return {"archivo": p.ruta_parroquias.name, "parroquias": parroquias, "obras": obras, "etapas": ETAPAS,
            "anios": p.anios(), "no_en_matriz": p.no_en_matriz, "hallazgos": p.hallazgos, "fi": p.fi,
            "avisos": p.avisos, "n_sercop": p.n_sercop, "n_municipio": p.n_municipio,
            "con_sercop": bool(p.ruta_sercop and p.ruta_sercop.exists()),
            "con_contratos": bool(p.ruta_contratos), "fuentes": FU.lista(p), "otras_hojas": otras,
            "fi_clasificado": p.fi_clasificado, "areas": K.areas(p.fi_clasificado),
            "convenios_web": [{k: c.get(k) for k in ("fecha", "codigo", "parroquia", "relacion", "titulo", "ids",
                                                     "es_pp", "obras", "tipo", "monto", "plazo_dias", "desde", "hasta",
                                                     "para_que", "cuadra", "valor_matriz", "suscrito_con", "link")}
                              for c in p.convenios_web],
            "quipux": [{k: q.get(k) for k in ("fecha", "numero", "tipo", "parroquia", "asunto", "de", "para", "estado",
                                               "ids", "obras", "link", "bandejas", "recorrido", "lo_tienen", "referencia")} for q in p.quipux]}
