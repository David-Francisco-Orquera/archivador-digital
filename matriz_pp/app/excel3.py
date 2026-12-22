"""Excel 3 (David 18/12): copia FIEL de la matriz de parroquias (Excel 1), obra por obra.

Cada obra de la matriz se busca en TODO lo bajado de SmartGob (no a groso modo): por su contrato/convenio/proceso
escrito en la matriz y, si no tiene, por barrio + nombre de la obra en la certificación. Puede estar terminada en el
SERCOP y aún faltar planillas por pagar, por eso manda SmartGob.

La fila se QUITA únicamente si en SmartGob está TODO pagado. Ante cualquier duda (no se encontró, falta pagar,
solo certificado, tiene valor en un año más nuevo que lo pagado) la fila se queda. Las pestañas son la misma
matriz con su formato y fórmulas (los totales se corrigen solos); al final van dos hojas para revisar:
«QUITADAS (pagadas)» y «ESTADO DE PAGO». El Excel 1 original nunca se toca.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

from . import cruce as C
from . import formato_tablero as F
from . import lectura as L
from . import pagos_smartgob as PS

PAGADA, FALTA, NO_ESTA = "Pagada: se quitó", "Falta pagar: se queda", "No se encontró en SmartGob: se queda"
NO_REVISADA = "No se revisó en SmartGob: se queda"
POR_CONFIRMAR = "Unión dudosa (confírmela): se queda"


@dataclass
class EstadoObra:
    obra: object
    estado: str = NO_ESTA
    como: str = ""                       # «contrato escrito en la matriz» / «barrio y nombre de la obra»
    detalle: str = ""
    comprometido: float = 0.0
    pagado: float = 0.0
    ultimo_pago: str = ""
    compromisos: list = field(default_factory=list)
    union: str = ""                      # uniones.CODIGO / CONFIRMADA / POR_CONFIRMAR
    asignado: float = 0.0                # lo que dice su matriz (todos los años)
    certificado: float = 0.0
    saldo: float = 0.0
    fuente: str = ""                     # de qué dato exacto de SmartGob sale cada número
    comparte: int = 0                    # cuántas obras de su matriz (en esta parroquia) tiene ese contrato


def _codigos_de(p, o) -> set[str]:
    from . import uniones as U
    out = set()
    for f in getattr(p, "filas", None) or []:
        if f.get("id") != o.id:
            continue
        for k in ("contrato", "convenio", "proceso"):
            out |= {U.normalizar(x) for x in str(f.get(k) or "").split(",") if x.strip()}
    texto = " ".join([o.notas or ""] + [str(v or "") for v in (o.observaciones or {}).values()])
    out |= U.codigos_en(texto)
    return {x for x in out if x}


def _misma_parroquia(a: str, b: str) -> bool:
    from . import uniones as U
    return U.misma_parroquia(a, b)


def _por_codigo(c, codigos: set[str]) -> bool:
    """El MISMO código (antes bastaba con que el código de la matriz estuviera dentro del texto: el convenio
    023-PSM-2025 se confundía con el contrato de servicios SP-023-PSM-2025)."""
    from . import uniones as U
    return bool(U.de_compromiso(c) & codigos)


def _por_codigo_parecido(c, codigos: set[str]) -> str:
    from . import uniones as U
    raros = U.sueltos(" ".join((c.descripcion, c.desc_cert))) | ({c.contrato} if c.contrato else set())
    return next((k for x in sorted(raros) for k in sorted(codigos) if U.parecido(x, k)), "")


def _por_nombre(c, o) -> bool:
    if not _misma_parroquia(c.parroquia, o.parroquia):
        return False
    if not C.fichas(o.barrio) or not C.fichas(o.obra):
        return False
    texto = " ".join((c.obra, c.desc_cert))
    return C.parecido(o.barrio, texto) >= 0.6 and C.parecido(o.obra, texto) >= 0.6


def _grupos(lista) -> dict:
    g: dict = {}
    for c in lista:
        clave = c.contrato or (f"CMP {c.compromiso}" if c.compromiso else f"CERT {c.certificacion} {c.anio}")
        g.setdefault(clave, []).append(c)
    return g


def _liquidado(del_anio, confirmadas: dict | None = None) -> bool:
    """Todo lo planillado está pagado y hay planilla o ajuste de LIQUIDACIÓN: el saldo que queda del compromiso no se
    paga (se libera), así que el contrato está cerrado. En los PDF (pago neto) la retención supuesta cuenta como
    pagada solo si usted la confirmó."""
    from . import uniones as U
    conf = confirmadas or {}

    def sin_pagar(c):
        ret = c.retencion_supuesta if U.respuesta(conf, U.clave_retencion(c)) == "si" else 0.0
        return c.sin_pagar - ret
    if any(sin_pagar(c) > PS.TOL for c in del_anio):
        return False
    textos = [m.get("descripcion", "") for c in del_anio for m in c.movimientos] + [c.descripcion for c in del_anio]
    return any("LIQUIDACI" in L.norm(t) for t in textos)


def _fuente(c) -> str:
    partida = str(c.partida).split(" - ")[0]
    trozos = [f"{c.anio}", f"partida {partida}"]
    if c.certificacion:
        trozos.append(f"certificación {c.certificacion}")
    if c.compromiso:
        trozos.append(f"compromiso {c.compromiso}")
    return "SmartGob " + ", ".join(trozos)


def evaluar(o, compromisos: list, p=None, revisadas: dict | None = None, confirmadas: dict | None = None,
            incompletas: set | None = None) -> EstadoObra:
    """Estado de pago de UNA obra. Solo cuenta lo de SU parroquia (antes se sumaba el contrato de todas las parroquias
    y se quitaban obras de parroquias que ni se habían bajado). Solo se quita si la unión es segura (mismo código, o
    confirmada por usted) y todo está pagado."""
    from . import uniones as U
    confirmadas = U.leer() if confirmadas is None else confirmadas
    e = EstadoObra(o)
    e.asignado = round(sum(L.num(v) or 0 for v in (o.valores or {}).values()), 2)
    propios = [c for c in compromisos if _misma_parroquia(c.parroquia, o.parroquia)]
    codigos = _codigos_de(p, o) if p is not None else set()
    hallados = [c for c in propios if codigos and _por_codigo(c, codigos)]
    if hallados:
        e.como, e.union = "contrato escrito en la matriz", U.CODIGO
    else:
        casi = {id(c): k for c in propios if codigos for k in [_por_codigo_parecido(c, codigos)] if k}
        por_nombre = [c for c in propios if id(c) in casi or _por_nombre(c, o)]
        resp = {id(c): U.respuesta(confirmadas, U.clave(c, o.parroquia, o.obra)) for c in por_nombre}
        hallados = [c for c in por_nombre if resp[id(c)] != "no"]
        if hallados:
            e.como = "código parecido (revise)" if any(id(c) in casi for c in hallados) else "barrio y nombre de la obra"
            e.union = U.CONFIRMADA if all(resp[id(c)] == "si" for c in hallados) else U.POR_CONFIRMAR
    if not hallados:
        rev = (revisadas or {}).get(U.parroquia(o.parroquia), {}) if revisadas is not None else None
        if revisadas is not None and not rev:
            e.estado = NO_REVISADA
            e.detalle = "No se revisó: la partida de esta parroquia no está en lo bajado de SmartGob"
        else:
            e.detalle = "No aparece en lo bajado de SmartGob" + (
                f" ({', '.join(str(a) for a in sorted(rev))})" if rev else "") + (
                f"; buscado: {', '.join(sorted(codigos))}" if codigos else "")
        return e
    e.compromisos = hallados
    pendientes, liquidados, ultimo_anio, fuentes = [], [], 0, []
    for clave, lista in sorted(_grupos(hallados).items()):
        anio = max(c.anio for c in lista)
        ultimo_anio = max(ultimo_anio, anio)
        del_anio = [c for c in lista if c.anio == anio]
        antes = [c for c in lista if c.anio < anio]
        comp = sum(c.comprometido for c in del_anio if c.compromiso)
        pag = sum(c.pagado for c in del_anio)
        ret = sum(c.retencion_supuesta for c in del_anio)
        pagado_antes = sum(c.pagado for c in antes)
        e.comprometido += comp + pagado_antes      # lo pagado en años anteriores + lo comprometido en el último año
        e.pagado += pag + pagado_antes
        e.certificado += sum(c.certificado for c in del_anio) + pagado_antes
        e.ultimo_pago = max([e.ultimo_pago] + [c.ultimo_pago for c in lista if c.ultimo_pago])
        fuentes += [_fuente(c) for c in sorted(lista, key=lambda c: (c.anio, c.compromiso))]
        if incompletas and any((c.anio, str(c.partida).split(" - ")[0]) in incompletas for c in del_anio):
            pendientes.append(f"{clave}: el reporte de SmartGob de {anio} llegó incompleto (vuelva a actualizar)")
        sin_comp = [c for c in del_anio if not c.compromiso]
        if sin_comp:
            pendientes.append(f"{clave}: solo certificado en {anio} (sin compromiso)")
        elif comp <= PS.TOL:
            pendientes.append(f"{clave}: compromiso en cero en {anio}")
        elif pag < comp - PS.TOL:
            if ret and pag + ret >= comp - PS.TOL:
                ok = all(U.respuesta(confirmadas, U.clave_retencion(c)) == "si" for c in del_anio if c.retencion_supuesta)
                if not ok:
                    pendientes.append(f"{clave}: pagado neto $ {pag:,.2f} de $ {comp:,.2f} en {anio}; faltan "
                                      f"$ {comp - pag:,.2f} que pueden ser retenciones al SRI (confírmelo)")
            elif _liquidado(del_anio, confirmadas):
                liquidados.append(f"{clave} liquidado en {anio} (saldo de $ {comp - pag:,.2f} sin planillar)")
            else:
                e.saldo += comp - pag
                pendientes.append(f"{clave}: pagado $ {pag:,.2f} de $ {comp:,.2f} en {anio}, faltan $ {comp - pag:,.2f}")
    if p is not None:
        cods = {c.contrato for c in hallados if c.contrato}
        e.comparte = len({x.id for x in p.obras if _misma_parroquia(x.parroquia, o.parroquia)
                          and cods & _codigos_de(p, x)}) if cods else 0
    anios_matriz = [a for a, v in (o.valores or {}).items() if (L.num(v) or 0) > 0]
    if not pendientes and anios_matriz and max(anios_matriz) > ultimo_anio:
        pendientes.append(f"la matriz tiene valor en {max(anios_matriz)} y en SmartGob lo pagado llega hasta {ultimo_anio}")
    e.comprometido, e.pagado, e.certificado = round(e.comprometido, 2), round(e.pagado, 2), round(e.certificado, 2)
    e.saldo = round(max(0.0, e.saldo), 2)
    e.fuente = "; ".join(dict.fromkeys(fuentes))
    if e.comparte > 1:
        e.fuente += (f". Los montos son del contrato en esta parroquia, que tiene {e.comparte} obras de su matriz "
                     "(SmartGob no los separa por obra)")
    if pendientes:
        e.estado, e.detalle = FALTA, "; ".join(pendientes)
    elif e.union == U.POR_CONFIRMAR:
        e.estado = POR_CONFIRMAR
        e.detalle = (f"Parece todo pagado ($ {e.pagado:,.2f} de $ {e.comprometido:,.2f}), pero la unión es solo por "
                     f"{e.como}: confírmela en el tablero (Pagos › Uniones por confirmar)")
    else:
        e.estado = PAGADA
        e.detalle = (f"Todo pagado: $ {e.pagado:,.2f} de $ {e.comprometido:,.2f} comprometido "
                     f"({', '.join(sorted(_grupos(hallados)))})" + (f"; {'; '.join(liquidados)}" if liquidados else ""))
    return e


def evaluar_todas(p, archivos, avisos: list | None = None, reps: list | None = None) -> list[EstadoObra]:
    from . import uniones as U
    reps = reps if reps is not None else PS.leer_varios(archivos)
    if avisos is not None:
        avisos += [a for r in reps for a in r.avisos]
    compromisos = [c for r in reps for c in r.compromisos]
    if not compromisos:
        raise RuntimeError("En los Excel de SmartGob no encontré certificaciones ni compromisos. Deben ser el «Reporte "
                           "de auxiliares de egresos por certificaciones y por compromisos», en Excel.")
    rev = PS.revisadas(reps)
    inc = {(r.anio, k) for r in reps for k in r.incompletas}
    conf = U.leer()
    return [evaluar(o, compromisos, p, rev, conf, inc) for o in p.obras]


def armar(p, archivos, destino) -> Path:
    if p is None or not getattr(p, "obras", None):
        raise RuntimeError("Primero elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».")
    if not archivos:
        raise RuntimeError("Primero traiga de SmartGob el reporte o elija los Excel que ya bajó.")
    from piezas import excel_filas
    avisos: list[str] = []
    reps = PS.leer_varios(archivos)
    estados = evaluar_todas(p, archivos, avisos, reps)
    copia, sin_cambiar = _con_totales_en_formula(p)
    avisos += sin_cambiar
    wb = openpyxl.load_workbook(copia)                        # con fórmulas y formato: copia fiel
    import shutil
    shutil.rmtree(copia.parent, ignore_errors=True)
    por_hoja: dict[str, list[int]] = {}
    for e in estados:
        if e.estado == PAGADA and e.obra.hoja in wb.sheetnames:
            por_hoja.setdefault(e.obra.hoja, []).append(e.obra.fila)
    for hoja, filas in por_hoja.items():
        excel_filas.borrar_filas(wb, wb[hoja], filas)
    _hoja_quitadas(wb, [e for e in estados if e.estado == PAGADA])
    _cuadros_resumen(wb, p, reps)
    _hoja_estado(wb, estados)
    if avisos:
        ws = wb.create_sheet("REVISAR")
        F._titulo(ws, "Para revisar", "Reportes que no cuadran con sus propios totales o que no coinciden entre sí.", 1)
        for i, a in enumerate(avisos, 4):
            F._celda(ws, i, 1, a, fondo=F.REVISAR[1], letra=F.REVISAR[2])
        ws.column_dimensions["A"].width = 130
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"EXCEL 3 - OBRAS POR PAGAR {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"   # que no se confunda (David)
    wb.save(ruta)
    try:
        from piezas import office
        office.recalcular_excel(ruta)                     # deja escritos los totales nuevos (si hay Excel)
    except Exception:  # noqa: BLE001  (sin Excel: se recalcula al abrirlo)
        pass
    return ruta


COLS = [("Parroquia", 16), ("Fila en la matriz", 9), ("No.", 6), ("Barrio / comunidad", 24), ("Obra", 46),
        ("Estado", 30), ("Qué tan segura es la unión", 24), ("Cómo se encontró", 22), ("Asignado (su matriz)", 14),
        ("Certificado", 14), ("Comprometido", 14), ("Pagado", 14), ("Saldo por pagar", 14), ("Último pago", 12),
        ("Detalle (SmartGob)", 70), ("De dónde sale cada número", 70)]
_DINERO = {9, 10, 11, 12, 13}


def _tabla(ws, fila: int, estados: list[EstadoObra]) -> None:
    from . import uniones as U
    for j, (t, ancho) in enumerate(COLS, 1):
        F._celda(ws, fila, j, t, fondo=F.FONDO_CAB, letra="FFFFFF", negrita=True)
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = ancho
    ws.freeze_panes = ws.cell(fila + 1, 1)
    for i, e in enumerate(estados, fila + 1):
        o = e.obra
        fondo = {PAGADA: F.GRUPOS["ejecutado"][2], FALTA: F.REVISAR[1], POR_CONFIRMAR: F.REVISAR[1]}.get(e.estado)
        vals = [o.parroquia, o.fila, o.numero, o.barrio, o.obra, e.estado, U.TEXTO.get(e.union, ""), e.como,
                e.asignado or None, e.certificado or None, e.comprometido or None, e.pagado or None,
                e.saldo or None, e.ultimo_pago, e.detalle, e.fuente]
        for j, v in enumerate(vals, 1):
            F._celda(ws, i, j, v, fondo=fondo, formato=F.DINERO if j in _DINERO else None)
    ws.auto_filter.ref = f"A{fila}:{openpyxl.utils.get_column_letter(len(COLS))}{max(fila, fila + len(estados))}"


def _con_totales_en_formula(p) -> tuple[Path, list[str]]:
    """Copia de la matriz donde TODOS los totales son fórmulas (David 18/12: «en algunas pestañas el total está
    sumado y en otras solo escrito»). Así, al quitar las filas pagadas, los totales bajan solos. Se aplican los
    arreglos seguros de «Reparar» y los totales escritos a mano pasan a fórmula; cada celda cambiada lleva su nota
    y la hoja CAMBIOS MATRIZ PP dice qué decía antes. Lo demás que haya que decidir se deja como está."""
    import tempfile
    from . import reparar as R
    arreglos = R.diagnosticar(p.ruta_parroquias, p.obras, "X")
    # David 22/12: copia FIEL con los totales en fórmula. Solo se pasan a fórmula los totales escritos a mano; lo
    # demás que encuentre «Reparar» (totales que dejan filas afuera, nombres de hoja...) NO se cambia: se avisa.
    totales = [a for a in arreglos if "ESCRITO a mano" in a.motivo]
    otros = [a for a in arreglos if a not in totales]
    decisiones = {a.id: "sugerencia" for a in totales if a.tipo == "decidir"}
    destino = Path(tempfile.mkdtemp(prefix="excel3_")) / Path(p.ruta_parroquias).name
    R.reparar(p.ruta_parroquias, destino, totales, decisiones)
    return destino, [f"No se cambió (queda como en su matriz): {a.hoja} {a.celda}: {a.motivo}" for a in otros]


def _cuadros_resumen(wb, p, reps) -> None:
    """Los cuadros resumen de pagos y arrastres por parroquia y año (los mismos del Excel de pagos), para que el
    Excel 3 no los pierda (David 18/12)."""
    dentro, _fuera = PS.cruzar([c for r in reps for c in r.compromisos], PS.matrices_de(p))
    if not dentro:
        return
    por_parroquia = {par: [c for c, _o in lista] for par, lista in dentro.items()}
    PS._hoja_arrastres(wb, por_parroquia, reps, {r.anio: r.hasta for r in reps})
    wb["ARRASTRES"].title = "CUADROS RESUMEN"


def _hoja_quitadas(wb, quitadas: list[EstadoObra]) -> None:
    ws = wb.create_sheet("QUITADAS (pagadas)")
    f = F._titulo(ws, f"Obras quitadas: {len(quitadas)} (todo pagado en SmartGob)",
                  "Estas filas ya no están en las pestañas de parroquia. «Fila en la matriz» = fila en su Excel 1. "
                  + F.generado(), len(COLS))
    _tabla(ws, f, quitadas)


def _hoja_estado(wb, estados: list[EstadoObra]) -> None:
    ws = wb.create_sheet("ESTADO DE PAGO")
    n = {k: sum(1 for e in estados if e.estado == k) for k in (PAGADA, FALTA, NO_ESTA, NO_REVISADA, POR_CONFIRMAR)}
    f = F._titulo(ws, "Estado de pago de cada obra (SmartGob)",
                  f"{n[PAGADA]} pagadas (quitadas) · {n[FALTA]} faltan pagar · {n[POR_CONFIRMAR]} con unión dudosa · "
                  f"{n[NO_ESTA]} no encontradas · {n[NO_REVISADA]} no revisadas (su parroquia no se bajó). Solo se quita "
                  "una fila si está TODO pagado y la unión es segura. " + F.generado(), len(COLS))
    _tabla(ws, f, estados)
