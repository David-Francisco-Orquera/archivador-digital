"""Años CERRADOS en PDF (David 18/12): «AUXILIAR PRESUPUESTARIO DE GASTOS POR COMPROMISO» (2023, 2024).

SmartGob se usa solo para lo «vivo» (2025, 2026); los años anteriores ya se cerraron y no cambian, y vienen en este
PDF del sistema anterior. Se leen como un reporte más (mismos Compromiso/Reporte que pagos_smartgob), así el Excel 3
busca cada obra también en esos años.

Forma del PDF (texto, una línea por movimiento):
  Denominación: <partida>|PRESUPUESTO PARTICIPATIVO PARROQUIA X  Asignación inicial: ...
  COMPROMISO-000035
  16/01/2023 <concepto...> TR-000136  Reformas Codificado CompPeríodo CompAcum DevPeríodo DevAcum PagoPeríodo
             PagoAcum SaldoPorDevengar
  (el concepto sigue en las líneas de abajo)
Referencias: TR = compromiso o ajuste, COMP_FACT / OTR_CXP = devengado (planilla o factura), C EGRESO / C_REC =
pago. Los acumulados son de TODA la partida: por compromiso se suman los valores del período.
El pago del PDF es NETO: las retenciones se pagan aparte al SRI (filas sin compromiso). Por eso, si lo pagado
cubre al menos el 85 % de lo devengado, se toma lo devengado como pagado y la diferencia se anota como retenciones.
"""
from __future__ import annotations

import re
from pathlib import Path

from . import pagos_smartgob as PS

_NUM = r"-?[\d,]+\.\d\d"
_FILA = re.compile(r"^(\d\d)/(\d\d)/(\d{4})\s+(.*?)\s+((?:%s\s+){8}%s)\s*$" % (_NUM, _NUM))
_PERIODO = re.compile(r"Per[ií]odo:\s*(\d\d)/(\d\d)/(\d{4})\s+al\s+(\d\d)/(\d\d)/(\d{4})")
_DENOM = re.compile(r"^Denominaci[oó]n:\s*([\w.]+)\s*\|\s*(.*?)\s+Asignaci[oó]n inicial", re.I)
_CMP = re.compile(r"^COMPROMISO-(\d+)\s*$")
_REF = re.compile(r"\s((?:C EGRESO|C_REC|COMP_FACT|OTR_CXP|TR|RF|C_?[A-Z]+|[A-Z_]+)[-/][\w/\-]+)$")
_RUIDO = re.compile(r"^(GOBIERNO AUTONOMO|GARCIA MORENO|IBARRA - Ecuador|Fecha Concepto|Per[ií]odo Acumulado|"
                    r"AUXILIAR PRESUPUESTARIO|Partida:|\d\d/\d\d/\d{4} \d\d:\d\d P[aá]gina:)")
RETENCION_MAX = 0.15


def es_pdf(ruta) -> bool:
    try:
        with open(ruta, "rb") as f:
            return f.read(5) == b"%PDF-"
    except OSError:
        return False


def _cache(ruta) -> Path | None:
    """El texto del PDF se guarda una vez (leerlo tarda ~1 minuto y un año cerrado no cambia)."""
    try:
        from piezas import rutas
        st = Path(ruta).stat()
        return rutas.carpeta_trabajo() / "SmartGob" / "pdf leidos" / f"{Path(ruta).stem}_{st.st_size}_{int(st.st_mtime)}.txt"
    except Exception:  # noqa: BLE001
        return None


def lineas(ruta) -> list[str]:
    c = _cache(ruta)
    if c is not None and c.exists():
        try:
            return c.read_text(encoding="utf-8").splitlines()
        except OSError:
            pass
    import pdfplumber
    out = []
    with pdfplumber.open(str(ruta)) as pdf:
        for p in pdf.pages:
            out += (p.extract_text() or "").splitlines()
    if c is not None:
        try:
            c.parent.mkdir(parents=True, exist_ok=True)
            c.write_text("\n".join(out), encoding="utf-8")
        except OSError:
            pass
    return out


def _n(t: str) -> float:
    return float(t.replace(",", ""))


def leer(ruta, texto: list[str] | None = None) -> PS.Reporte:
    rep = PS.Reporte(Path(ruta))
    texto = texto if texto is not None else lineas(ruta)
    partida = parroquia = ""
    actual: PS.Compromiso | None = None
    ultimo: dict | None = None            # último movimiento (para pegarle las líneas que siguen del concepto)
    acum: dict[str, list[float]] = {}     # partida -> acumulados de la última fila (para comprobar)
    suma: dict[str, list[float]] = {}     # partida -> suma de lo leído por compromiso

    def cerrar():
        if actual is None:
            return
        actual.descripcion = actual.descripcion.strip()
        actual.obra = actual.descripcion
        neto = actual.pagado
        falta = round(actual.devengado - neto, 2)
        if neto > PS.TOL and PS.TOL < falta <= RETENCION_MAX * actual.devengado:
            actual.pagado = actual.devengado
            actual.movimientos.append({"fecha": actual.ultimo_pago, "doc": "RETENCIONES", "beneficiario": "SRI",
                                       "descripcion": "Retenciones pagadas aparte al SRI (el PDF trae el pago neto)",
                                       "compromiso": 0.0, "devengado": 0.0, "pagado": falta})

    for crudo in texto:
        linea = crudo.strip()
        if not linea:
            continue
        m = _PERIODO.search(linea)
        if m and not rep.desde:
            rep.desde = f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
            rep.hasta = f"{m.group(6)}-{m.group(5)}-{m.group(4)}"
            rep.anio = int(m.group(3))
            continue
        if _RUIDO.match(linea):
            continue
        m = _DENOM.match(linea)
        if m:
            cerrar()
            actual, ultimo = None, None
            partida = f"{m.group(1)} - {m.group(2).strip()}"
            parroquia = PS.parroquia_de_partida(partida)
            rep.parroquia_de[PS._codigo(partida)] = parroquia
            continue
        m = _CMP.match(linea)
        if m and partida:
            cerrar()
            actual = PS.Compromiso(rep.anio, parroquia, partida, "", compromiso=f"{m.group(1)}-{rep.anio}")
            rep.compromisos.append(actual)
            ultimo = None
            continue
        m = _FILA.match(linea)
        if m and partida:
            fecha = f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
            v = [_n(x) for x in m.group(5).split()]
            resto = m.group(4)
            r = _REF.search(" " + resto)
            ref = r.group(1) if r else ""
            concepto = resto[: len(resto) - len(ref)].strip() if ref else resto
            acum[partida] = [v[3], v[5], v[7]]
            s = suma.setdefault(partida, [0.0, 0.0, 0.0])
            s[2] += v[6]                                  # el pago de las filas sin compromiso también suma
            if actual is None:
                ultimo = None
                continue
            s[0] += v[2]
            s[1] += v[4]
            cmp_, dev, pag = v[2], v[4], v[6]
            if not actual.fecha:
                actual.fecha = fecha
                actual.descripcion = concepto
            if abs(cmp_) > 0.001:
                actual.comprometido += cmp_
            if abs(dev) > 0.001:
                actual.devengado += dev
                actual.planillas += 1 if dev > 0 else -1
                actual.ultimo_devengado = max(actual.ultimo_devengado, fecha)
            if abs(pag) > 0.001:
                actual.pagado += pag
                actual.pagos += 1 if pag > 0 else -1
                actual.ultimo_pago = max(actual.ultimo_pago, fecha)
            ultimo = {"fecha": fecha, "doc": ref, "beneficiario": "", "descripcion": concepto,
                      "compromiso": cmp_, "devengado": dev, "pagado": pag}
            actual.movimientos.append(ultimo)
            continue
        if ultimo is not None:                             # el concepto sigue en esta línea
            ultimo["descripcion"] += " " + linea
            if actual is not None and len(actual.movimientos) == 1:
                actual.descripcion += " " + linea
    cerrar()
    for c in rep.compromisos:
        c.comprometido, c.devengado, c.pagado = (round(c.comprometido, 2), round(c.devengado, 2),
                                                 round(c.pagado, 2))
    for p, a in acum.items():                              # lo leído debe dar los acumulados de la partida
        s = suma.get(p, [0.0, 0.0, 0.0])
        for k, nombre in enumerate(("comprometido", "devengado", "pagado")):
            if abs(round(s[k], 2) - a[k]) > 1:
                rep.avisos.append(f"{rep.anio} {PS.parroquia_de_partida(p)}: {nombre} leído $ {s[k]:,.2f}, "
                                  f"el PDF dice $ {a[k]:,.2f}")
    if not rep.compromisos:
        rep.avisos.append(f"«{Path(ruta).name}»: no encontré compromisos (¿es el «Auxiliar presupuestario de gastos "
                          "por compromiso»?).")
    return rep

