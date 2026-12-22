"""Excel de pagos desde el reporte de SmartGob «REPORTE AUXILIAR PRESUPUESTARIO DE EGRESOS POR CERTIFICACIÓN Y POR
COMPROMISO» (un Excel por año; cada uno puede traer varias partidas de Presupuesto Participativo).

Cómo viene el reporte (visto en el de 2026):
  Partida: F211.312.000.730605.004... - PRESUPUESTO PARTICIPATIVO PARROQUIA EL SAGRARIO
  CERTIFICACIÓN: 0000205-2026     -> la fila siguiente trae lo certificado y la obra («Información Planificación»)
  COMPROMISO: 0000253-2026        -> la fila siguiente trae contratista, RUC, «CONTRATO NO. DA-UEC-2025-112» y monto
  filas «001-010-... CP:... CMP:...»   -> DEVENGADO (factura o planilla presentada)
  filas «CE... / CD... CP:... CMP:...» -> PAGADO (comprobante; los CD del SRI son retenciones del mismo pago)
  Subtotal por CP / Total por PARTIDA  -> totales del sistema (se usan solo para comprobar la lectura)

Resultado (armar_excel): una pestaña por parroquia con cada compromiso (obra, convenio o servicio): cuánto se
comprometió en el año, cuánto se planilló, cuánto se pagó, cuántas planillas van y su estado real de pago;
DETALLE SMARTGOB con cada movimiento; y al final ARRASTRES: parroquias contra años 2020 a 2026 con lo que quedó
comprometido sin pagar al cierre de cada año (lo que pasa al siguiente). Los años sin reporte quedan en amarillo
para llenarlos a mano. No se inventa ningún valor.
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from . import formato_tablero as F
from . import lectura as L

ANIOS = list(range(2020, 2027))
TOL = 0.05
_RX_CODIGO = re.compile(r"\b(?:CONTRATO|CONVENIO)\s*(?:N[O°º]|NRO|NUMERO)?\s*\.?\s*:?\s*([A-Z0-9][A-Z0-9\-]{4,}[0-9])")
_SRI = re.compile(r"SERVICIO DE RENTAS INTERNAS")


def _num(v) -> float:
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v or "").strip().replace("$", "").replace(" ", "")
    if not t:
        return 0.0
    if "," in t and "." in t:                       # 1,234.56 o 1.234,56
        t = t.replace(",", "") if t.rfind(".") > t.rfind(",") else t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return 0.0


def _txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _fecha(v) -> str:
    t = _txt(v)
    m = re.match(r"(\d{4})[-/](\d\d)[-/](\d\d)", t) or re.match(r"(\d\d)[-/](\d\d)[-/](\d{4})", t)
    if not m:
        return ""
    a, b, c = m.groups()
    return f"{a}-{b}-{c}" if len(a) == 4 else f"{c}-{b}-{a}"


@dataclass
class Compromiso:
    anio: int
    parroquia: str
    partida: str
    certificacion: str
    fecha_cert: str = ""
    obra: str = ""                  # «Información Planificación»
    desc_cert: str = ""
    certificado: float = 0.0
    compromiso: str = ""            # vacío = certificación todavía sin compromiso
    fecha: str = ""
    beneficiario: str = ""
    ruc: str = ""
    descripcion: str = ""
    comprometido: float = 0.0
    devengado: float = 0.0
    planillas: int = 0
    ultimo_devengado: str = ""
    pagado: float = 0.0
    pagos: int = 0
    ultimo_pago: str = ""
    movimientos: list = field(default_factory=list)
    retencion_supuesta: float = 0.0     # PDF de años cerrados: lo que falta y PODRÍA ser retención al SRI (sin confirmar)
    union: str = ""                     # cómo se unió con su matriz: uniones.CODIGO / CONFIRMADA / POR_CONFIRMAR
    union_motivo: str = ""

    @property
    def contrato(self) -> str:
        for t in (self.descripcion, self.desc_cert, self.obra):
            c = L.contratos_en(t)
            if c:
                return c[0]
            m = _RX_CODIGO.search(str(t or "").upper())
            if m:
                cod = m.group(1)
                conv = L.convenios_en(cod)
                return conv[0] if conv and re.match(r"\d", cod) else cod
        return ""

    @property
    def tipo(self) -> str:
        c, t = self.contrato, L.norm(" ".join((self.descripcion, self.desc_cert, self.obra)))
        if c.startswith("DA-UEC"):
            return "Obra"
        if re.search(r"\bCONVENIO\b", t):
            return "Convenio"
        if re.search(r"PRESTACION DE SERVICIOS|SERVICIOS PROFESIONALES|^EP ", t) or "-PSM-" in c:
            return "Servicios"
        if c:
            return "Contrato"
        if re.search(r"CONSTRUC|MEJORAMIENTO|ADECUACION|REHABILITACION|MANTENIMIENTO", t):
            return "Obra"
        if not self.compromiso:
            return ""
        return "Otro gasto"

    @property
    def sin_pagar(self) -> float:       # planillado (devengado) que todavía no se paga: en trámite
        return max(0.0, round(self.devengado - self.pagado, 2))

    @property
    def por_pagar(self) -> float:       # comprometido que falta pagar (pasa al año siguiente si no se paga)
        return max(0.0, round(self.comprometido - self.pagado, 2)) if self.compromiso else 0.0

    @property
    def viene_de(self) -> str:
        m = re.search(r"-(20\d\d)\b", self.contrato)
        if m and int(m.group(1)) < self.anio:
            return m.group(1)
        m = re.search(r"\((20\d\d)\)", self.desc_cert + " " + self.descripcion)   # «CERTIFICACION NO.917 (2025)»
        return m.group(1) if m and int(m.group(1)) < self.anio else ""

    @property
    def estado(self) -> tuple[str, str]:
        """(texto, grupo de color del tablero)."""
        if not self.compromiso:
            return "Solo certificado (sin compromiso todavía)", "pendiente"
        if self.comprometido > TOL and self.pagado >= self.comprometido - TOL:
            return "Pagado completo", "ejecutado"
        if self.sin_pagar > TOL:
            return (f"En trámite de pago: {self.planillas} planilla(s) presentada(s), "
                    f"$ {self.sin_pagar:,.2f} sin pagar"), "revisar"
        if self.pagado > TOL:
            pct = 100 * self.pagado / self.comprometido if self.comprometido else 0
            return f"Pagando: {self.planillas} planilla(s) pagada(s), {min(pct, 99.9):.0f} % pagado", "en_marcha"
        if self.comprometido <= TOL:
            return "Compromiso en cero (liberado)", "pendiente"
        return "Comprometido, sin planillas todavía", "pendiente"


@dataclass
class Reporte:
    ruta: Path
    anio: int = 0
    desde: str = ""
    hasta: str = ""
    compromisos: list = field(default_factory=list)
    totales: dict = field(default_factory=dict)       # código de partida -> totales del sistema
    parroquia_de: dict = field(default_factory=dict)  # código de partida -> parroquia
    avisos: list = field(default_factory=list)
    total_general: dict = field(default_factory=dict)
    incompletas: set = field(default_factory=set)     # partidas que llegaron cortadas (sin su total)
    es_pdf: bool = False                              # auxiliar en PDF de un año cerrado (2023, 2024)

    @property
    def completo(self) -> bool:
        """El reporte llegó entero: cada partida con su «Total por PARTIDA», el «Total GENERAL» y todo cuadra."""
        return bool(self.parroquia_de) and not self.incompletas and (bool(self.total_general) or self.es_pdf)


def parroquia_de_partida(texto: str) -> str:
    t = texto.split(" - ", 1)[1] if " - " in texto else texto
    t = L.norm(t)
    t = re.sub(r"^.*PRESUPUESTO PARTICIPATIVO\s*", "", t)
    t = re.sub(r"^(?:DE LA |DE )?PARROQUIA\s+", "", t).strip()
    return t or L.norm(texto)


def _codigo(partida: str) -> str:
    return partida.split(" - ")[0].strip()


def filas_de_xlsx(ruta) -> list[list]:
    """Todas las filas de todas las hojas. Se fija en lo que el archivo ES por dentro, no en su nombre:
    - .xlsx de SmartGob: dice en su interior que la hoja mide solo «A1» y, leído rápido, salía vacío (David 17/12:
      «no encontré certificaciones ni compromisos» con los Excel recién bajados). Se lee la hoja entera.
    - .xls antiguo: se pasa a .xlsx con Excel (o LibreOffice).
    - página web con extensión .xls: se leen sus tablas."""
    ruta = Path(ruta)
    with open(ruta, "rb") as f:
        inicio = f.read(512)
    if inicio[:4] == b"\xd0\xcf\x11\xe0":
        from piezas import office
        nuevo = office.xls_a_xlsx(ruta)
        if not nuevo:
            raise RuntimeError(f"«{ruta.name}» es un Excel antiguo (.xls) y no hay Excel para abrirlo. "
                               "Ábralo en Excel y guárdelo como .xlsx.")
        try:
            return filas_de_xlsx(nuevo)
        finally:
            import shutil
            shutil.rmtree(nuevo.parent, ignore_errors=True)
    if inicio[:2] != b"PK":
        if re.search(rb"<(html|table|\?xml)", inicio.lower()):
            return _filas_de_html(ruta)
        raise RuntimeError(f"«{ruta.name}» no es un Excel.")
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        filas = []
        for ws in wb.worksheets:
            ws.reset_dimensions()                       # que no se crea el tamaño que dice el archivo
            filas += [list(r) for r in ws.iter_rows(values_only=True)]
        return filas
    finally:
        wb.close()


def _filas_de_html(ruta: Path) -> list[list]:
    from lxml import html
    crudo = ruta.read_bytes()
    try:
        texto = crudo.decode("utf-8")
    except UnicodeDecodeError:
        texto = crudo.decode("cp1252", errors="replace")
    doc = html.fromstring(re.sub(r"^\s*<\?xml[^>]*>", "", texto))
    filas = []
    for tr in doc.iter("tr"):
        fila = []
        for td in tr:
            if td.tag not in ("td", "th"):
                continue
            fila.append(" ".join(td.text_content().split()) or None)
            fila += [None] * (int(td.get("colspan", "1") or 1) - 1)
        filas.append(fila)
    return filas


_CABECERAS = {"FECHA": "fecha", "CODIGO DE DOCUMENTO": "doc", "INFORMACION PLANIFICACION": "plan",
              "BENEFICIARIO": "benef", "RUC CI BENEFICIARIO": "ruc", "DESCRIPCION": "desc", "PARTIDA": "partida",
              "CERTIFICADO": "certificado", "COMPROMISO": "compromiso", "DEVENGADO": "devengado", "PAGADO": "pagado"}


def leer_reporte(ruta, filas: list[list] | None = None) -> Reporte:
    """Lee un reporte. `filas` permite pasar las filas ya leídas (pruebas). Un PDF es el auxiliar de un año cerrado
    (2023, 2024): lo lee auxiliar_pdf."""
    if filas is None:
        from . import auxiliar_pdf
        if auxiliar_pdf.es_pdf(ruta):
            return auxiliar_pdf.leer(ruta)
    filas = filas if filas is not None else filas_de_xlsx(ruta)
    rep = Reporte(Path(ruta))
    col: dict[str, int] = {}
    partida = parroquia = ""
    cert: Compromiso | None = None
    por_cmp: dict[str, Compromiso] = {}
    del_cp: dict[str, list[Compromiso]] = {}
    esperando = ""

    def celda(fila, clave):
        i = col.get(clave)
        return fila[i] if i is not None and i < len(fila) else None

    for fila in filas:
        textos = [_txt(v) for v in fila]
        llenos = [(i, t) for i, t in enumerate(textos) if t]
        if not llenos:
            continue
        i0, primero = llenos[0]
        p0 = L.norm(primero)
        if p0 in ("DESDE", "HASTA") or (not rep.desde and any(L.norm(t) == "DESDE" for _i, t in llenos)):
            for k, (i, t) in enumerate(llenos):
                nt = L.norm(t)
                if nt in ("DESDE", "HASTA"):
                    v = next((_fecha(x) for _j, x in llenos[k + 1:] if _fecha(x)), "")
                    if nt == "DESDE":
                        rep.desde = v
                    else:
                        rep.hasta = v
            if rep.desde:
                rep.anio = int(rep.desde[:4])
            continue
        if p0.startswith("PARTIDA") and ":" in primero and not col.get("_en_datos"):
            resto = primero.split(":", 1)[1].strip()
            partida = resto or next((t for _i, t in llenos[1:] if re.search(r"\d", t)), "")
            parroquia = parroquia_de_partida(partida)
            rep.parroquia_de[_codigo(partida)] = parroquia
            cert, esperando = None, ""
            continue
        if p0 == "FECHA" and "doc" not in col:
            for i, t in llenos:
                clave = _CABECERAS.get(L.norm(t))
                if clave and clave not in col:
                    col[clave] = i
            continue
        if p0.startswith("CERTIFICACION") and ":" in primero:
            esperando = "cert"
            continue
        if p0.startswith("COMPROMISO") and ":" in primero:
            esperando = "cmp"
            continue
        if p0.startswith("SUBTOTAL"):
            continue
        if p0.startswith("TOTAL"):
            if "PARTIDA" in p0 and partida:
                rep.totales[_codigo(partida)] = {k: _num(celda(fila, k)) for k in
                                                 ("certificado", "compromiso", "devengado", "pagado")}
            elif "GENERAL" in p0:
                rep.total_general = {k: _num(celda(fila, k)) for k in
                                     ("certificado", "compromiso", "devengado", "pagado")}
            continue
        fecha = _fecha(celda(fila, "fecha")) if col else ""
        if not fecha:
            continue
        doc = _txt(celda(fila, "doc"))
        cp = (re.search(r"\bCP:\s*([\w\-]+)", doc) or [None, ""])[1]
        cmp_ = (re.search(r"\bCMP:\s*([\w\-]+)", doc) or [None, ""])[1]
        numero = re.split(r"[\s|]", doc, maxsplit=1)[0] if doc else ""
        plan, desc = _txt(celda(fila, "plan")), _txt(celda(fila, "desc"))
        benef, ruc = _txt(celda(fila, "benef")), _txt(celda(fila, "ruc"))
        v_cert, v_cmp = _num(celda(fila, "certificado")), _num(celda(fila, "compromiso"))
        v_dev, v_pag = _num(celda(fila, "devengado")), _num(celda(fila, "pagado"))
        if esperando == "cert":
            esperando = ""
            cert = Compromiso(rep.anio, parroquia, partida, numero, fecha, plan, desc, v_cert)
            rep.compromisos.append(cert)
            continue
        if esperando == "cmp":
            esperando = ""
            base = cert or Compromiso(rep.anio, parroquia, partida, cp)
            if base.compromiso:                          # otra persona o contrato con la misma certificación
                c = Compromiso(rep.anio, parroquia, partida, base.certificacion, base.fecha_cert, base.obra,
                               base.desc_cert, 0.0)
                rep.compromisos.append(c)
            else:
                c = base
                if c not in rep.compromisos:
                    rep.compromisos.append(c)
            c.compromiso, c.fecha, c.beneficiario, c.ruc, c.descripcion = numero, fecha, benef, ruc, desc
            c.comprometido += v_cmp
            c.obra = c.obra or plan
            por_cmp[numero] = c
            del_cp.setdefault(c.certificacion, []).append(c)
            continue
        # movimiento: devengado, pago o ajuste de un compromiso
        dueno = por_cmp.get(cmp_) if cmp_ else None
        if dueno is None:
            lista = del_cp.get(cp) or []
            dueno = next((c for c in lista if ruc and c.ruc == ruc), None) or (lista[0] if lista else None)
        if dueno is None:
            dueno = next((c for c in rep.compromisos if c.certificacion == cp and not c.compromiso), None)
        if dueno is None and cert is not None and (not cp or cp == cert.certificacion):
            dueno = cert
        if dueno is None:
            if abs(v_dev) + abs(v_pag) + abs(v_cmp) > TOL:
                rep.avisos.append(f"{parroquia}: {fecha} {numero} sin certificación conocida "
                                  f"(devengado $ {v_dev:,.2f}, pagado $ {v_pag:,.2f})")
            continue
        if abs(v_cert) > TOL:
            dueno.certificado += v_cert
        if abs(v_cmp) > TOL:
            dueno.comprometido += v_cmp
        if abs(v_dev) > TOL:
            dueno.devengado += v_dev
            dueno.planillas += 1 if v_dev > 0 else -1
            dueno.ultimo_devengado = max(dueno.ultimo_devengado, fecha)
        if abs(v_pag) > TOL:
            dueno.pagado += v_pag
            if not _SRI.search(L.norm(desc)):           # la retención al SRI es parte del mismo pago
                dueno.pagos += 1 if v_pag > 0 else -1
            dueno.ultimo_pago = max(dueno.ultimo_pago, fecha)
        if abs(v_dev) + abs(v_pag) + abs(v_cmp) + abs(v_cert) > 0.001:
            dueno.movimientos.append({"fecha": fecha, "doc": numero, "beneficiario": benef, "descripcion": desc,
                                      "compromiso": v_cmp, "devengado": v_dev, "pagado": v_pag})
    if not rep.anio:
        m = re.search(r"(20\d\d)", Path(ruta).stem)
        rep.anio = int(m.group(1)) if m else 0
        for c in rep.compromisos:
            c.anio = rep.anio
    if not col:
        rep.avisos.append(f"«{Path(ruta).name}»: no encontré la fila de títulos (Fecha, Código de Documento…).")
    _comprobar(rep)
    return rep


CENTAVO = 0.011
_CAMPOS = (("certificado", "certificado"), ("compromiso", "comprometido"), ("devengado", "devengado"),
           ("pagado", "pagado"))


def _comprobar(rep: Reporte) -> None:
    """Compara lo leído, al centavo, con el «Total por PARTIDA» y el «Total GENERAL» del propio reporte. Una partida
    sin su total (o un reporte sin «Total GENERAL») llegó cortada: queda como INCOMPLETA y se vuelve a bajar."""
    for clave, par in rep.parroquia_de.items():
        tot = rep.totales.get(clave)
        if tot is None:
            rep.incompletas.add(clave)
            rep.avisos.append(f"{rep.anio} {par}: INCOMPLETO, el reporte llegó cortado (falta su «Total por "
                              "PARTIDA»). Se vuelve a bajar.")
            continue
        mios = [c for c in rep.compromisos if _codigo(c.partida) == clave]
        for k, attr in _CAMPOS:
            suma = round(sum(getattr(c, attr) for c in mios), 2)
            if abs(suma - tot[k]) > CENTAVO:
                rep.incompletas.add(clave)
                rep.avisos.append(f"{rep.anio} {par}: {k} leído $ {suma:,.2f}, el reporte dice $ {tot[k]:,.2f}")
    if rep.parroquia_de and not rep.total_general and not rep.es_pdf:
        rep.avisos.append(f"«{rep.ruta.name}»: INCOMPLETO, no llegó hasta el «Total GENERAL» (puede estar cortado).")
    elif rep.total_general:
        for k, attr in _CAMPOS:
            suma = round(sum(t[k] for t in rep.totales.values()), 2)
            if abs(suma - rep.total_general[k]) > CENTAVO:
                rep.avisos.append(f"{rep.anio}: la suma de las partidas da {k} $ {suma:,.2f} y el «Total GENERAL» "
                                  f"dice $ {rep.total_general[k]:,.2f}: falta alguna partida en el reporte.")
                rep.total_general = {}
                break


def _coinciden(viejo: Reporte, nuevo: Reporte, partida: str) -> None:
    """Dos reportes del mismo año y partida (p. ej. el auxiliar que le dieron y el que bajó el programa) deben decir
    lo mismo; si no, se avisa (vale el más nuevo)."""
    def tot(r):
        cs = [c for c in r.compromisos if _codigo(c.partida) == partida]
        return [round(sum(getattr(c, k) for c in cs), 2) for k in ("comprometido", "devengado", "pagado")]
    a, b = tot(viejo), tot(nuevo)
    if a == [0.0, 0.0, 0.0] or b == [0.0, 0.0, 0.0]:
        return
    dif = [n for n, x, y in zip(("comprometido", "devengado", "pagado"), a, b) if abs(x - y) > 1]
    if dif:
        nuevo.avisos.append(f"{nuevo.anio} {nuevo.parroquia_de.get(partida, partida)}: «{viejo.ruta.name}» y "
                            f"«{nuevo.ruta.name}» NO coinciden en " + ", ".join(
                                f"{n} ($ {x:,.2f} / $ {y:,.2f})" for n, x, y in
                                zip(("comprometido", "devengado", "pagado"), a, b) if n in dif)
                            + f". Se usó «{nuevo.ruta.name}» (el más nuevo).")


def leer_varios(archivos) -> list[Reporte]:
    """Lee varios reportes. Si dos traen el mismo año y la misma partida, vale el más nuevo."""
    reps = []
    for a in archivos:
        a = _donde_esta(a)
        if not Path(a).exists():
            continue                                   # se borró (vacío o reemplazado): no es un error
        try:
            reps.append(leer_reporte(a))
        except Exception as e:  # noqa: BLE001  (un Excel dañado no tumba a los demás)
            r = Reporte(Path(a))
            r.avisos.append(f"«{Path(a).name}» no se pudo leer ({e}); no se usó.")
            reps.append(r)
    # Años cerrados (2023, 2024): mandan los PDF auxiliares que entregó David; un Excel de SmartGob del mismo año no
    # se suma (las partidas del PDF tienen otro código y se contaría dos veces).
    anios_pdf = {r.anio for r in reps if r.es_pdf and r.anio}
    for r in reps:
        if not r.es_pdf and r.anio in anios_pdf and r.compromisos:
            r.avisos.append(f"«{r.ruta.name}»: para {r.anio} se usa el PDF auxiliar (año cerrado); este Excel de "
                            "SmartGob no se suma.")
            r.compromisos = []
            r.parroquia_de = {}
    reps.sort(key=lambda r: (r.anio, r.hasta, r.ruta.stat().st_mtime if r.ruta.exists() else 0))
    duenio: dict[tuple, Reporte] = {}
    for r in reps:
        for p in r.parroquia_de:
            antes = duenio.get((r.anio, p))
            if antes is not None:
                _coinciden(antes, r, p)
                if p in r.incompletas and p not in antes.incompletas:
                    continue                        # el nuevo llegó cortado: se queda el anterior, que está entero
            duenio[(r.anio, p)] = r
    for r in reps:
        r.compromisos = [c for c in r.compromisos if duenio.get((r.anio, _codigo(c.partida))) is r]
    return reps


def revisadas(reps: list[Reporte]) -> dict:
    """{parroquia normalizada: {año: True si la partida llegó entera}} de lo que se leyó (para decir «No se revisó»
    en vez de «No aparece» cuando la parroquia o el año no se bajó)."""
    from . import uniones as U
    out: dict[str, dict] = {}
    for r in reps:
        for codigo, par in r.parroquia_de.items():
            d = out.setdefault(U.parroquia(par), {})
            d[r.anio] = d.get(r.anio, False) or codigo not in r.incompletas
    return out


def obras_por_contrato(proyecto) -> dict[str, list[str]]:
    out: dict[str, list[str]] = {}
    for f in getattr(proyecto, "filas", None) or []:
        for c in str(f.get("contrato") or "").split(","):
            c = c.strip()
            if c and f.get("obra"):
                lista = out.setdefault(c, [])
                if f["obra"] not in lista:
                    lista.append(f["obra"])
    return out


def _nombre_parroquia(p: str, conocidas: list[str]) -> str:
    """Usa el nombre que tiene la parroquia en su matriz (EL SAGRARIO -> SAGRARIO)."""
    np_ = L.norm(p)
    for c in conocidas:
        nc = L.norm(c)
        if nc and (nc == np_ or np_.endswith(" " + nc) or nc.endswith(" " + np_)):
            return c
    return p


# ------------------------------------------------------------------ cruce con sus dos Excel
# David 17/12: los Excel están interconectados. El de pagos (3) solo trae lo que cuadra con la matriz de parroquias
# (1) y con contratos y convenios (2); lo que no cuadra va aparte, con el motivo, y no suma en ningún total.
_VACIAS = {"PARA", "CON", "DEL", "LAS", "LOS", "UNA", "POR", "QUE", "SECTOR", "BARRIO", "COMUNIDAD", "PARROQUIA",
           "CONSTRUCCION", "MEJORAMIENTO", "ADECUACION", "REHABILITACION", "MANTENIMIENTO", "IMPLEMENTACION"}


def _palabras(t: str) -> set[str]:
    return {w for w in L.norm(t).split() if len(w) >= 4 and not w.isdigit() and w not in _VACIAS}


def _codigos(texto) -> list[str]:
    return [x.strip() for x in str(texto or "").split(",") if x.strip()]


@dataclass
class Matrices:
    """Lo que dicen sus Excel 1 y 2, por parroquia (con el nombre de la matriz de parroquias)."""
    parroquias: list = field(default_factory=list)
    codigos: dict = field(default_factory=dict)       # parroquia -> {contrato o convenio}
    obras: dict = field(default_factory=dict)         # parroquia -> [obra]
    obras_de: dict = field(default_factory=dict)      # (parroquia, contrato) -> [obra]  (solo de ESA parroquia)
    objetos: dict = field(default_factory=dict)       # parroquia -> [Obra] (con barrio)


def _agregar_obra(m: Matrices, par: str, codigo: str, obra: str) -> None:
    lista = m.obras_de.setdefault((par, codigo), [])
    if obra and obra not in lista:
        lista.append(obra)


def matrices_de(proyecto) -> Matrices:
    from . import uniones as U
    m = Matrices(parroquias=sorted({o.parroquia for o in getattr(proyecto, "obras", None) or [] if o.parroquia}))
    for o in getattr(proyecto, "obras", None) or []:
        m.obras.setdefault(o.parroquia, []).append(o.obra)
        m.objetos.setdefault(o.parroquia, []).append(o)
    for f in getattr(proyecto, "filas", None) or []:
        for c in _codigos(f.get("contrato")) + _codigos(f.get("convenio")):
            c = U.normalizar(c)
            m.codigos.setdefault(f["parroquia"], set()).add(c)
            _agregar_obra(m, f["parroquia"], c, f.get("obra") or "")
    for c in getattr(proyecto, "convenios_web", None) or []:     # convenios del PP en la página del Municipio
        if c.get("es_pp") and c.get("codigo") and c.get("parroquia") in m.parroquias:
            k = U.normalizar(c["codigo"])
            m.codigos.setdefault(c["parroquia"], set()).add(k)
            for o in c.get("obras") or []:
                _agregar_obra(m, c["parroquia"], k, o)
    ruta = getattr(proyecto, "ruta_contratos", None)
    if ruta and Path(ruta).exists():
        try:
            _cab, det, _av = L.leer_contratos(ruta)
        except Exception:  # noqa: BLE001  (sin el Excel 2 se cruza solo con el 1)
            det = []
        for d in det:
            par = _nombre_parroquia(d.parroquia, m.parroquias)
            if par not in m.parroquias or not d.contrato:
                continue
            for c in L.contratos_en(d.contrato) + L.convenios_en(d.contrato) or [d.contrato.strip()]:
                c = U.normalizar(c)
                m.codigos.setdefault(par, set()).add(c)
                _agregar_obra(m, par, c, d.obra or "")
    return m


def _por_nombre(c, o) -> float:
    """Qué tanto se parece la certificación a la obra (0 si no). Pide el nombre de la obra y, si la obra tiene barrio,
    también el barrio (antes bastaban 2 palabras iguales y unía «Unidades educativas» con «Techado de la casa
    comunal»)."""
    from . import cruce as C
    texto = " ".join((c.obra or "", c.desc_cert or ""))
    po = C.parecido(o.obra, texto) if C.fichas(getattr(o, "obra", "")) else 0.0
    if po < 0.6:
        return 0.0
    barrio = getattr(o, "barrio", "") or ""
    if C.fichas(barrio):
        pb = C.parecido(barrio, texto)
        if pb < 0.6:
            return 0.0
        return round(0.5 * po + 0.5 * pb, 3)
    return round(po * 0.9, 3)                   # sin barrio en su matriz: vale un poco menos


def cruzar(compromisos: list[Compromiso], m: Matrices, confirmadas: dict | None = None) -> tuple[dict, list]:
    """(dentro: parroquia -> [(compromiso, obras de su matriz)], fuera: [(compromiso, parroquia, motivo)]).
    Cada compromiso de «dentro» dice en c.union qué tan segura es la unión (uniones.CODIGO / CONFIRMADA /
    POR_CONFIRMAR) y en c.union_motivo por qué."""
    from . import uniones as U
    confirmadas = U.leer() if confirmadas is None else confirmadas
    dentro: dict[str, list] = {}
    fuera: list = []

    def por_nombre(c, par):
        mejores = sorted(((_por_nombre(c, o), o) for o in m.objetos.get(par, [])), key=lambda x: -x[0])
        buenos = [(s_, o) for s_, o in mejores if s_ > 0
                  and U.respuesta(confirmadas, U.clave(c, par, o.obra)) != "no"]
        return buenos[0][1] if buenos else None

    for c in compromisos:
        c.union, c.union_motivo = "", ""
        par = _nombre_parroquia(c.parroquia, m.parroquias)
        if par not in m.parroquias:
            fuera.append((c, c.parroquia, "La parroquia no está en su matriz de parroquias."))
            continue
        propios = m.codigos.get(par, set())
        mios = U.de_compromiso(c)
        iguales = sorted(mios & propios)
        if iguales:
            c.union, c.union_motivo = U.CODIGO, f"mismo código {iguales[0]}"
            dentro.setdefault(par, []).append((c, m.obras_de.get((par, iguales[0]), [])))
            continue
        k = c.contrato
        # código casi igual (error de tipeo en SmartGob): se propone, usted lo confirma
        raros = U.sueltos(" ".join((c.descripcion, c.desc_cert))) | ({k} if k else set())
        casi = sorted({p_ for x in raros for p_ in propios if U.parecido(x, p_)})
        if casi:
            obras = m.obras_de.get((par, casi[0]), [])
            r = U.respuesta(confirmadas, U.clave(c, par, obras[0] if obras else casi[0]))
            if r != "no":
                c.union = U.CONFIRMADA if r == "si" else U.POR_CONFIRMAR
                c.union_motivo = f"SmartGob dice {k or sorted(raros)[0]}; en su matriz está {casi[0]} (código parecido)"
                dentro.setdefault(par, []).append((c, obras))
                continue
        otras = sorted(p_ for p_, cs in m.codigos.items() if k and (k in cs or U.normalizar(k) in cs))
        if otras:                                   # su matriz dice que ese contrato es de otra parroquia
            fuera.append((c, par, f"El {k} está en sus matrices pero en {', '.join(otras)}, no en {par}."))
            continue
        o = por_nombre(c, par)
        if o is not None:
            r = U.respuesta(confirmadas, U.clave(c, par, o.obra))
            c.union = U.CONFIRMADA if r == "si" else U.POR_CONFIRMAR
            c.union_motivo = "solo por el nombre de la obra y el barrio" + (
                f" (el {k} no está en sus matrices)" if k else "")
            dentro.setdefault(par, []).append((c, [o.obra]))
            continue
        if k:
            fuera.append((c, par, f"El {k} no está ni en la matriz de parroquias ni en contratos y convenios."))
        else:
            fuera.append((c, par, f"Sin contrato o convenio, y la obra no aparece en la matriz de {par}."))
    return dentro, fuera


# ------------------------------------------------------------------ para el tablero (página «Pagos»)
def pagos_web(proyecto, archivos) -> dict:
    """Lo mismo que el Excel de pagos, para el tablero: solo lo que cuadra con sus matrices. Por año (no se suman años:
    lo que no se paga se vuelve a comprometer el año siguiente y se contaría dos veces)."""
    archivos = [a for a in (archivos or []) if _donde_esta(a).exists()]
    if not archivos:
        return {"hay": False, "motivo": "sin_archivos"}
    if proyecto is None or not getattr(proyecto, "obras", None):
        return {"hay": False, "motivo": "sin_matriz"}
    from . import uniones as U
    reps = leer_varios(archivos)
    m = matrices_de(proyecto)
    conf = U.leer()
    dentro, fuera = cruzar([c for r in reps for c in r.compromisos], m, conf)
    fuente = {id(c): r.ruta.name for r in reps for c in r.compromisos}
    ids: dict[tuple, list] = {}
    for o in proyecto.obras:
        if getattr(o, "id", None):
            ids.setdefault((o.parroquia, L.norm(o.obra)), []).append(o.id)
    items = []
    for par, lista in dentro.items():
        for c, obras in lista:
            if not c.compromiso and c.certificado <= TOL:
                continue
            texto, grupo = c.estado
            com = round(c.comprometido, 2) if c.compromiso else 0.0
            pag = round(min(c.pagado, com) if com else c.pagado, 2)
            tram = round(min(c.sin_pagar, max(0.0, com - pag)) if com else c.sin_pagar, 2)
            items.append({"parroquia": par, "anio": c.anio, "obra": obras[0] if obras else c.obra,
                          "obra_sg": c.obra, "obras": [i for o in obras for i in ids.get((par, L.norm(o)), [])],
                          "contrato": c.contrato, "tipo": c.tipo, "beneficiario": c.beneficiario,
                          "certificado": round(c.certificado, 2), "comprometido": com, "pagado": pag,
                          "en_tramite": tram, "falta_planillar": round(max(0.0, com - pag - tram), 2),
                          "por_pagar": c.por_pagar, "planillas": c.planillas, "ultimo_pago": c.ultimo_pago,
                          "viene_de": c.viene_de, "estado": texto, "grupo": grupo,
                          "solo_certificado": not c.compromiso, "union": c.union, "union_texto": U.TEXTO.get(c.union, ""),
                          "union_motivo": c.union_motivo,
                          "clave": U.clave(c, par, obras[0] if obras else c.obra),
                          "certificacion": c.certificacion, "compromiso": c.compromiso,
                          "partida": _codigo(c.partida), "archivo": fuente.get(id(c), ""), "devengado": round(c.devengado, 2),
                          "retencion_supuesta": round(c.retencion_supuesta, 2)})

    items.sort(key=lambda x: (x["anio"], x["parroquia"], -x["por_pagar"]))
    anios = sorted({r.anio for r in reps if r.anio})
    dudosas = [x for x in items if x["union"] == U.POR_CONFIRMAR]
    return {"hay": bool(items), "motivo": "" if items else "nada_cuadra", "anios": anios,
            "hasta": {str(r.anio): r.hasta for r in reps if r.anio and r.hasta},
            "items": items, "no_cuadra": {"n": len(fuera), "pagado": round(sum(c.pagado for c, _p, _m in fuera), 2)},
            "dudosas": {"n": len(dudosas), "pagado": round(sum(x["pagado"] for x in dudosas), 2)},
            "fuera": [{"parroquia": p_, "anio": c.anio, "obra_sg": c.obra, "contrato": c.contrato, "motivo": mot,
                       "comprometido": round(c.comprometido, 2), "pagado": round(c.pagado, 2)}
                      for c, p_, mot in fuera if c.compromiso or c.pagado > TOL][:300],
            "avisos": [a for r in reps for a in r.avisos][:50],
            "revisadas": {par: sorted({a for pn, d in revisadas(reps).items() if U.misma_parroquia(pn, par)
                                       for a, ok in d.items() if ok})
                          for par in m.parroquias},
            "incompletos": sorted({f"{r.anio} {r.parroquia_de.get(k, k)}" for r in reps for k in r.incompletas})}


# ------------------------------------------------------------------ Excel
COLS = [("Año", "anio", 6), ("Certificación", "certificacion", 13), ("Obra / proyecto (SmartGob)", "obra", 46),
        ("Compromiso", "compromiso", 13), ("Fecha", "fecha", 11), ("Contratista / beneficiario", "beneficiario", 26),
        ("Contrato o convenio", "contrato", 18), ("Tipo", "tipo", 10), ("Viene de", "viene", 8),
        ("Certificado", "certificado", 14), ("Comprometido en el año", "comprometido", 14),
        ("Planillado (devengado)", "devengado", 14), ("Planillas", "planillas", 8), ("Pagado", "pagado", 14),
        ("Último pago", "ultimo_pago", 11), ("Planillado sin pagar (en trámite)", "sin_pagar", 14),
        ("Por pagar (pasa al año siguiente)", "por_pagar", 14), ("Estado real de pago", "estado", 36),
        ("Obra en su matriz (cruce)", "matriz", 40), ("Qué tan segura es la unión", "union", 26),
        ("Por qué se unió", "union_motivo", 40)]
DINEROS = {"certificado", "comprometido", "devengado", "pagado", "sin_pagar", "por_pagar"}


def _fila(c: Compromiso, matriz: dict) -> dict:
    texto, grupo = c.estado
    return {"anio": c.anio, "certificacion": c.certificacion, "obra": c.obra, "compromiso": c.compromiso,
            "fecha": c.fecha or c.fecha_cert, "beneficiario": c.beneficiario, "contrato": c.contrato,
            "tipo": c.tipo, "viene": c.viene_de, "certificado": round(c.certificado, 2),
            "comprometido": round(c.comprometido, 2), "devengado": round(c.devengado, 2),
            "planillas": c.planillas or None, "pagado": round(c.pagado, 2), "ultimo_pago": c.ultimo_pago,
            "sin_pagar": c.sin_pagar, "por_pagar": c.por_pagar, "estado": texto, "grupo": grupo,
            "matriz": "; ".join(matriz.get(id(c), [])), "union": _texto_union(c.union),
            "union_motivo": c.union_motivo}


def _texto_union(u: str) -> str:
    from . import uniones as U
    return U.TEXTO.get(u, "")


def _color(grupo: str):
    if grupo == "revisar":
        return F.REVISAR[1], F.REVISAR[2]
    g = F.GRUPOS.get(grupo)
    return (g[2], g[3]) if g else (None, F.TEXTO)


def _nombre_hoja(wb, nombre: str) -> str:
    base = re.sub(r"[\[\]:*?/\\]", " ", nombre).strip()[:31] or "PARROQUIA"
    n, k = base, 2
    while n in wb.sheetnames:
        n = f"{base[:28]} {k}"
        k += 1
    return n


def _donde_esta(a) -> Path:
    """Si el Excel ya no está donde se eligió, puede haberse pasado a la carpeta «sin datos» de al lado."""
    a = Path(a)
    if not a.exists() and (a.parent / "sin datos" / a.name).exists():
        return a.parent / "sin datos" / a.name
    return a


def armar_excel(archivos: list[str], destino: Path, proyecto=None) -> Path:
    if not archivos:
        raise RuntimeError("Primero traiga o elija los Excel del reporte de SmartGob.")
    reps = leer_varios(archivos)
    if not any(r.compromisos for r in reps):
        motivos = [a for r in reps for a in r.avisos][:6]
        raise RuntimeError("En esos Excel no encontré certificaciones ni compromisos. Deben ser el «Reporte de "
                           "auxiliares de egresos por certificaciones y por compromisos» de SmartGob, en Excel."
                           + ("\n\nLo que vi:\n- " + "\n- ".join(motivos) if motivos else ""))
    if proyecto is None or not getattr(proyecto, "obras", None):
        raise RuntimeError("Primero elija la matriz de parroquias (recuadro 1): el Excel de pagos solo trae lo que "
                           "cuadra con ella y con contratos y convenios.")
    m = matrices_de(proyecto)
    dentro, fuera = cruzar([c for r in reps for c in r.compromisos], m)
    if not dentro:
        raise RuntimeError("Nada de lo que trae SmartGob cuadra con su matriz de parroquias ni con contratos y "
                           "convenios (ni la parroquia, ni el contrato o convenio, ni el nombre de la obra).")
    por_parroquia = {p: [c for c, _o in lista] for p, lista in dentro.items()}
    matriz = {id(c): obras for lista in dentro.values() for c, obras in lista}
    hasta = {r.anio: r.hasta for r in reps}

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for parroquia in sorted(por_parroquia):
        _hoja_parroquia(wb, parroquia, por_parroquia[parroquia], matriz, hasta)
    _hoja_detalle(wb, [c for p in sorted(por_parroquia) for c in por_parroquia[p]])
    if fuera:
        _hoja_fuera(wb, fuera)
    avisos = [a for r in reps for a in r.avisos]
    if avisos:
        ws = wb.create_sheet("REVISAR")
        F._titulo(ws, "Para revisar", "Diferencias entre lo leído y los totales del propio reporte.", 1)
        for i, a in enumerate(avisos, 4):
            F._celda(ws, i, 1, a, fondo=F.REVISAR[1], letra=F.REVISAR[2])
        ws.column_dimensions["A"].width = 120
    _hoja_arrastres(wb, por_parroquia, reps, hasta)          # el cuadro final, al último
    wb.active = len(wb.sheetnames) - 1
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"PAGOS PP SmartGob {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    wb.save(ruta)
    return ruta


def _hoja_parroquia(wb, parroquia: str, lista: list[Compromiso], matriz: dict, hasta: dict) -> None:
    lista = sorted(lista, key=lambda c: (c.anio, c.certificacion, c.compromiso))
    ws = wb.create_sheet(_nombre_hoja(wb, parroquia))
    fila = F._titulo(ws, f"Pagos reales · {parroquia}", "SmartGob: reporte auxiliar de egresos por certificación y "
                     "compromiso. " + F.generado(), len(COLS))
    for anio in sorted({c.anio for c in lista}):
        del_anio = [c for c in lista if c.anio == anio]
        s = {k: sum(getattr(c, k) for c in del_anio) for k in ("comprometido", "pagado", "sin_pagar", "por_pagar")}
        ws.cell(fila, 1, f"{anio}" + (f" (hasta {hasta[anio]})" if hasta.get(anio) else "")).font = \
            Font(name=F.LETRA, bold=True, color=F.TEXTO)
        ws.cell(fila, 3, f"Comprometido $ {s['comprometido']:,.2f} · Pagado $ {s['pagado']:,.2f} · En trámite "
                         f"$ {s['sin_pagar']:,.2f} · Por pagar $ {s['por_pagar']:,.2f}").font = \
            Font(name=F.LETRA, color=F.TEXTO)
        fila += 1
    fila += 1
    F._cabecera(ws, fila, COLS)
    cab = fila
    for c in lista:
        fila += 1
        d = _fila(c, matriz)
        fondo, letra = _color(d["grupo"])
        for j, (_t, k, _a) in enumerate(COLS, 1):
            es_estado = k == "estado"
            F._celda(ws, fila, j, d[k], fondo=fondo if es_estado else None, letra=letra if es_estado else F.TEXTO,
                     negrita=es_estado, formato=F.DINERO if k in DINEROS else None,
                     centro=k in ("anio", "planillas", "viene"))
    F._fin_tabla(ws, cab, len(COLS), len(lista), col_fija=4)


def _hoja_fuera(wb, fuera: list) -> None:
    ws = wb.create_sheet("NO CUADRA")
    cols = [("Año", "anio", 6), ("Parroquia", "parroquia", 18), ("Por qué no está en las otras hojas", "motivo", 60),
            ("Certificación", "certificacion", 13), ("Compromiso", "compromiso", 13), ("Obra / proyecto (SmartGob)",
            "obra", 46), ("Contratista / beneficiario", "beneficiario", 26), ("Contrato o convenio", "contrato", 18),
            ("Comprometido", "comprometido", 14), ("Pagado", "pagado", 14)]
    fila = F._titulo(ws, "Lo de SmartGob que no cuadra con sus matrices",
                     "No suma en ninguna otra hoja. Si es del Presupuesto Participativo, corrija la matriz de parroquias "
                     "o contratos y convenios y vuelva a armar este Excel. " + F.generado(), len(cols))
    F._cabecera(ws, fila, cols)
    cab = fila
    for c, par, motivo in sorted(fuera, key=lambda x: (x[0].anio, x[1], x[0].certificacion)):
        fila += 1
        d = {"anio": c.anio, "parroquia": par, "motivo": motivo, "certificacion": c.certificacion,
             "compromiso": c.compromiso, "obra": c.obra, "beneficiario": c.beneficiario, "contrato": c.contrato,
             "comprometido": round(c.comprometido, 2), "pagado": round(c.pagado, 2)}
        for j, (_t, k, _a) in enumerate(cols, 1):
            F._celda(ws, fila, j, d[k], formato=F.DINERO if k in ("comprometido", "pagado") else None,
                     fondo=F.REVISAR[1] if k == "motivo" else None)
    F._fin_tabla(ws, cab, len(cols), len(fuera), col_fija=3)


def _hoja_detalle(wb, todos: list[Compromiso]) -> None:
    ws = wb.create_sheet("DETALLE SMARTGOB")
    cols = [("Año", "anio", 6), ("Parroquia", "parroquia", 16), ("Compromiso", "cmp", 13),
            ("Contrato o convenio", "contrato", 18), ("Fecha", "fecha", 11), ("Documento", "doc", 18),
            ("Beneficiario", "beneficiario", 28), ("Descripción", "descripcion", 60),
            ("Comprometido", "compromiso", 13), ("Planillado (devengado)", "devengado", 14), ("Pagado", "pagado", 14)]
    fila = F._titulo(ws, "Cada movimiento en SmartGob", "Planillas o facturas (devengado), pagos y ajustes de cada "
                     "compromiso. " + F.generado(), len(cols))
    F._cabecera(ws, fila, cols)
    cab, n = fila, 0
    for c in todos:
        for m in c.movimientos:
            fila += 1
            n += 1
            d = {"anio": c.anio, "parroquia": c.parroquia, "cmp": c.compromiso or c.certificacion,
                 "contrato": c.contrato, **m}
            for j, (_t, k, _a) in enumerate(cols, 1):
                v = d.get(k)
                if k in ("compromiso", "devengado", "pagado") and not v:
                    v = None
                F._celda(ws, fila, j, v, formato=F.DINERO if k in ("compromiso", "devengado", "pagado") else None)
    F._fin_tabla(ws, cab, len(cols), n, col_fija=3)


def _hoja_arrastres(wb, por_parroquia: dict, reps: list[Reporte], hasta: dict) -> None:
    ws = wb.create_sheet("ARRASTRES")
    anios_sg = {r.anio for r in reps if r.anio}
    anios = sorted(set(ANIOS) | anios_sg)
    ultimo = max(anios)
    parroquias = sorted(por_parroquia)
    n = len(anios) + 2
    fila = F._titulo(ws, "Arrastres por parroquia y año",
                     "Lo comprometido que quedó sin pagar al cierre de cada año y pasa al siguiente (el último año "
                     f"pasa a {ultimo + 1}). Años en amarillo: sin reporte de SmartGob, se llenan a mano. "
                     + F.generado(), n)

    def tabla(fila: int, titulo: str, valor, con_total: bool = True) -> int:
        ws.cell(fila, 1, titulo).font = Font(name=F.LETRA, size=12, bold=True, color=F.TEXTO)
        fila += 1
        cols = [("Parroquia", "p", 24)]
        for a in anios:
            t = str(a)
            if a == ultimo and hasta.get(a):
                t += f" (al {hasta[a]})"
            cols.append((t, str(a), 15))
        if con_total:
            cols.append(("Total", "t", 16))
        m = len(cols)
        F._cabecera(ws, fila, cols)
        primera = fila + 1
        for p in parroquias:
            fila += 1
            F._celda(ws, fila, 1, p, negrita=True)
            for j, a in enumerate(anios, 2):
                if a in anios_sg:
                    v = round(sum(valor(c) for c in por_parroquia.get(p, []) if c.anio == a), 2)
                    F._celda(ws, fila, j, v, formato=F.DINERO)
                else:
                    F._celda(ws, fila, j, None, fondo=F.REVISAR[1], formato=F.DINERO)
            if con_total:
                F._celda(ws, fila, n, f"=SUM(B{fila}:{get_column_letter(n - 1)}{fila})", formato=F.DINERO,
                         negrita=True)
        fila += 1
        F._celda(ws, fila, 1, "TOTAL", negrita=True)
        for j in range(2, m + 1):
            le = get_column_letter(j)
            F._celda(ws, fila, j, f"=SUM({le}{primera}:{le}{fila - 1})", formato=F.DINERO, negrita=True)
        return fila + 3

    fila = tabla(fila, "Por pagar al cierre del año (arrastre que pasa al año siguiente)", lambda c: c.por_pagar,
                 con_total=False)   # sumar años contaría dos veces lo que se vuelve a comprometer
    fila = tabla(fila, "Pagado en el año de contratos de años anteriores (arrastre que llegó)",
                 lambda c: c.pagado if c.viene_de else 0.0)
    tabla(fila, "Pagado en el año (todo)", lambda c: c.pagado)
    ws.freeze_panes = "B6"
