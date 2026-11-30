"""Excel REGISTRO MAESTRO de cierre pre-llenado (fase 2 del informe de cierre).

Crea el Excel con las mismas hojas, columnas, listas desplegables y formulas que usa
David (FICHA, LIQUIDACION, INVENTARIO_DOCS, PENDIENTES_VISITA, VISITAS, PROCESOS_OBRAS,
LINEA_TIEMPO, OBSERVACIONES) y llena SOLO lo que el paquete de lectura detecto con
seguridad razonable, siempre con su fuente (id del documento + archivo + pagina).

Reglas (las mismas del registro maestro):
- nunca se inventa: si no se encontro, la celda queda vacia y el estado "Por completar";
- todo dato automatico va en AMARILLO y con estado "Por confirmar";
- un documento solo citado por otro no cuenta como "Existe".
Lo que necesita criterio (liquidacion, observaciones de fondo) se completa con Claude.
"""
from __future__ import annotations

import datetime as _dt
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from salida.paquete_cierre import COPIA, DocPaquete, fechaCorta, sinTildes, textoMonto

MODALIDAD_A, MODALIDAD_B = "A", "B"
NOMBRE_MODALIDAD = {
    MODALIDAD_A: "Modalidad A: el GAD Ibarra transfiere al GAD Parroquial y la parroquia contrata/ejecuta.",
    MODALIDAD_B: "Modalidad B: el GAD Ibarra transfiere al Gobierno Provincial (GPI), que cofinancia, "
                 "contrata y ejecuta; la parroquia es beneficiaria.",
}

AZUL_OSCURO, AZUL_LIQ, SECCION, SECCION_LIQ = "1F3864", "1F4E78", "D9E1F2", "DDEBF7"
AMARILLO, RESULTADO, VERDE = "FFF2CC", "FCE4D6", "E2EFDA"
DEPENDENCIAS = ["GAD Parroquial", "Dirección Financiera", "Jurídico", "Secretaría General",
                "Participación Ciudadana", "Contraloría", "Otro"]
_BORDE = Border(*(Side(style="thin", color="BFBFBF"),) * 4)

CHECKLIST_A = [
    ("A01", "Proyecto o petición formal aprobada por la Máxima Autoridad", "GAD Parroquial"),
    ("A02", "Certificado POA", "GAD Parroquial"),
    ("A03", "Certificado PDOT", "GAD Parroquial"),
    ("A04", "Certificación presupuestaria", "Dirección Financiera"),
    ("A05", "Delegación para el Administrador de convenio", "Participación Ciudadana"),
    ("A06", "Convenio", "Secretaría General"),
    ("A07", "Notificación del convenio a las partes intervinientes", "Secretaría General"),
    ("A08", "Resolución del Concejo Municipal de aprobación", "Secretaría General"),
    ("A09", "Informe y solicitud de liquidación de pago del Administrador, con justificativos",
     "Participación Ciudadana"),
    ("A10", "Acuerdo de pago", "Dirección Financiera"),
    ("A11", "Acta de entrega-recepción definitiva según el objeto del convenio", "GAD Parroquial"),
    ("A12", "Solicitud de liquidación y cierre del Ordenador de Gasto", "Participación Ciudadana"),
    ("A13", "Pedido de pago", "Dirección Financiera"),
]
PRIORIDAD_ALTA = {"A04", "A06", "A08", "A11", "A13"}

# procesos SERCOP (MCO-GADAMB-2021-004, CDC-GADAMB-001-2020, MCO-GPI-005-2021...)
_PROCESO = re.compile(r"\b(?:MCO|CDC|COTO|SIE|LICO|RE|MCS|CATE|LCC|CDO|IC|PE|CE|FI|SIE|MC)"
                      r"-[A-Z]{2,10}(?:-[A-Z]{1,6})?-(?:20\d\d-\d{1,4}|\d{1,4}-20\d\d)\b")
_CONTRATO = re.compile(r"\b\d{3,4}-(?:[A-Z]{2,8}-){1,3}20\d\d\b")


# ====================================================================== utilidades
def detectarModalidad(convenio: str, docs: list[DocPaquete]) -> str:
    if "GPI" in (convenio or "").upper():
        return MODALIDAD_B
    texto = " ".join(" ".join(d.textos) for d in docs if d.tipo == "Convenio")[:20000]
    if re.search(r"(?i)gobierno\s+(aut[oó]nomo\s+descentralizado\s+)?provincial|prefectura", texto):
        return MODALIDAD_B
    return MODALIDAD_A


def _alias(pdfs: list[str]) -> dict[str, str]:
    return {n: f"P{i}" for i, n in enumerate(pdfs, start=1)}


def fuente(d: DocPaquete, alias: dict[str, str], pagina: int | None = None) -> str:
    pags = str(pagina) if pagina else d.pags
    return f"{d.id} · {d.pdf} p.{pags} (automático)"


def _normalizarCodigos(texto: str) -> str:
    """'003- MCO-GADAM-2021' -> '003-MCO-GADAM-2021' (el OCR mete espacios)."""
    return re.sub(r"\s*-\s*", "-", texto or "")


def _oracion(texto: str, patron: str, largo: int = 260) -> tuple[str, int] | None:
    """Primera oracion (o linea larga) que contiene el patron, sin saltos de linea."""
    plano = re.sub(r"\s+", " ", texto or "")
    m = re.search(patron, plano, re.IGNORECASE)
    if not m:
        return None
    ini = max(plano.rfind(". ", 0, m.start()) + 2, m.start() - 120, 0)
    fin = plano.find(". ", m.end())
    fin = len(plano) if fin < 0 else fin + 1
    return plano[ini:min(fin, ini + largo)].strip(), m.start()


def _paginaDe(d: DocPaquete, patron: str) -> int | None:
    for p, t in zip(d.paginas, d.textos):
        if re.search(patron, re.sub(r"\s+", " ", t or ""), re.IGNORECASE):
            return p + 1
    return None


# ====================================================================== extraccion de la FICHA
def extraerFicha(docs: list[DocPaquete], convenio: str, alias: dict[str, str]) -> dict:
    """{campo: (valor, fuente)} solo con lo encontrado."""
    datos: dict[str, tuple] = {}
    vivos = [d for d in docs if d.detalle != COPIA]
    conv = next((d for d in vivos if d.tipo == "Convenio"), None)
    if conv:
        texto = "\n".join(conv.textos)
        if conv.fecha:
            datos["fecha"] = (_dt.date.fromisoformat(conv.fecha), fuente(conv, alias, conv.paginas[0] + 1))
        m = re.search(r"(?i)(gobierno\s+aut[oó]nomo\s+descentralizado|gad)\s+parroquial(\s+rural)?\s+(de\s+)?"
                      r"[\"“«]?([A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ]+(?:\s+[A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ]+)?)",
                      re.sub(r"\s+", " ", texto))
        if m:
            nombre = m.group(4).strip().title()
            datos["beneficiario"] = (f"GAD Parroquial Rural de {nombre}",
                                     fuente(conv, alias, _paginaDe(conv, re.escape(m.group(4)))))
        if re.search(r"(?i)gobierno\s+provincial|prefectura", texto):
            datos.setdefault("beneficiario", ("Gobierno Provincial de Imbabura (GPI)",
                                              fuente(conv, alias, _paginaDe(conv, r"gobierno provincial|prefectura"))))
        for campo, patron in (("objeto", r"objeto(\s+del(\s+presente)?\s+convenio)?\s*[:.-]+\s*"),
                              ("plazo", r"plazo[^.]{0,160}?\b(d[ií]as|mes(es)?|años?)\b"),
                              ("administrador", r"administrador(a)?\s+del\s+convenio")):
            o = _oracion(texto, patron)
            if o:
                valor = o[0]
                if campo == "objeto":   # solo lo que sigue a "OBJETO:"
                    valor = re.split(patron, valor, maxsplit=1, flags=re.IGNORECASE)[-1].strip()
                datos[campo] = (valor, fuente(conv, alias, _paginaDe(conv, patron)))
        montos = sorted((m for m in conv.montos if m.con_moneda), key=lambda m: -m.valor)
        if montos:
            datos["monto"] = (montos[0].valor, f"{conv.id} · {conv.pdf} p.{montos[0].pagina}: "
                              f"«{montos[0].linea[:90]}» (automático: el mayor monto en USD del convenio)")
    mods = [d for d in vivos if d.tipo == "Convenio modificatorio"]
    for i, d in enumerate(mods[:2], start=1):
        valor = "Convenio modificatorio" + (f" Nro. {d.numero}" if d.numero else "") + \
            (f" suscrito el {fechaCorta(d.fecha)}" if d.fecha else "")
        o = _oracion("\n".join(d.textos), r"(ampl[ií]a|prorroga|pr[oó]rroga)[^.]{0,120}plazo|plazo[^.]{0,80}hasta")
        if o:
            valor += ". " + o[0]
        datos[f"modificatorio{i}"] = (valor, fuente(d, alias))
    cert = next((d for d in vivos if d.tipo == "Certificación presupuestaria"), None)
    if cert:
        partes = []
        numero = cert.numero
        if not numero:
            m = re.search(r"(?i)certificaci[oó]n\s+presupuestaria\s+(?:nro|n[°º]|no|n[uú]mero)\.?\s*:?\s*(\d{3,8})",
                          re.sub(r"\s+", " ", cert.textos[0] if cert.textos else ""))
            numero = m.group(1) if m else ""
        if numero:
            partes.append(f"Nro. {numero}")
        if cert.fecha:
            partes.append(f"del {fechaCorta(cert.fecha)}")
        mayor = max((m.valor for m in cert.montos if m.con_moneda), default=None)
        if mayor:
            partes.append(f"por USD {textoMonto(mayor)}")
        m = re.search(r"(?i)partida[:\s]+([\d.]{6,}[\w.]*)", " ".join(cert.textos))
        if m:
            partes.append(f"partida {m.group(1).rstrip('.')}")
        datos["certificacion"] = (" ".join(partes) or "Certificación presupuestaria", fuente(cert, alias))
    datos["transferencias"] = []
    for d in vivos:
        if d.tipo not in ("Comprobante", "Orden de pago") and not any(
                re.search(r"(?i)comprobante de (egreso|pago)|transferencia|SPI", t or "") for t in d.textos[:1]):
            continue
        if d.tipo not in ("Comprobante", "Orden de pago"):
            continue
        mayor = max((m for m in d.montos if m.con_moneda), key=lambda m: m.valor, default=None)
        if mayor:
            fecha = _dt.date.fromisoformat(d.fecha) if d.fecha else None
            datos["transferencias"].append((mayor.valor, fecha, f"{d.titulo()} – " + fuente(d, alias, mayor.pagina)))
    return datos


def extraerProcesos(docs: list[DocPaquete], convenio: str, alias: dict[str, str]) -> list[dict]:
    procesos: dict[str, dict] = {}
    conv_clave = re.sub(r"[^A-Z0-9]", "", (convenio or "").upper())
    for d in docs:
        if d.detalle == COPIA:
            continue
        texto = _normalizarCodigos("\n".join(d.textos)).upper()
        codigos = list(dict.fromkeys(m.group(0) for m in _PROCESO.finditer(texto)))
        contratos = [c for c in dict.fromkeys(m.group(0) for m in _CONTRATO.finditer(texto))
                     if re.sub(r"[^A-Z0-9]", "", c) != conv_clave and not _PROCESO.fullmatch(c)]
        for c in codigos:
            # MCO-GADAMB-2021-004 y MCO-GADAMB-2021-0004 son el mismo proceso
            clave = re.sub(r"-0+(\d)", r"-\1", c)
            p = procesos.setdefault(clave, {"codigo": c, "docs": [], "contratos": {}, "fecha": ""})
            p["docs"].append(d)
            for k in contratos:
                p["contratos"][k] = p["contratos"].get(k, 0) + 1
            if d.fecha and (not p["fecha"] or d.fecha < p["fecha"]):
                p["fecha"] = d.fecha
    filas = []
    for p in sorted(procesos.values(), key=lambda p: (p["fecha"] or "9999", p["codigo"])):
        contrato = max(p["contratos"], key=p["contratos"].get) if p["contratos"] else ""
        objeto = ""
        verbos = (r"(construcci[oó]n|elaboraci[oó]n|mejoramiento|adoquinado|estudios?|rehabilitaci[oó]n|"
                  r"mantenimiento|adquisici[oó]n|readecuaci[oó]n|ampliaci[oó]n)")
        claves = [re.escape(p["codigo"])] + ([re.escape(contrato)] if contrato else [])
        for d in p["docs"]:
            plano = re.sub(r"\s+", " ", _normalizarCodigos("\n".join(d.textos)))
            for patron in [r"(?:proceso|objeto|obra)\s*[:.]\s*" + verbos] + \
                    [k + r"\W{1,4}" + verbos for k in claves]:
                m = re.search(patron, plano, re.IGNORECASE)
                if m:
                    ini = m.start(1)
                    fin = re.search(r"[,;.](\s|$)(?!\s*(?:[A-ZÁÉÍÓÚÑ]{2,}\b))|\s(?:adjunto|para su|por lo)\b",
                                    plano[ini + 20:ini + 300])
                    objeto = plano[ini:ini + 20 + (fin.start() if fin else 260)].strip(" ,.;\"”“")
                    break
            if objeto:
                break
        filas.append({"codigo": p["codigo"], "contrato": contrato, "objeto": objeto,
                      "fecha": _dt.date.fromisoformat(p["fecha"]) if p["fecha"] else None,
                      "docs": ", ".join(d.id for d in p["docs"][:8])})
    return filas[:10]


# ====================================================================== escritura
class _Hoja:
    def __init__(self, ws, anchos: dict[str, float]):
        self.ws = ws
        for col, ancho in anchos.items():
            ws.column_dimensions[col].width = ancho

    def titulo(self, texto: str, sub: list[str]):
        self.ws["A1"] = texto
        self.ws["A1"].font = Font(bold=True, size=14, color=AZUL_OSCURO)
        for i, t in enumerate(sub, start=2):
            self.ws.cell(row=i, column=1, value=t).font = Font(italic=True, size=9, color="595959")

    def encabezado(self, fila: int, titulos: list[str], color: str = AZUL_OSCURO):
        for c, t in enumerate(titulos, start=1):
            celda = self.ws.cell(row=fila, column=c, value=t)
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor=color)
            celda.alignment = Alignment(wrap_text=True, vertical="center")
            celda.border = _BORDE

    def seccion(self, fila: int, texto: str, columnas: int, color: str = SECCION):
        for c in range(1, columnas + 1):
            self.ws.cell(row=fila, column=c).fill = PatternFill("solid", fgColor=color)
        self.ws.cell(row=fila, column=1, value=texto).font = Font(bold=True, color=AZUL_OSCURO)

    def fila(self, fila: int, valores: list, amarillas: tuple = (), formato: dict | None = None):
        for c, v in enumerate(valores, start=1):
            if v is None:
                continue
            celda = self.ws.cell(row=fila, column=c, value=v)
            celda.alignment = Alignment(wrap_text=isinstance(v, str) and len(v) > 30, vertical="top")
            celda.border = _BORDE
            if c in amarillas:
                celda.fill = PatternFill("solid", fgColor=AMARILLO)
            if isinstance(v, (_dt.date, _dt.datetime)):
                celda.number_format = "DD/MM/YYYY"
        for c, f in (formato or {}).items():
            self.ws.cell(row=fila, column=c).number_format = f

    def lista(self, rango: str, opciones: list[str]):
        dv = DataValidation(type="list", formula1='"' + ",".join(opciones) + '"', allow_blank=True)
        self.ws.add_data_validation(dv)
        dv.add(rango)

    def colores(self, rango: str, valores: dict[str, str]):
        for valor, color in valores.items():
            self.ws.conditional_formatting.add(rango, CellIsRule(
                operator="equal", formula=[f'"{valor}"'], fill=PatternFill("solid", fgColor=color)))


USD = "#,##0.00"


def crearMaestro(paquete: dict, ruta: str | Path, modalidad: str | None = None) -> Path:
    """paquete: resultado de salida.paquete_cierre.armarPaquete."""
    docs: list[DocPaquete] = paquete["docs"]
    convenio = paquete.get("convenio") or ""
    alias = _alias(paquete.get("pdfs") or sorted({d.pdf for d in docs}))
    modalidad = modalidad or detectarModalidad(convenio, docs)
    ficha = extraerFicha(docs, convenio, alias)
    procesos = extraerProcesos(docs, convenio, alias)
    contraparte = "GPI" if modalidad == MODALIDAD_B else "GAD Parroquial"
    hoy = _dt.date.today()
    nro = convenio or "(sin número)"

    wb = Workbook()
    wb.remove(wb.active)
    _ficha(wb, nro, modalidad, ficha, hoy)
    _liquidacion(wb, nro, modalidad)
    filas_inv = _inventario(wb, nro, docs, paquete["checklist"], alias, contraparte)
    _pendientes(wb, nro, paquete["checklist"], filas_inv, contraparte)
    _visitas(wb, nro)
    _procesos(wb, nro, procesos, modalidad)
    _linea(wb, nro, docs, alias, ficha)
    _observaciones(wb, nro, paquete["checklist"], modalidad, ficha)
    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 90
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    recordarGenerado(ruta)
    return ruta


MARCA = "_maestro_generado.json"


def rutaLibre(carpeta: Path, convenio: str, nombre: str = "00_REGISTRO-MAESTRO_borrador",
              ext: str = ".xlsx") -> Path:
    """Nunca pisa un maestro que el usuario ya pudo haber editado: el borrador anterior solo se
    reemplaza si sigue tal como lo dejo el programa (misma fecha de modificacion)."""
    import json
    base = re.sub(r'[\\/:*?"<>|]', "-", convenio or "CONVENIO")
    try:
        marca = json.loads((carpeta / MARCA).read_text(encoding="utf-8"))
    except Exception:
        marca = {}
    ruta = carpeta / f"{base}_{nombre}{ext}"
    n = 2
    while ruta.exists():
        if marca.get(ruta.name) == ruta.stat().st_mtime_ns:
            return ruta
        ruta = carpeta / f"{base}_{nombre}_{n}{ext}"
        n += 1
    return ruta


def maestroEditado(carpeta: Path) -> Path | None:
    """El Excel maestro de la carpeta que el usuario ya modifico (o None si no hay o sigue intacto)."""
    import json
    try:
        marca = json.loads((Path(carpeta) / MARCA).read_text(encoding="utf-8"))
    except Exception:
        marca = {}
    for x in sorted(Path(carpeta).glob("*REGISTRO-MAESTRO*.xls*")):
        if x.name.startswith("~$"):
            continue
        if marca.get(x.name) != x.stat().st_mtime_ns:
            return x
    return None


def recordarGenerado(ruta: Path) -> None:
    import json
    marca_ruta = ruta.parent / MARCA
    try:
        marca = json.loads(marca_ruta.read_text(encoding="utf-8"))
    except Exception:
        marca = {}
    marca[ruta.name] = ruta.stat().st_mtime_ns
    try:
        marca_ruta.write_text(json.dumps(marca), encoding="utf-8")
    except OSError:
        pass


# ---------------------------------------------------------------------- FICHA
def _ficha(wb, nro, modalidad, f: dict, hoy):
    h = _Hoja(wb.create_sheet("FICHA"), {"A": 44, "B": 46, "C": 40, "D": 18})
    ws = h.ws
    h.titulo(f"REGISTRO GENERAL- CIERRE DE CONVENIO {nro}", [
        f"Borrador automático del Archivador ({hoy:%d/%m/%Y}). {NOMBRE_MODALIDAD[modalidad]}",
        "Amarillo = dato automático por confirmar (fuente: id del documento del paquete + archivo + "
        "página). Vacío = no se encontró: completar con los documentos."])
    h.encabezado(5, ["Campo", "Valor", "Fuente", "Estado del dato"])
    campos = [
        ("Nro. de convenio", "nro"), ("Beneficiario", "beneficiario"), ("Objeto del convenio", "objeto"),
        ("Fecha de suscripción", "fecha"), ("Plazo original", "plazo"),
        ("Monto del convenio (USD)", "monto"), ("Modificatorio 1", "modificatorio1"),
        ("Modificatorio 2", "modificatorio2"), ("Certificación presupuestaria", "certificacion"),
        ("Memorando de detalle de transferencia", "memorando"),
        ("Administrador del convenio (GAD Ibarra)", "administrador"),
        ("Periodo de administración parroquial", "periodo"),
        ("Ejecutado declarado (USD)", "ejecutado"),
    ]
    for i, (nombre, clave) in enumerate(campos, start=6):
        if clave == "nro":
            valor, fuente_, estado = (nro if nro != "(sin número)" else None), \
                "Paquete de lectura (nombre de la carpeta o texto)", "Por confirmar"
        elif clave in f:
            valor, fuente_ = f[clave]
            estado = "Por confirmar"
        else:
            valor, fuente_, estado = None, None, "Por completar"
        h.fila(i, [nombre, valor, fuente_, estado], amarillas=(2,) if valor is not None else (),
               formato={2: USD} if clave in ("monto", "ejecutado") else None)
    h.lista("D6:D18", ["Confirmado", "Por confirmar", "Por completar"])

    h.seccion(19, "TRANSFERENCIAS RECIBIDAS (comprobantes de Financiero)", 4)
    h.encabezado(20, ["Concepto", "Monto (USD)", "Fecha", "Fuente"])
    trans = f.get("transferencias", [])[:3]
    nombres = ["Primera transferencia", "Segunda transferencia", "Tercera transferencia"]
    for k in range(3):
        if k < len(trans):
            monto, fecha, fte = trans[k]
            h.fila(21 + k, [nombres[k], monto, fecha, fte], amarillas=(2, 3), formato={2: USD})
        else:
            h.fila(21 + k, [nombres[k], None, None, "Por completar (o 0 con «No aplica» si fue un solo desembolso)"])
    h.fila(24, ["Total transferido", "=SUM(B21:B23)", None, "Cálculo"], formato={2: USD})
    h.fila(25, ["Diferencia frente al monto del convenio", "=B11-B24", None, "Cálculo"], formato={2: USD})
    h.fila(26, ["SALDO NO JUSTIFICADO A LIQUIDAR (ver hoja LIQUIDACION)",
                "=LIQUIDACION!C24" if modalidad == MODALIDAD_A else "=LIQUIDACION!C22", None,
                "Viene de LIQUIDACION"], formato={2: USD})
    ws["B26"].fill = PatternFill("solid", fgColor=VERDE)

    bloques = [
        (27, "RESUMEN DOCUMENTAL (se actualiza solo desde INVENTARIO_DOCS)",
         ["Existe", "Incompleto", "Falta", "Por confirmar", "No aplica"], "INVENTARIO_DOCS!$E$6:$E$100"),
        (36, "RESUMEN DE OBSERVACIONES (se actualiza solo desde OBSERVACIONES)",
         ["Abierta", "En gestión", "Subsanada", "Descartada"], "OBSERVACIONES!$G$6:$G$60"),
        (43, "RESUMEN DE PENDIENTES DE VISITA (se actualiza solo desde PENDIENTES_VISITA)",
         ["Pendiente", "En gestión", "Conseguido", "No existe", "No requerido"], "PENDIENTES_VISITA!$H$6:$H$70"),
        (51, "RESUMEN DE VISITAS (se actualiza solo desde VISITAS)",
         ["Programada", "Realizada", "Reprogramada", "Cancelada"], "VISITAS!$B$6:$B$60"),
    ]
    for fila, titulo, estados, rango in bloques:
        h.seccion(fila, titulo, 4)
        h.encabezado(fila + 1, ["Estado", "Cantidad"])
        for k, e in enumerate(estados):
            r = fila + 2 + k
            h.fila(r, [e, f"=COUNTIF({rango},A{r})"])
        if fila == 27:
            r = fila + 2 + len(estados)
            h.fila(r, ["Total documentos registrados", f"=SUM(B{fila + 2}:B{r - 1})"])


# ---------------------------------------------------------------------- LIQUIDACION
def _liquidacion(wb, nro, modalidad):
    h = _Hoja(wb.create_sheet("LIQUIDACION"), {"A": 6, "B": 62, "C": 18, "D": 70})
    ws = h.ws
    h.titulo(f"LIQUIDACIÓN ECONÓMICA PARA EL CIERRE – CONVENIO {nro}", [
        ("Modalidad B: el GPI cofinancia, contrata y ejecuta. " if modalidad == MODALIDAD_B else "") +
        "Esqueleto automático: completar con la documentación. Amarillo = por completar · "
        "Verde = viene de otra hoja · Negro = fórmula."])
    h.encabezado(4, ["#", "Concepto", "USD", "Fuente / comentario"], color=AZUL_LIQ)

    def sec(fila, letra, texto):
        h.fila(fila, [letra, texto])
        for c in range(1, 5):
            ws.cell(row=fila, column=c).fill = PatternFill("solid", fgColor=SECCION_LIQ)
            ws.cell(row=fila, column=c).font = Font(bold=True)

    def dato(fila, n, texto, valor, coment=None, color=None):
        h.fila(fila, [n, texto, valor, coment], formato={3: USD})
        if color:
            ws.cell(row=fila, column=3).fill = PatternFill("solid", fgColor=color)

    sec(5, "A", "RECURSOS TRANSFERIDOS POR EL GAD IBARRA")
    for k in range(3):
        dato(6 + k, f"A{k + 1}", f"Desembolso {k + 1}", f"=FICHA!B{21 + k}", "Viene de FICHA", VERDE)
    dato(9, None, "TOTAL TRANSFERIDO", "=SUM(C6:C8)")
    ws["B9"].font = Font(bold=True)
    if modalidad == MODALIDAD_A:
        sec(11, "B", "GASTO JUSTIFICADO CON DOCUMENTOS (obras recibidas)")
        dato(12, "B1", "Obras según actas / planillas (PROCESOS_OBRAS, sin IVA)", "=PROCESOS_OBRAS!H17",
             "Suma de la columna H de PROCESOS_OBRAS", VERDE)
        dato(15, None, "Subtotal obras sin IVA", "=C12")
        dato(16, None, "IVA 12 % pagado en las facturas", "=ROUND(C15*0.12,2)")
        h.fila(17, ["B4", "¿Reconocer el IVA como gasto del convenio? (Sí / No)", "Sí",
                    "Criterio de Financiero: si el GADPR recuperó el IVA (SRI), poner «No»."])
        h.lista("C17", ["Sí", "No"])
        dato(18, None, "Obras reconocidas", '=IF(C17="Sí",C15+C16,C15)')
        dato(20, "B6", "Otros gastos justificados con documentos", 0, "Llenar solo con documentos.", AMARILLO)
        dato(21, None, "TOTAL GASTO RECONOCIDO", "=C18+C20")
        sec(23, "C", "RESULTADO")
        dato(24, "C1", "SALDO NO JUSTIFICADO: el GADPR debe justificarlo o reintegrarlo al GAD Ibarra",
             "=C9-C21", None, RESULTADO)
        dato(25, "C2", "% del convenio justificado", "=IF(C9=0,0,C21/C9)")
        ws["C25"].number_format = "0.00%"
    else:
        sec(11, "B", "FINANCIAMIENTO TOTAL DEL PROYECTO (según el convenio)")
        dato(12, "B1", "Aporte del GPI (ejecución y aporte)", None, "Por completar", AMARILLO)
        dato(13, "B2", "Aporte del GAD Ibarra", "=C9")
        dato(14, None, "PRESUPUESTO TOTAL DEL PROYECTO", "=C12+C13")
        dato(15, "B3", "% del proyecto que aporta el GAD Ibarra", "=IF(C14=0,0,C13/C14)")
        ws["C15"].number_format = "0.00%"
        sec(17, "C", "GASTO JUSTIFICADO CON DOCUMENTOS")
        dato(18, "C1", "Parte municipal del gasto documentado del proyecto (gasto total × % del GAD Ibarra)",
             "=ROUND(C19*C15,2)")
        dato(19, "C2", "Gasto total del proyecto cancelado por el GPI, con IVA", None, "Por completar", AMARILLO)
        sec(21, "D", "RESULTADO (referencial)")
        dato(22, "D1", "APORTE MUNICIPAL SIN JUSTIFICAR: transferido menos gasto documentado", "=C9-C18",
             None, RESULTADO)
    ws.freeze_panes = "A5"


# ---------------------------------------------------------------------- INVENTARIO
def _inventario(wb, nro, docs, checklist, alias, contraparte) -> dict[str, str]:
    h = _Hoja(wb.create_sheet("INVENTARIO_DOCS"), {"A": 18, "B": 12, "C": 48, "D": 14, "E": 15, "F": 58,
                                                   "G": 20, "H": 12, "I": 14, "J": 30})
    h.titulo(f"INVENTARIO DE DOCUMENTOS - CONVENIO {nro}", [
        "Base: checklist FIN-FIN-RG-005-A (sección A) y documentos hallados en la carpeta (sección B).",
        "Estado automático: «Existe» = el documento está en la carpeta escaneada; «Por confirmar» = solo "
        "citado o no hallado. Verificar en el físico. Amarillo = automático."])
    h.encabezado(5, ["ID", "Origen", "Documento", "Estado en checklist", "Estado actual",
                     "Observación (de la revisión)", "Se solicita a", "Llevar a la visita",
                     "Fecha de verificación", "Ubicación / ID evidencia"])
    h.seccion(6, "A. DOCUMENTOS DEL CHECKLIST INSTITUCIONAL", 10)
    por_id = {c["id"]: c for c in checklist}
    vivos = {d.id: d for d in docs if d.detalle != COPIA}
    usados: set[str] = set()
    estados: dict[str, str] = {}
    for k, (cid, nombre, quien) in enumerate(CHECKLIST_A, start=7):
        c = por_id.get(cid, {"estado": "No hallado", "donde": "", "corto": ""})
        if c["estado"] == "Está":
            ids = [x.strip() for x in c["corto"].split(",") if x.strip()]
            usados.update(ids)
            ubic = "; ".join(f"{i} · {vivos[i].pdf} p.{vivos[i].pags}" for i in ids if i in vivos)
            estado, obs, pedir = "Existe", "Hallado en la carpeta escaneada (automático, verificar).", None
        elif c["estado"] == "Solo citado":
            estado, obs, ubic = "Por confirmar", f"No está en la carpeta; {c['corto']}.", c["corto"]
            pedir = quien
        else:
            estado, obs, ubic, pedir = "Por confirmar", "No hallado en la carpeta escaneada.", None, quien
        estados[cid] = estado
        if pedir == "GAD Parroquial" and contraparte == "GPI":
            pedir = "Otro"
            obs += " Se pide al GPI."
        h.fila(k, [cid, "Checklist", nombre, None, estado, obs, pedir,
                   "Sí" if estado != "Existe" else "No", None, ubic], amarillas=(5,))
    h.seccion(21, "B. DOCUMENTOS ADICIONALES HALLADOS EN LA CARPETA", 10)
    r = 22
    n = 1
    for d in docs:
        if d.detalle == COPIA or d.id in usados:
            continue
        h.fila(r, [f"B{n:02d}", "Carpeta", d.titulo(), None, "Existe",
                   "; ".join(d.notas) or None, None, "No", None, f"{d.id} · {d.pdf} p.{d.pags}"], amarillas=(5,))
        r, n = r + 1, n + 1
    copias = [d for d in docs if d.detalle == COPIA]
    if copias:
        h.fila(r + 1, ["Copias", None, "Copias en la carpeta (no se registran aparte): " + ", ".join(
            f"{d.id}={d.copia_de}" for d in copias)])
    h.lista("E7:E100", ["Existe", "Incompleto", "Falta", "Por confirmar", "No aplica"])
    h.lista("G7:G100", DEPENDENCIAS)
    h.lista("H7:H100", ["Sí", "No"])
    h.colores("E7:E100", {"Falta": "FFC7CE", "Incompleto": "FFEB9C", "Por confirmar": "FFF2CC",
                          "Existe": "C6EFCE"})
    h.ws.freeze_panes = "D6"
    return estados


# ---------------------------------------------------------------------- PENDIENTES
def _pendientes(wb, nro, checklist, estados, contraparte):
    h = _Hoja(wb.create_sheet("PENDIENTES_VISITA"), {"A": 7, "B": 20, "C": 20, "D": 68, "E": 16, "F": 15,
                                                     "G": 10, "H": 16, "I": 44, "J": 12})
    h.titulo(f"PENDIENTES PARA LA VISITA - CONVENIO {nro}", [
        "Borrador automático: un pendiente por cada documento del checklist que no está en la carpeta, más la "
        "verificación física de las obras. A quién se solicita es una propuesta: corregir si es otra dependencia."])
    h.encabezado(5, ["ID", "Tipo", "Se solicita a", "Qué pedir, preguntar o verificar", "Origen",
                     "Estado del origen", "Prioridad", "Estado del pendiente", "Resultado / respuesta obtenida",
                     "Fecha"])
    r, n = 6, 1
    for cid, nombre, quien in CHECKLIST_A:
        if estados.get(cid) == "Existe":
            continue
        if quien == "GAD Parroquial" and contraparte == "GPI":
            quien = "Otro"
        h.fila(r, [f"PV{n:02d}", "Documento", quien, f"Conseguir: {nombre}", cid,
                   f'=IFERROR(INDEX(INVENTARIO_DOCS!$E$7:$E$100,MATCH(E{r},INVENTARIO_DOCS!$A$7:$A$100,0)),"-")',
                   "Alta" if cid in PRIORIDAD_ALTA else "Media", "Pendiente"])
        r, n = r + 1, n + 1
    h.fila(r, [f"PV{n:02d}", "Verificación en campo", contraparte if contraparte == "GAD Parroquial" else "Otro",
               "Constatar en territorio cada obra del convenio (estado físico, fotos) – ver PROCESOS_OBRAS",
               None, None, "Alta", "Pendiente"])
    h.lista("B6:B70", ["Documento", "Pregunta", "Verificación en campo"])
    h.lista("C6:C70", DEPENDENCIAS)
    h.lista("G6:G70", ["Alta", "Media", "Baja"])
    h.lista("H6:H70", ["Pendiente", "En gestión", "Conseguido", "No existe", "No requerido"])
    h.colores("H6:H70", {"Pendiente": "FFC7CE", "En gestión": "FFEB9C", "Conseguido": "C6EFCE",
                         "No existe": "D9D9D9"})
    h.colores("G6:G70", {"Alta": "F8CBAD"})
    h.ws.freeze_panes = "D6"


# ---------------------------------------------------------------------- VISITAS
def _visitas(wb, nro):
    h = _Hoja(wb.create_sheet("VISITAS"), {"A": 6, "B": 14, "C": 12, "D": 26, "E": 30, "F": 40, "G": 18,
                                           "H": 36, "I": 18, "J": 44, "K": 16, "L": 30, "M": 32})
    h.titulo(f"VISITAS TÉCNICAS - CONVENIO {nro}", [
        "Una fila por visita. Se llena antes (objetivo) y después (lo recibido y lo encontrado)."])
    rango_c, rango_h, rango_g = ("PENDIENTES_VISITA!$C$6:$C$70", "PENDIENTES_VISITA!$H$6:$H$70",
                                 "PENDIENTES_VISITA!$G$6:$G$70")
    h.ws["A4"] = (f'="Antes de ir a la parroquia: "&(COUNTIFS({rango_c},"GAD Parroquial",{rango_h},"Pendiente")'
                  f'+COUNTIFS({rango_c},"GAD Parroquial",{rango_h},"En gestión"))&" pendientes por conseguir con '
                  f'el GAD Parroquial, "&COUNTIFS({rango_c},"GAD Parroquial",{rango_h},"Pendiente",{rango_g},"Alta")'
                  f'&" de prioridad alta."')
    h.ws["A4"].font = Font(bold=True, color="C00000")
    h.encabezado(5, ["ID", "Estado de la visita", "Fecha", "Lugar / dependencia", "Personas atendidas (nombre y cargo)",
                     "Objetivo", "Obras verificadas", "Documentos recibidos", "Pendientes atendidos (PV)",
                     "Hallazgos", "Observaciones nuevas (O)", "Fotos y respaldos (archivos o carpeta)",
                     "Siguiente acción"])
    h.lista("B6:B60", ["Programada", "Realizada", "Reprogramada", "Cancelada"])
    h.colores("B6:B60", {"Programada": "DDEBF7", "Realizada": "C6EFCE", "Reprogramada": "FFEB9C",
                         "Cancelada": "D9D9D9"})
    h.ws.freeze_panes = "E6"


# ---------------------------------------------------------------------- PROCESOS
def _procesos(wb, nro, procesos, modalidad):
    h = _Hoja(wb.create_sheet("PROCESOS_OBRAS"), {"A": 6, "B": 24, "C": 12, "D": 78, "E": 22, "F": 20,
                                                  "G": 16, "H": 16, "I": 16, "J": 14, "K": 18, "L": 22,
                                                  "M": 22, "N": 50})
    ws = h.ws
    h.titulo(f"PROCESOS DE CONTRATACIÓN Y OBRAS - CONVENIO {nro}", [
        "Procesos SERCOP y contratos hallados en los documentos (automático, amarillo). Montos, estado "
        "SERCOP y actas: completar con el expediente y el portal de compras públicas."])
    h.encabezado(5, ["ID", "Código SERCOP", "Fecha", "Objeto del proceso", "Estado SERCOP", "Contrato Nro.",
                     "Presupuesto referencial (USD)", "Monto según acta / planilla (USD)",
                     "Diferencia acta - referencial (USD)", "Anticipo (USD)", "Acta de recepción definitiva",
                     "Contratista", "Estado físico (visita)", "Observación"])
    for k in range(10):
        r = 6 + k
        if k < len(procesos):
            p = procesos[k]
            h.fila(r, [f"P{k + 1:02d}", p["codigo"], p["fecha"], p["objeto"] or None, None,
                       p["contrato"] or None, None, None, f'=IF(H{r}="","",H{r}-G{r})', None, "Por confirmar",
                       None, None, f"Citado en {p['docs']} (automático)"], amarillas=(2, 3, 4, 6),
                   formato={7: USD, 8: USD, 9: USD, 10: USD})
        else:
            h.fila(r, [None] * 8 + [f'=IF(H{r}="","",H{r}-G{r})'], formato={9: USD})
    h.lista("K6:K15", ["Sí", "No", "Sin documentación", "Por confirmar"])
    h.colores("K6:K15", {"No": "FFC7CE", "Sin documentación": "FFEB9C", "Sí": "C6EFCE"})

    def total(r, texto, g, hh=None):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        h.fila(r, [texto, None, None, None, None, None, g, hh], formato={7: USD, 8: USD})
        ws.cell(row=r, column=1).font = Font(bold=True)

    total(17, "Suma de los procesos (sin IVA)", "=SUM(G6:G15)", "=SUM(H6:H15)")
    total(18, "Monto del convenio", "=FICHA!B11", "=FICHA!B11")
    if modalidad == MODALIDAD_A:
        total(19, "Monto del convenio sin IVA", "=ROUND(FICHA!B11/1.12,2)", "=ROUND(FICHA!B11/1.12,2)")
        total(20, "Saldo sin IVA tras los procesos (referencial)", "=G19-G17", "=H19-H17")
        total(21, "Ejecutado según actas, con IVA", None, "=ROUND(H17*1.12,2)")
    else:
        total(19, "Presupuesto total del proyecto (LIQUIDACION)", "=LIQUIDACION!C14")
        total(20, "Parte proporcional municipal del contrato (con IVA)", "=ROUND(G17*1.12*LIQUIDACION!C15,2)")
        ws.merge_cells("A22:N22")
        ws["A22"] = ("Nota (modalidad B): lo que se compara con el aporte municipal es el financiamiento TOTAL "
                     "del proyecto; las sumas de arriba son del contrato completo.")
        ws["A22"].alignment = Alignment(wrap_text=True)
    ws.freeze_panes = "D6"


# ---------------------------------------------------------------------- LINEA DE TIEMPO
def _linea(wb, nro, docs, alias, ficha):
    h = _Hoja(wb.create_sheet("LINEA_TIEMPO"), {"A": 5, "B": 12, "C": 46, "D": 28, "E": 18, "F": 20,
                                                "G": 14, "H": 22, "I": 56, "J": 34})
    h.titulo(f"LÍNEA DE TIEMPO Y FLUJO DE RECURSOS - CONVENIO {nro}", [
        "Borrador automático por fecha de cada documento. Movimientos (+/-) en USD: completar con "
        "transferencias y pagos. La columna H avisa si una fecha está fuera de orden."])
    h.encabezado(4, ["#", "Fecha", "Evento", "Proceso / contrato", "Movimiento (USD)", "Saldo acumulado (USD)",
                     "Tipo de dato", "Control de orden", "Observación", "Fuente / ID evidencia"])
    eventos = []
    for d in docs:
        if d.detalle == COPIA or not d.fecha:
            continue
        try:
            f = _dt.date.fromisoformat(d.fecha)
        except ValueError:
            continue
        proc = next((c for c in d.codigos if _PROCESO.fullmatch(c) or _CONTRATO.fullmatch(c)), None)
        eventos.append((f, d.titulo(), proc, f"{d.id} · {d.pdf} p.{d.pags}"))
    eventos.sort(key=lambda e: e[0])
    for k, (f, texto, proc, fte) in enumerate(eventos):
        r = 5 + k
        h.fila(r, [k + 1, f, texto, proc or "-", 0, "=E5" if k == 0 else f"=F{r - 1}+E{r}", "Registrado",
                   None if k == 0 else f'=IF(B{r}>=B{r - 1},"OK","REVISAR: fuera de orden")', None, fte],
               amarillas=(2,), formato={5: USD, 6: USD})
    fin = 5 + max(len(eventos), 1) + 40
    h.ws.conditional_formatting.add(f"H5:H{fin}", FormulaRule(
        formula=['LEFT(H5,7)="REVISAR"'], fill=PatternFill("solid", fgColor="FFC7CE")))
    h.ws.freeze_panes = "A5"


# ---------------------------------------------------------------------- OBSERVACIONES
def _observaciones(wb, nro, checklist, modalidad, ficha):
    h = _Hoja(wb.create_sheet("OBSERVACIONES"), {"A": 7, "B": 16, "C": 70, "D": 18, "E": 28, "F": 11,
                                                 "G": 12, "H": 44, "I": 30})
    h.titulo(f"OBSERVACIONES - CONVENIO {nro}", [
        "Borrador automático: solo avisos de documentos clave no hallados en la carpeta. Las observaciones "
        "de fondo (saldos, plazos, montos) se registran al revisar con Claude."])
    h.encabezado(5, ["ID", "Tipo", "Observación", "Monto involucrado (USD)", "Fuente", "Gravedad", "Estado",
                     "Acción requerida", "¿Afecta las cuentas del cierre?"])
    por_id = {c["id"]: c for c in checklist}
    avisos = [
        ("A06", "Legal", "No se halló el convenio firmado en la carpeta escaneada.", "Alta",
         "Conseguir el convenio con sus cláusulas y anexos."),
        ("A04", "Financiera", "No se halló la certificación presupuestaria en la carpeta.", "Media",
         "Pedir a la Dirección Financiera."),
        ("A08", "Legal", "No se halló la resolución del Concejo que aprueba el convenio.", "Media",
         "Pedir a Secretaría General."),
        ("A11", "Técnica", "No se halló acta de entrega-recepción DEFINITIVA de las obras (puede haber solo "
                           "provisional).", "Alta", "Verificar en el expediente y pedir el acta definitiva."),
        ("A13", "Financiera", "No se halló el pedido de pago / comprobante de la transferencia.", "Media",
         "Pedir a la Dirección Financiera los comprobantes de egreso."),
    ]
    r, n = 6, 1
    for cid, tipo, texto, grav, accion in avisos:
        c = por_id.get(cid)
        if c and c["estado"] == "Está":
            continue
        if c and c["estado"] == "Solo citado":
            texto = texto.replace("No se halló", "Solo está citado (" + c["corto"].replace("citado en ", "") +
                                  "), no se halló")
        h.fila(r, [f"O{n:02d}", tipo, texto + " (revisión automática)", None, f"Checklist {cid}", grav,
                   "Abierta", accion, "No – informativa"], amarillas=(3,))
        r, n = r + 1, n + 1
    if modalidad == MODALIDAD_B:
        h.fila(r, [f"O{n:02d}", "Administrativa", "Modalidad B (ejecuta el GPI): comprobar que en la FICHA la "
                   "contraparte sea el GPI y no el GAD Parroquial, y comparar lo ejecutado con el financiamiento "
                   "TOTAL del proyecto (revisión automática).", None, "Modalidad detectada", "Media", "Abierta",
                   "Confirmar la modalidad con el convenio.", "Sí – cambia la base de comparación"], amarillas=(3,))
    h.lista("B6:B60", ["Técnica", "Administrativa", "Financiera", "Legal"])
    h.lista("F6:F60", ["Alta", "Media", "Baja"])
    h.lista("G6:G60", ["Abierta", "En gestión", "Subsanada", "Descartada"])
    h.ws.freeze_panes = "A6"


def _sinUso(*_):  # evita avisos de importaciones en algunos editores
    return sinTildes
