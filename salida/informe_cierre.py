"""Informe técnico económico de liquidación y cierre en Word, desde el Excel REGISTRO MAESTRO
(fase 3 del informe de cierre).

Usa la plantilla config/plantillas/informe_cierre.docx (encabezado, pie, estilos y numeración
de los informes de David) y arma las 12 secciones del formato: datos generales, antecedentes,
compromisos, condiciones de ejecución (4.1 y 4.2), plazo, liquidación de plazos, análisis
económico (7.1 a 7.5), avance físico, aspecto técnico (9.1 y 9.2), memoria fotográfica,
aclaraciones y conclusiones, con firmas.

Lo que sale directo del Excel (tablas, cifras, fechas) se escribe tal cual. Lo que necesita
redacción o criterio queda como MARCADOR resaltado en amarillo, numerado [R1], [R2]... con un
borrador cuando hay datos. Al lado se crea <NRO>_PARA_CLAUDE_redaccion.md con solo esos
marcadores y los datos que necesita cada uno: es lo único que hay que mandar a Claude.
"""
from __future__ import annotations

import ast
import datetime as _dt
import re
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from openpyxl import load_workbook

from salida.paquete_cierre import textoMonto
from utilidades.comunes import resolver_ruta

FUENTE = "Century Gothic"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]
_NUMEROS = {"un": 1, "uno": 1, "una": 1, "dos": 2, "tres": 3, "cuatro": 4, "cinco": 5, "seis": 6,
            "siete": 7, "ocho": 8, "nueve": 9, "diez": 10, "once": 11, "doce": 12, "dieciocho": 18,
            "veinticuatro": 24, "treinta": 30, "sesenta": 60, "noventa": 90, "ciento ochenta": 180,
            "trescientos sesenta y cinco": 365}
# ====================================================================== utilidades
def fechaLarga(f) -> str:
    if not isinstance(f, (_dt.date, _dt.datetime)):
        return str(f or "")
    return f"{f.day} de {MESES[f.month - 1]} de {f.year}"


def fechaCorta(f) -> str:
    if isinstance(f, (_dt.date, _dt.datetime)):
        return f"{f.day:02d}/{f.month:02d}/{f.year}"
    return str(f or "")


def usd(v) -> str:
    return textoMonto(float(v)) if isinstance(v, (int, float)) else ""


def porcentaje(v) -> str:
    return f"{v * 100:.2f} %".replace(".", ",") if isinstance(v, (int, float)) else ""


def sumarMeses(f: _dt.date, meses: int) -> _dt.date:
    m = f.month - 1 + meses
    anio, mes = f.year + m // 12, m % 12 + 1
    dias = [31, 29 if anio % 4 == 0 and (anio % 100 or anio % 400 == 0) else 28, 31, 30, 31, 30, 31,
            31, 30, 31, 30, 31][mes - 1]
    return _dt.date(anio, mes, min(f.day, dias))


def finDePlazo(plazo: str, suscripcion, transferencia) -> tuple[_dt.date | None, str]:
    """'8 meses desde la suscripcion' -> fecha; tambien dias y años. Devuelve (fecha, base)."""
    if not plazo:
        return None, ""
    t = plazo.lower()
    m = re.search(r"(\d{1,3}|" + "|".join(sorted(_NUMEROS, key=len, reverse=True)) + r")\s*(?:\(\d+\)\s*)?"
                  r"(d[ií]as|mes(?:es)?|años?)", t)
    if not m:
        return None, ""
    n = int(m.group(1)) if m.group(1).isdigit() else _NUMEROS[m.group(1)]
    base_txt = "transferencia" if re.search(r"transferencia|acreditaci|desembolso", t) else "suscripción"
    base = transferencia if base_txt == "transferencia" and transferencia else suscripcion
    if not isinstance(base, (_dt.date, _dt.datetime)):
        return None, base_txt
    base = base.date() if isinstance(base, _dt.datetime) else base
    unidad = m.group(2)
    if unidad.startswith("d"):
        return base + _dt.timedelta(days=n), base_txt
    if unidad.startswith("mes"):
        return sumarMeses(base, n), base_txt
    return sumarMeses(base, 12 * n), base_txt


def _texto(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (_dt.date, _dt.datetime)):
        return fechaCorta(v)
    if isinstance(v, float):
        return usd(v)
    return str(v).strip()


# ====================================================================== formulas
class Evaluador:
    """Calcula las formulas sencillas del maestro (sumas, restas, SUM, ROUND, IF, MAX, MIN) cuando
    el Excel no trae el valor guardado (p. ej. si lo escribio un programa y no se abrio en Excel)."""
    _REF = re.compile(r"(?:'([^']+)'|([A-Za-z_][\w.]*))?!?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")

    def __init__(self, wb_formulas, wb_valores):
        self.f, self.v, self.memo = wb_formulas, wb_valores, {}

    def valor(self, hoja: str, celda: str):
        clave = (hoja, celda)
        if clave in self.memo:
            return self.memo[clave]
        self.memo[clave] = None          # evita ciclos
        v = self.v[hoja][celda].value
        if v is None:
            f = self.f[hoja][celda].value
            if isinstance(f, str) and f.startswith("="):
                try:
                    v = self._evaluar(f[1:], hoja)
                except Exception:
                    v = None
        self.memo[clave] = v
        return v

    def _rango(self, hoja, c1, f1, c2, f2):
        from openpyxl.utils import column_index_from_string, get_column_letter
        a, b = column_index_from_string(c1), column_index_from_string(c2)
        return [self.valor(hoja, f"{get_column_letter(c)}{r}") for c in range(a, b + 1)
                for r in range(int(f1), int(f2) + 1)]

    def _evaluar(self, formula: str, hoja: str):
        refs: list = []

        def ref(m):
            h = m.group(1) or m.group(2) or hoja
            if m.group(2) and m.group(2).upper() in ("SUM", "ROUND", "IF", "MAX", "MIN", "ABS", "IFERROR"):
                return m.group(0)
            if h not in self.v.sheetnames:
                raise ValueError(h)
            if m.group(5):
                refs.append(self._rango(h, m.group(3), m.group(4), m.group(5), m.group(6)))
            else:
                refs.append(self.valor(h, f"{m.group(3)}{m.group(4)}"))
            return f"_r[{len(refs) - 1}]"

        if re.search(r'[&"]', formula.replace('"Sí"', "").replace('"No"', "")):
            raise ValueError("texto")
        expr = re.sub(r"(?:'[^']+'|[A-Za-z_][\w.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|"
                      r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", lambda m: ref(self._REF.fullmatch(m.group(0))), formula)
        expr = expr.replace("<>", "!=").replace("^", "**")
        expr = re.sub(r"(?<![<>!=])=(?!=)", "==", expr)

        def num(x):
            return 0 if x in (None, "") else x

        def _sum(*xs):
            t = 0
            for x in xs:
                t += sum(num(y) for y in x if isinstance(y, (int, float))) if isinstance(x, list) else num(x)
            return t
        entorno = {"_r": refs, "SUM": _sum, "ROUND": lambda x, n=0: round(num(x), int(n)),
                   "IF": lambda c, a=0, b=0: a if c else b, "MAX": lambda *x: max(num(y) for y in x),
                   "MIN": lambda *x: min(num(y) for y in x), "ABS": lambda x: abs(num(x)),
                   "IFERROR": lambda a, b=None: b if a != a else a,     # a != a: es NaN (error)
                   "_div": lambda a, b: num(a) / num(b) if num(b) else float("nan")}
        refs[:] = [num(x) if not isinstance(x, (list, str)) else x for x in refs]
        # las divisiones pasan por _div: un /0 da NaN en vez de cortar todo (IF e IFERROR lo manejan)
        arbol = ast.parse(expr, mode="eval")

        class _Div(ast.NodeTransformer):
            def visit_BinOp(self, n):
                self.generic_visit(n)
                if isinstance(n.op, ast.Div):
                    return ast.copy_location(ast.Call(ast.Name("_div", ast.Load()), [n.left, n.right], []), n)
                return n
        arbol = ast.fix_missing_locations(_Div().visit(arbol))
        v = eval(compile(arbol, "<formula>", "eval"), {"__builtins__": {}}, entorno)  # noqa: S307
        return None if isinstance(v, float) and v != v else v


# ====================================================================== lectura del Excel
def leerMaestro(ruta: str | Path) -> dict:
    """Lee el Excel maestro por los TITULOS de sus filas (no por posiciones fijas), asi sirve
    con los maestros hechos a mano y con el borrador del programa."""
    wb = load_workbook(ruta, data_only=True)
    ev = Evaluador(load_workbook(ruta), wb)
    m: dict = {"ruta": Path(ruta)}

    f = wb["FICHA"]
    ficha, transf = {}, []
    en_transf = False
    for r in range(1, f.max_row + 1):
        a = f.cell(r, 1).value
        if not isinstance(a, str):
            continue
        al = a.lower()
        if al.startswith("transferencias recibidas"):
            en_transf = True
            continue
        if en_transf:
            if al == "concepto":
                continue
            if al.startswith("total transferido") or al.startswith("resumen"):
                en_transf = False
                continue
            monto, fecha, fte = f.cell(r, 2).value, f.cell(r, 3).value, f.cell(r, 4).value
            if isinstance(monto, (int, float)) and monto > 0:
                transf.append({"concepto": a, "monto": float(monto), "fecha": fecha, "fuente": fte or ""})
            continue
        if 6 <= r <= 20:
            ficha[al] = ev.valor("FICHA", f"B{r}")
    m["ficha"] = ficha
    m["transferencias"] = transf
    m["titulo_ficha"] = " ".join(str(f.cell(r, 1).value or "") for r in (1, 2, 3))

    def campo(*claves):
        for k, v in ficha.items():
            if all(c in k for c in claves):
                return v
        return None

    m["convenio"] = _texto(campo("nro", "convenio")) or re.sub(r".*CONVENIO\s+", "", str(f["A1"].value or ""))
    m["beneficiario"] = _texto(campo("beneficiario"))
    m["objeto"] = _texto(campo("objeto"))
    m["suscripcion"] = campo("fecha de suscrip")
    m["plazo"] = _texto(campo("plazo"))
    m["monto"] = campo("monto del convenio")
    m["mod1"] = _texto(campo("modificatorio 1"))
    m["mod2"] = _texto(campo("modificatorio 2"))
    m["certificacion"] = _texto(campo("certificaci"))
    m["memorando"] = _texto(campo("memorando"))
    m["administrador"] = _texto(campo("administrador del convenio"))
    m["periodo"] = _texto(campo("periodo"))

    liq = wb["LIQUIDACION"]
    filas = []
    for r in range(4, liq.max_row + 1):
        b = liq.cell(r, 2).value
        if isinstance(b, str):
            filas.append({"n": liq.cell(r, 1).value, "concepto": b, "valor": ev.valor("LIQUIDACION", f"C{r}"),
                          "comentario": liq.cell(r, 4).value})
    m["liquidacion"] = filas
    texto_liq = " ".join(str(liq.cell(r, 1).value or "") for r in (1, 2))
    m["modalidad"] = "B" if ("GPI" in m["convenio"].upper() or "modalidad b" in texto_liq.lower()
                             or "modalidad b" in m["titulo_ficha"].lower()) else "A"

    def tabla(hoja, patron, columnas, fila_ini=6):
        if hoja not in wb.sheetnames:
            return []
        ws, salida = wb[hoja], []
        for r in range(fila_ini, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if isinstance(a, str) and re.fullmatch(patron, a.strip()):
                salida.append({c: ev.valor(hoja, f"{chr(65 + i)}{r}") for i, c in enumerate(columnas)})
        return salida

    m["procesos"] = tabla("PROCESOS_OBRAS", r"P\d+", ["id", "codigo", "fecha", "objeto", "estado_sercop",
                                                       "contrato", "referencial", "ejecutado", "dif", "anticipo",
                                                       "acta_def", "contratista", "estado_fisico", "obs"])
    m["visitas"] = tabla("VISITAS", r"V\d+", ["id", "estado", "fecha", "lugar", "personas", "objetivo",
                                              "obras", "docs", "pv", "hallazgos", "obs", "fotos", "siguiente"])
    m["observaciones"] = tabla("OBSERVACIONES", r"O\d+", ["id", "tipo", "texto", "monto", "fuente", "gravedad",
                                                          "estado", "accion", "afecta"])
    m["inventario"] = tabla("INVENTARIO_DOCS", r"[AB]\d+", ["id", "origen", "documento", "en_checklist",
                                                             "estado", "obs", "pedir", "llevar", "fecha", "ubic"])
    lt = wb["LINEA_TIEMPO"]
    eventos = []
    for r in range(5, lt.max_row + 1):
        fecha, ev = lt.cell(r, 2).value, lt.cell(r, 3).value
        if isinstance(fecha, (_dt.date, _dt.datetime)) and ev:
            eventos.append({"fecha": fecha, "evento": str(ev), "proceso": lt.cell(r, 4).value,
                            "mov": lt.cell(r, 5).value, "obs": lt.cell(r, 9).value, "fuente": lt.cell(r, 10).value})
    m["linea"] = eventos
    return m


def buscarLiq(m: dict, *patrones: str):
    for f in m["liquidacion"]:
        if all(re.search(p, f["concepto"], re.IGNORECASE) for p in patrones):
            return f["valor"]
    return None


# ====================================================================== escritura Word
class _Informe:
    def __init__(self, plantilla: Path, convenio: str):
        self.doc = docx.Document(str(plantilla))
        self.cuerpo = self.doc.element.body
        self.sect = self.cuerpo.find(qn("w:sectPr"))
        self.marcadores: list[dict] = []
        for sec in self.doc.sections:
            for p in sec.header.paragraphs:
                for run in p.runs:
                    if "{{CONVENIO}}" in run.text:
                        run.text = run.text.replace("{{CONVENIO}}", convenio)

    # --- bloques
    def _p(self, estilo: str | None = None, alinear=WD_ALIGN_PARAGRAPH.JUSTIFY, despues: int = 120):
        p = self.doc.add_paragraph(style=estilo)
        p.alignment = alinear
        p.paragraph_format.space_after = Pt(despues / 20)
        return p

    def _run(self, p, texto: str, tam: float = 9, negrita: bool = False, marcador: bool = False):
        r = p.add_run(texto)
        r.font.name = FUENTE
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:hAnsi"), FUENTE)
        r.font.size = Pt(tam)
        r.bold = negrita or None
        if marcador:
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            r.bold = True
        return r

    def marcador(self, p, seccion: str, instruccion: str, borrador: str = "", contexto: str = "",
                 tam: float = 9):
        n = len(self.marcadores) + 1
        self.marcadores.append({"n": n, "seccion": seccion, "instruccion": instruccion,
                                "borrador": borrador, "contexto": contexto})
        self._run(p, f"[R{n} – {instruccion}]", tam, marcador=True)
        if borrador:
            self._run(p, " " + borrador, tam)
        return n

    def titulo(self, texto: str, centro: bool = True, negrita: bool = True):
        p = self._p("Heading 1", WD_ALIGN_PARAGRAPH.CENTER if centro else WD_ALIGN_PARAGRAPH.JUSTIFY, 0)
        self._run(p, texto, 11, negrita)
        return p

    def seccion(self, texto: str):
        p = self._p("Heading 2", WD_ALIGN_PARAGRAPH.LEFT)
        num = p._p.get_or_add_pPr().get_or_add_numPr()
        num.get_or_add_ilvl().val = 0
        num.get_or_add_numId().val = 1
        self._run(p, texto, 10, True)

    def subseccion(self, texto: str):
        p = self._p("Heading 2", WD_ALIGN_PARAGRAPH.LEFT)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.left_indent = Pt(18)
        self._run(p, texto, 10, True)

    def parrafo(self, texto: str = "", negrita: bool = False, sangria: bool = True):
        p = self._p()
        if sangria:
            p.paragraph_format.left_indent = Pt(18)
        if texto:
            self._run(p, texto, 9, negrita)
        return p

    def numerado(self, numero: str, texto: str = ""):
        p = self._p()
        p.paragraph_format.left_indent = Pt(54)
        p.paragraph_format.first_line_indent = Pt(-36)
        self._run(p, numero, 9, True)
        self._run(p, "\t" + texto, 9)
        return p

    def _nuevaLista(self, letras: bool) -> int:
        """Cada lista de letras empieza en a.: num nuevo sobre la misma definicion."""
        if not letras:
            return 32
        numbering = self.doc.part.numbering_part.element
        nums = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
        nuevo = max(nums) + 1
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), str(nuevo))
        abst = OxmlElement("w:abstractNumId")
        abst.set(qn("w:val"), "18")
        num.append(abst)
        ov = OxmlElement("w:lvlOverride")
        ov.set(qn("w:ilvl"), "0")
        st = OxmlElement("w:startOverride")
        st.set(qn("w:val"), "1")
        ov.append(st)
        num.append(ov)
        numbering.append(num)
        return nuevo

    def lista(self, items: list, letras: bool = True, nivel: int = 0):
        num_id = self._nuevaLista(letras)
        salida = []
        for it in items:
            p = self._p("List Paragraph")
            pr = p._p.get_or_add_pPr().get_or_add_numPr()
            pr.get_or_add_ilvl().val = nivel
            pr.get_or_add_numId().val = num_id
            p.paragraph_format.left_indent = Pt(54 + 18 * nivel)
            if callable(it):
                it(p)
            else:
                self._run(p, str(it), 9)
            salida.append(p)
        return salida

    def tabla(self, encabezado: list[str] | None, filas: list[list], anchos: list[int],
              totales: int = 0, primera_col_titulo: bool = False):
        cols = len(anchos)
        t = self.doc.add_table(rows=0, cols=cols)
        try:
            t.style = self.doc.styles["Plain Table 1"]
        except KeyError:
            t.style = "Table Grid"
        tblPr = t._tbl.tblPr
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "center")
        tblPr.append(jc)
        t.autofit = False
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblPr.append(layout)
        for col, ancho in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), anchos):
            col.set(qn("w:w"), str(ancho))
        todas = ([encabezado] if encabezado else []) + filas
        for i, fila in enumerate(todas):
            celdas = t.add_row().cells
            es_enc = encabezado is not None and i == 0
            es_total = i >= len(todas) - totales
            for c in range(cols):
                celda = celdas[c]
                celda.width = Pt(anchos[c] / 20)
                celda._tc.get_or_add_tcPr().get_or_add_tcW().set(qn("w:type"), "dxa")
                celda._tc.get_or_add_tcPr().get_or_add_tcW().set(qn("w:w"), str(anchos[c]))
                valor = fila[c] if c < len(fila) else ""
                p = celda.paragraphs[0]
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                if es_enc:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    self._sombra(celda, "D9E2F3")
                elif isinstance(valor, str) and re.fullmatch(r"(USD )?-?[\d.]+,\d\d( %)?", valor):
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                if es_total and not es_enc:
                    self._sombra(celda, "F2F2F2")
                if callable(valor):
                    valor(p)
                else:
                    self._run(p, _texto(valor), 8, negrita=es_total or (primera_col_titulo and c == 0 and not es_enc))
            if es_enc:
                trPr = t.rows[i]._tr.get_or_add_trPr()
                trPr.append(OxmlElement("w:tblHeader"))
        for i, fila in enumerate(t.rows):
            fila._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        # fusionar la etiqueta de las filas de total (TOTAL ... en las primeras columnas)
        for i in range(len(todas) - totales, len(todas)):
            if totales and cols > 2:
                fila = t.rows[i].cells
                vacias = [c for c in range(1, cols) if not _texto(todas[i][c] if c < len(todas[i]) else "")]
                hasta = 0
                for c in range(1, cols):
                    if c in vacias and c == hasta + 1:
                        hasta = c
                    else:
                        break
                if hasta:
                    fila[0].merge(fila[hasta])
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    @staticmethod
    def _sombra(celda, color: str):
        tcPr = celda._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), color)
        tcPr.append(shd)

    def nota(self, texto: str):
        p = self.parrafo()
        self._run(p, "Nota: ", 8, True)
        self._run(p, texto, 8)
        return p

    def guardar(self, ruta: Path):
        # el sectPr (encabezado, pie, margenes) debe quedar al final del cuerpo
        if self.sect is not None:
            self.cuerpo.remove(self.sect)
            self.cuerpo.append(self.sect)
        self.doc.save(str(ruta))


# ====================================================================== armado
def generarInforme(ruta_excel: str | Path, destino: str | Path | None = None,
                   plantilla: str | Path | None = None, elaborado_por: list[str] | None = None,
                   hoy: _dt.date | None = None) -> dict:
    m = leerMaestro(ruta_excel)
    hoy = hoy or _dt.date.today()
    nro = m["convenio"] or "SIN-NUMERO"
    plantilla = Path(plantilla) if plantilla else resolver_ruta("config/plantillas/informe_cierre.docx")
    from salida.maestro_cierre import recordarGenerado, rutaLibre
    # nunca pisa un informe que el usuario ya edito: crea _borrador_2, _3...
    destino = Path(destino) if destino else rutaLibre(Path(ruta_excel).parent, nro,
                                                      "INFORME_TECNICO_ECONOMICO_borrador", ".docx")
    w = _Informe(plantilla, nro)
    b = m["modalidad"] == "B"
    benef = m["beneficiario"] or "el GAD Parroquial"
    transf = m["transferencias"]
    total_transf = sum(t["monto"] for t in transf) or (m["monto"] if isinstance(m["monto"], (int, float)) else 0)
    sus = m["suscripcion"]

    # ---------------------------------------------------------------- titulo
    w.titulo("INFORME TÉCNICO ECONÓMICO DE LIQUIDACIÓN Y CIERRE DEL CONVENIO DE " +
             ("COOPERACIÓN INTERINSTITUCIONAL Y TRANSFERENCIA DE RECURSOS ECONÓMICOS" if b
              else "TRANSFERENCIA DE RECURSOS ECONÓMICOS"))
    w.titulo(f"CONVENIO NRO. {nro}")
    p = w.titulo("", centro=False, negrita=False)
    if m["objeto"]:
        w._run(p, "OBJETO: " + m["objeto"].upper(), 11)
    else:
        w._run(p, "OBJETO: ", 11)
        w.marcador(p, "Título", "objeto del convenio (FICHA vacía)", tam=11)

    # ---------------------------------------------------------------- 1 datos generales
    w.seccion("DATOS GENERALES:")
    fin_original, base_plazo = finDePlazo(m["plazo"], sus, transf[0]["fecha"] if transf else None)
    ampl = "; ".join(x for x in (m["mod1"], m["mod2"]) if x and not x.lower().startswith("no consta"))
    visitas = [v for v in m["visitas"] if str(v.get("estado") or "").lower() == "realizada"]
    falta = "[COMPLETAR]"
    filas = [
        ["Nro. de Convenio:", nro],
        ["Objeto del Convenio:", m["objeto"] or falta],
        ["Beneficiario / ejecutor:", benef],
        ["Fecha de suscripción del Convenio:", fechaCorta(sus) or falta],
        ["Plazo de ejecución:", m["plazo"] or falta],
        ["Fecha de transferencia efectiva (1er desembolso):",
         fechaCorta(transf[0]["fecha"]) if transf else falta],
        ["Fin del plazo original:", (fechaCorta(fin_original) + f" (calculado desde la {base_plazo})")
         if fin_original else falta],
        ["Ampliaciones de plazo:", ampl or "No constan convenios modificatorios en el registro maestro"],
        ["Fin del plazo vigente:", falta],
        ["Tipo de ejecución:", "Transferencia de recursos; ejecución del GPI mediante contratación pública" if b
         else "Transferencia de recursos; ejecución del GAD Parroquial mediante contratación pública"],
        ["Monto del Convenio:", f"USD {usd(m['monto'])}" if isinstance(m["monto"], (int, float)) else falta],
        ["Administrador del Convenio:", m["administrador"] or falta],
        ["Certificación Presupuestaria:", m["certificacion"] or falta],
        ["Resolución de Concejo:", _resolucion(m) or falta],
        ["Lugar de ejecución del convenio:", falta],
        ["Visitas técnicas:", "; ".join(fechaCorta(v["fecha"]) for v in visitas) or "No registradas"],
        ["Estado de ejecución:", falta],
    ]
    w.tabla(None, filas, [3300, 5200], primera_col_titulo=True)

    # ---------------------------------------------------------------- 2 antecedentes
    w.seccion("ANTECEDENTES:")
    p = w.parrafo(f"El Informe Técnico Económico de Liquidación y Cierre del Convenio Nro. {nro} se elabora "
                  "con la documentación del expediente y las visitas técnicas realizadas. ")
    w.marcador(p, "2. Antecedentes (introducción)",
               "confirmar en calidad de qué se suscribe el informe (administrador / técnico)")
    if m["linea"]:
        for k, e in enumerate(m["linea"], start=1):
            borrador = f"El {fechaLarga(e['fecha'])}: {e['evento']}"
            if e.get("obs"):
                borrador += f". {e['obs']}"
            p = w.numerado(f"2.{k}.", "")
            w._run(p, borrador.rstrip(".") + ".", 9)
        p = w.parrafo()
        w.marcador(p, "2. Antecedentes", "redactar los antecedentes 2.1 a 2.N en prosa a partir de la línea "
                   "de tiempo de arriba (reemplaza los numerales)",
                   contexto="\n".join(f"- {fechaCorta(e['fecha'])}: {e['evento']}"
                                      + (f" ({e['obs']})" if e.get("obs") else "")
                                      + (f" [fuente: {e['fuente']}]" if e.get("fuente") else "")
                                      for e in m["linea"]))
    else:
        w.marcador(w.parrafo(), "2. Antecedentes", "LINEA_TIEMPO vacía: redactar antecedentes")

    # ---------------------------------------------------------------- 3 compromiso
    w.seccion("COMPROMISO DE LAS PARTES:")
    w.parrafo("CLÁUSULA TERCERA. - COMPROMISO DE LAS PARTES:", negrita=True)
    w.marcador(w.parrafo(), "3. Compromiso de las partes",
               "pegar el texto de la cláusula de compromisos del convenio (literal)",
               contexto="Copiar del convenio firmado (paquete de lectura o PDF).")

    # ---------------------------------------------------------------- 4 condiciones
    w.seccion("CONDICIONES GENERALES DE EJECUCIÓN:")
    if transf:
        texto = (f"El Gobierno Autónomo Descentralizado Municipal San Miguel de Ibarra transfirió USD "
                 f"{usd(total_transf)} a {benef} en {len(transf)} desembolso{'s' if len(transf) > 1 else ''} ("
                 + "; ".join(f"{fechaCorta(t['fecha'])}: USD {usd(t['monto'])}" for t in transf) + "). ")
    else:
        texto = ""
    p = w.parrafo(texto)
    w.marcador(p, "4. Condiciones generales", "completar cómo se ejecutó (contratación, obras, recepción)",
               contexto=_resumenProcesos(m))
    w.subseccion("4.1. TABLA GENERAL DE EJECUCIÓN")
    filas, tc, te = [], 0.0, 0.0
    for pr in m["procesos"]:
        nombre = " / ".join(x for x in (_texto(pr["codigo"]), f"Contrato {_texto(pr['contrato'])}"
                                        if pr.get("contrato") else "") if x)
        estado = {"Sí": "Acta definitiva", "No": "Sin acta definitiva", "Sin documentación": "Sin documentación"}.get(
            _texto(pr["acta_def"]), _texto(pr["acta_def"]) or "")
        filas.append([nombre, _texto(pr["objeto"]), _texto(pr["contratista"]), usd(pr["referencial"]),
                      usd(pr["ejecutado"]), estado])
        tc += pr["referencial"] if isinstance(pr["referencial"], (int, float)) else 0
        te += pr["ejecutado"] if isinstance(pr["ejecutado"], (int, float)) else 0
    if filas:
        filas.append(["TOTAL OBRAS", "", "", usd(tc), usd(te), ""])
    else:
        filas = [[falta, "", "", "", "", ""]]
    w.tabla(["PROCESO / CONTRATO", "COMUNIDADES", "CONTRATISTA", "MONTO CONTRATADO (sin IVA)",
             "MONTO EJECUTADO (sin IVA)", "ESTADO"], filas, [1900, 1500, 1400, 1200, 1200, 1300],
            totales=1 if m["procesos"] else 0)
    w.nota("Montos tomados de la hoja PROCESOS_OBRAS del registro maestro.")
    w.subseccion("4.2. OBRAS PRIORIZADAS VS. EJECUTADAS")
    w.tabla(["COMUNIDAD", "PRIORIDAD", "SITUACIÓN"], [[falta, "", ""]], [2400, 3400, 2700])
    w.marcador(w.parrafo(), "4.2. Obras priorizadas", "llenar con el formato de inversión / actas de priorización")

    # ---------------------------------------------------------------- 5 plazo
    w.seccion("PLAZO DE VIGENCIA")
    w.parrafo("CLÁUSULA CUARTA. - PLAZO:", negrita=True)
    w.marcador(w.parrafo(), "5. Plazo de vigencia", "pegar el texto de la cláusula de plazo del convenio (literal)")
    texto = f"Plazo según el registro maestro: {m['plazo']}." if m["plazo"] else ""
    if ampl:
        texto += f" Ampliaciones: {ampl}."
    if texto:
        w.parrafo(texto.strip())

    # ---------------------------------------------------------------- 6 liquidacion de plazos
    w.seccion("LIQUIDACIÓN DE PLAZOS")
    filas = [["Fecha de suscripción del Convenio", fechaCorta(sus), ""]]
    if transf:
        filas.append(["Transferencia del primer desembolso" if len(transf) > 1 else "Transferencia única",
                      fechaCorta(transf[0]["fecha"]), ""])
    if fin_original:
        base = transf[0]["fecha"] if base_plazo == "transferencia" and transf else sus
        filas.append([f"Plazo original del Convenio ({m['plazo'][:40]})", fechaCorta(base), fechaCorta(fin_original)])
    for k, mod in enumerate((m["mod1"], m["mod2"]), start=1):
        if mod and not mod.lower().startswith("no consta"):
            filas.append([f"Ampliación – Modificatorio {k}", mod[:60], ""])
    for e in m["linea"]:
        if re.search(r"(?i)recepci[oó]n|contrato|acta de fiel|terminaci", e["evento"]):
            filas.append([e["evento"][:90], fechaCorta(e["fecha"]), ""])
    filas.append(["Tipo de ejecución", "Contratación pública del GPI" if b else
                  "Contratación pública del GAD Parroquial", ""])
    w.tabla(["DESCRIPCIÓN", "DESDE", "HASTA"], filas, [4900, 1800, 1800])
    w.marcador(w.parrafo(), "6. Liquidación de plazos", "revisar la tabla y escribir si las obras se "
               "recibieron dentro del plazo (nota)")

    # ---------------------------------------------------------------- 7 analisis economico
    w.seccion("ANÁLISIS ECONÓMICO")
    w.subseccion("7.1. REPORTE DE TRANSFERENCIAS")
    nombres = ["Primer desembolso", "Segundo desembolso", "Tercer desembolso"]
    filas = []
    for k, t in enumerate(transf):
        nombre = "Desembolso único (100 %)" if len(transf) == 1 else nombres[min(k, 2)] + (
            f" ({t['monto'] / total_transf * 100:.0f} %)" if total_transf else "")
        filas.append([nombre, _comprobante(t["fuente"]), fechaCorta(t["fecha"]), usd(t["monto"])])
    filas.append(["TOTAL TRANSFERIDO", "", "", usd(total_transf)])
    w.tabla(["DESEMBOLSO", "COMPROBANTE", "FECHA DE TRANSFERENCIA", "MONTO (USD)"], filas,
            [2600, 2500, 1900, 1500], totales=1)

    if b:
        _economicoB(w, m, total_transf, falta)
    else:
        _economicoA(w, m, total_transf, falta)

    # ---------------------------------------------------------------- 9 aspecto tecnico
    w.seccion("ASPECTO TÉCNICO Y AVANCE DE LA OBRA")
    w.subseccion("9.1. ACTIVIDADES RELEVANTES DE EJECUCIÓN DE " + ("LA OBRA" if len(m["procesos"]) == 1
                                                                 else "LAS OBRAS") + " Y CUMPLIMIENTO DEL CONVENIO")
    if m["procesos"]:
        items = []
        for pr in m["procesos"]:
            texto = " – ".join(x for x in (f"Contrato {_texto(pr['contrato'])}" if pr.get("contrato") else
                                           _texto(pr["codigo"]), _texto(pr["objeto"])) if x)
            if pr.get("contratista"):
                texto += f". Contratista: {_texto(pr['contratista'])}"
            items.append(texto)
        w.lista(items, letras=False)
    w.marcador(w.parrafo(), "9.1. Actividades relevantes", "detallar los frentes y rubros relevantes de cada obra",
               contexto=_resumenProcesos(m))
    w.subseccion("9.2. RESULTADOS DE LAS VISITAS TÉCNICAS" if visitas else "9.2. RESULTADOS DE LA REVISIÓN DOCUMENTAL")
    hallazgos = [f"Visita del {fechaCorta(v['fecha'])}: {_texto(v['hallazgos'])}" for v in visitas if v.get("hallazgos")]
    if hallazgos:
        w.lista(hallazgos, letras=False)
    w.marcador(w.parrafo(), "9.2. Resultados", "redactar los resultados de las visitas / revisión documental",
               contexto="\n".join("- " + h for h in hallazgos))

    # ---------------------------------------------------------------- 10 memoria fotografica
    w.seccion("MEMORIA FOTOGRÁFICA")
    w.parrafo("Registro fotográfico de las visitas técnicas y de la inspección en territorio. Cada fotografía "
              "incluye la descripción del elemento y la fecha.")
    for k, pr in enumerate(m["procesos"], start=1):
        w.subseccion(f"10.{k}. " + (f"CONTRATO {_texto(pr['contrato'])}" if pr.get("contrato")
                                    else _texto(pr["codigo"])))
        w.tabla([_texto(pr["objeto"])[:120] or "Obra", ""], [["[FOTO 1]", "[FOTO 2]"], ["Foto 1: ", "Foto 2: "]],
                [4250, 4250])
        p = w.parrafo()
        w._run(p, "Estado observado: ", 9, True)
        if pr.get("estado_fisico"):
            w._run(p, _texto(pr["estado_fisico"]), 9)
        else:
            w._run(p, "[COMPLETAR con la inspección]", 9, marcador=True)

    # ---------------------------------------------------------------- 11 aclaraciones
    w.seccion("ACLARACIONES EXPEDIENTE DE CIERRE DEL CONVENIO")
    w.parrafo("Se dejan las siguientes aclaraciones como constancia, sin que incidan en el monto de "
              "liquidación del convenio:")
    informativas = [o for o in m["observaciones"] if str(o.get("afecta") or "").lower().startswith("no")
                    and str(o.get("estado") or "") != "Descartada"]
    w.marcador(w.parrafo(), "11. Aclaraciones", "redactar las aclaraciones (diferencias de fechas, números o "
               "montos entre documentos) a partir de las observaciones informativas",
               contexto="\n".join(f"- {o['id']}: {_texto(o['texto'])} [fuente: {_texto(o['fuente'])}]"
                                  for o in informativas))

    # ---------------------------------------------------------------- 12 conclusiones
    w.seccion("CONCLUSIONES Y RECOMENDACIONES")
    saldo = buscarLiq(m, r"sin justificar|no justificado") if b else buscarLiq(m, r"saldo no justificado")
    afectan = [o for o in m["observaciones"] if str(o.get("afecta") or "").lower().startswith("sí")
               or str(o.get("afecta") or "").lower().startswith("si")]
    w.marcador(w.parrafo(), "12. Conclusiones y recomendaciones",
               "redactar las conclusiones (plazo, ejecución, gasto justificado, saldo) y las recomendaciones",
               contexto="\n".join(
                   [f"- Transferido: USD {usd(total_transf)}",
                    f"- Saldo a liquidar (LIQUIDACION): USD {usd(saldo)}" if isinstance(saldo, (int, float)) else
                    "- Saldo a liquidar: no calculado en el Excel (abrir y guardar el Excel en Excel para que "
                    "se calculen las fórmulas)"]
                   + [f"- {o['id']} ({_texto(o['gravedad'])}, {_texto(o['estado'])}): {_texto(o['texto'])}"
                      for o in afectan]))
    w.lista(["Como documentación adjunta al cierre del presente convenio se entrega:"], letras=True)
    adjuntos = [_texto(i["documento"]) for i in m["inventario"]
                if str(i.get("estado") or "") == "Existe" and str(i.get("id", "")).startswith("A")]
    if adjuntos:
        w.lista(adjuntos, letras=False, nivel=1)
    if isinstance(saldo, (int, float)) and saldo > 0:
        p = w.parrafo()
        w._run(p, f"En consecuencia, {benef} deberá reintegrar al GAD Municipal de San Miguel de Ibarra el "
                  f"valor de ", 9)
        try:
            from generador_convenios.conv.letras import dolares_en_letras
            w._run(p, f"USD {usd(saldo)} ({dolares_en_letras(saldo)})", 9, True)
        except Exception:     # sin la pieza de letras: se pide escribirlo
            w._run(p, f"USD {usd(saldo)} (", 9, True)
            w.marcador(p, "Conclusiones", "valor en letras")
            w._run(p, ")", 9, True)
        w._run(p, ", conforme al análisis económico del presente informe.", 9)
    p = w.parrafo("Por lo expuesto, y en mi calidad de Administrador del presente convenio, me permito solicitar "
                  "se proceda con el cierre y liquidación del mismo, en base al presente informe.")
    w.parrafo("Particular que comunico para los fines pertinentes.", sangria=False)
    w.parrafo("Atentamente,", sangria=False)
    for _ in range(3):
        w._p(alinear=WD_ALIGN_PARAGRAPH.LEFT, despues=0)
    p = w._p(alinear=WD_ALIGN_PARAGRAPH.LEFT, despues=0)
    w.marcador(p, "Firma", "nombre del administrador del convenio")
    w._run(w._p(alinear=WD_ALIGN_PARAGRAPH.LEFT, despues=0), "DIRECTOR DE PARTICIPACIÓN CIUDADANA Y GOBERNABILIDAD", 9, True)
    w._run(w._p(alinear=WD_ALIGN_PARAGRAPH.LEFT, despues=240), f"ADMINISTRADOR DEL CONVENIO NRO. {nro}", 9, True)
    elab = [x.strip() for x in (elaborado_por or []) if x and x.strip()]
    if elab:
        lineas = [f"Elaborado por: {elab[0]}"] + elab[1:]
    else:
        p = w._p(alinear=WD_ALIGN_PARAGRAPH.RIGHT, despues=0)
        w._run(p, "Elaborado por: ", 7)
        w.marcador(p, "Firma", "nombre, título y cargo de quien elabora", tam=7)
        lineas = []
    for linea in lineas + [f"Fecha de elaboración: {fechaCorta(hoy)}"]:
        w._run(w._p(alinear=WD_ALIGN_PARAGRAPH.RIGHT, despues=0), linea, 7)

    destino.parent.mkdir(parents=True, exist_ok=True)
    w.guardar(destino)
    recordarGenerado(destino)
    md = destino.with_name(re.sub(r'[\\/:*?"<>|]', "-", nro) + "_PARA_CLAUDE_redaccion.md")
    md.write_text(textoRedaccion(m, w.marcadores, destino.name), encoding="utf-8")
    return {"informe": destino, "redaccion": md, "marcadores": len(w.marcadores), "modalidad": m["modalidad"],
            "convenio": nro}


def _economicoA(w: _Informe, m, total_transf, falta):
    w.subseccion("7.2. GASTO JUSTIFICADO POR EL GAD PARROQUIAL")
    filas, st = [], 0.0
    for pr in m["procesos"]:
        v = pr["ejecutado"] if isinstance(pr["ejecutado"], (int, float)) else None
        if v is None:
            continue
        st += v
        iva = round(v * 0.12, 2)
        filas.append([f"{_texto(pr['contrato']) or _texto(pr['codigo'])} ({pr['id']})", "[COMPLETAR]", usd(v), usd(iva),
                      usd(round(v + iva, 2))])
    if filas:
        filas.append(["TOTAL EJECUTADO", "", usd(st), usd(round(st * 0.12, 2)), usd(round(st * 1.12, 2))])
    else:
        filas = [[falta, "", "", "", ""]]
    w.tabla(["CONTRATO", "FACTURAS", "SUBTOTAL", "IVA 12 %", "TOTAL (USD)"], filas, [2300, 2200, 1300, 1200, 1500],
            totales=1 if st else 0)
    w.nota("Subtotales de la hoja PROCESOS_OBRAS (monto según acta / planilla); IVA calculado al 12 %. "
           "Verificar contra las facturas.")
    w.subseccion("7.3. CUADRO COMPARATIVO DE DEVENGACIÓN DE VALORES TRANSFERIDOS")
    gasto = buscarLiq(m, r"total gasto reconocido")
    saldo = buscarLiq(m, r"saldo no justificado")
    pct = buscarLiq(m, r"% del convenio justificado")
    w.tabla(["TOTAL TRANSFERIDO", "GASTO JUSTIFICADO", "VALOR NO JUSTIFICADO", "% JUSTIFICADO"],
            [[f"USD {usd(total_transf)}", f"USD {usd(gasto)}" if gasto is not None else falta,
              f"USD {usd(saldo)}" if saldo is not None else falta, porcentaje(pct) or falta]],
            [2125, 2125, 2125, 2125])
    w.marcador(w.parrafo(), "7.3. Comparativo", "explicar en un párrafo el gasto justificado y el valor no justificado")
    w.subseccion("7.4. CONCILIACIÓN CON EL SALDO CERTIFICADO POR EL GAD PARROQUIAL")
    w.marcador(w.parrafo(), "7.4. Conciliación", "conciliar con el saldo que certificó el GAD Parroquial (si hay)",
               contexto=_liqTexto(m))
    w.subseccion("7.5. DEVOLUCIÓN DE VALORES NO DEVENGADOS")
    w.parrafo("A la fecha de este informe no consta ninguna devolución de valores por parte del " +
              (m["beneficiario"] or "GAD Parroquial") + ".")
    w.tabla(["CONCEPTO", "MONTO (USD)"],
            [["Total transferido", usd(total_transf)], ["(−) Gasto justificado", usd(gasto)],
             ["(−) Devoluciones registradas", "0,00"],
             ["TOTAL DE VALORES A REINTEGRAR AL GAD-I", usd(saldo) if saldo is not None else falta]],
            [6000, 2500], totales=1)
    w.seccion("AVANCE FÍSICO – PORCENTAJE EJECUTADO VS. PROGRAMADO")
    monto = m["monto"] if isinstance(m["monto"], (int, float)) else total_transf
    filas = [["PROGRAMADO (monto del convenio)", usd(monto), "100,00 %"]]
    if gasto is not None and monto:
        filas += [["EJECUTADO (gasto justificado)", usd(gasto), porcentaje(gasto / monto)],
                  ["NO EJECUTADO", usd(monto - gasto), porcentaje((monto - gasto) / monto)]]
    w.tabla(["ANÁLISIS", "MONTO (USD)", "PORCENTAJE"], filas, [4500, 2000, 2000])


def _economicoB(w: _Informe, m, total_transf, falta):
    w.subseccion("7.2. GASTO JUSTIFICADO POR EL GPI")
    cancelado = buscarLiq(m, r"gasto total del proyecto cancelado")
    w.tabla(["CONCEPTO", "FUENTE", "SUBTOTAL (sin IVA)", "IVA 12 %", "TOTAL (USD)"],
            [["Planillas del contrato", "[COMPLETAR]", "", "", ""],
             ["TOTAL CANCELADO POR EL GPI", "", "", "", usd(cancelado) if cancelado is not None else falta]],
            [2600, 1900, 1400, 1100, 1500], totales=1)
    w.subseccion("7.3. CUADRO COMPARATIVO DE DEVENGACIÓN DEL PROYECTO")
    presupuesto = buscarLiq(m, r"presupuesto total del proyecto")
    sobrante = (presupuesto - cancelado) if isinstance(presupuesto, (int, float)) and isinstance(cancelado, (int, float)) else None
    w.tabla(["PRESUPUESTO DEL PROYECTO (según el GPI)", "CANCELADO POR EL GPI", "SOBRANTE", "% EJECUTADO"],
            [[f"USD {usd(presupuesto)}" if presupuesto is not None else falta,
              f"USD {usd(cancelado)}" if cancelado is not None else falta,
              f"USD {usd(sobrante)}" if sobrante is not None else falta,
              porcentaje(cancelado / presupuesto) if sobrante is not None and presupuesto else falta]],
            [2125, 2125, 2125, 2125])
    w.subseccion("7.4. CONCILIACIÓN CON EL SOBRANTE INFORMADO POR EL GPI Y POR EL GAD PARROQUIAL")
    w.marcador(w.parrafo(), "7.4. Conciliación", "conciliar el sobrante del GPI y del GAD Parroquial",
               contexto=_liqTexto(m))
    w.subseccion("7.5. DEVOLUCIÓN DE VALORES NO DEVENGADOS")
    saldo = buscarLiq(m, r"aporte municipal sin justificar")
    w.tabla(["CONCEPTO", "MONTO (USD)"],
            [["Aporte transferido por el GAD-I al GPI", usd(total_transf)],
             ["(−) Valores reintegrados por el GPI a la fecha", "0,00"],
             ["TOTAL DE VALORES A REINTEGRAR AL GAD-I", usd(saldo) if saldo is not None else falta]],
            [6000, 2500], totales=1)
    w.seccion("AVANCE FÍSICO – PORCENTAJE EJECUTADO VS. PROGRAMADO")
    filas = [["PROGRAMADO (presupuesto del proyecto según el GPI)", usd(presupuesto), "100,00 %"]]
    if sobrante is not None and presupuesto:
        filas += [["EJECUTADO (cancelado por el GPI, con IVA)", usd(cancelado), porcentaje(cancelado / presupuesto)],
                  ["NO EJECUTADO (sobrante del proyecto)", usd(sobrante), porcentaje(sobrante / presupuesto)]]
    w.tabla(["ANÁLISIS", "MONTO (USD)", "PORCENTAJE"], filas, [4500, 2000, 2000])


def _comprobante(fuente: str) -> str:
    m = re.findall(r"\b(CE[- ]?\d{4}[-/]\d{3,5}|SPI\s*\d+)", fuente or "")
    return " / ".join(dict.fromkeys(m)) or (fuente or "")[:40]


def _resolucion(m: dict) -> str:
    """Numero de la resolucion del Concejo si el maestro lo tiene (FICHA o inventario A08)."""
    patron = r"GAD-?MI-\d+-20\d\d-SG"
    textos = [str(v) for k, v in m["ficha"].items() if "resoluci" in k and v]
    textos += [f"{_texto(i.get('documento'))} {_texto(i.get('obs'))} {_texto(i.get('ubic'))}"
               for i in m["inventario"] if i.get("id") == "A08"]
    for t in textos:
        r = re.search(patron, t)
        if r:
            return f"Nro. {r.group(0)}"
    return ""


def _resumenProcesos(m: dict) -> str:
    return "\n".join(f"- {pr['id']}: {_texto(pr['codigo'])} / contrato {_texto(pr['contrato'])}: {_texto(pr['objeto'])}; "
                     f"contratista {_texto(pr['contratista'])}; referencial {usd(pr['referencial'])}; "
                     f"ejecutado {usd(pr['ejecutado'])}; acta definitiva {_texto(pr['acta_def'])}; "
                     f"{_texto(pr['obs'])}" for pr in m["procesos"])


def _liqTexto(m: dict) -> str:
    return "\n".join(f"- {_texto(f['n'])} {f['concepto']}: {usd(f['valor']) if isinstance(f['valor'], (int, float)) else _texto(f['valor'])}"
                     + (f" ({_texto(f['comentario'])[:160]})" if f.get("comentario") else "")
                     for f in m["liquidacion"] if f["concepto"])


def textoRedaccion(m: dict, marcadores: list[dict], informe: str) -> str:
    lineas = [f"# Redacción pendiente – informe de cierre del convenio {m['convenio']}",
              f"El Archivador generó «{informe}» desde el Excel maestro. Las tablas y cifras ya están. "
              "Escribe SOLO el texto de cada marcador, con el formato de los informes anteriores "
              "(español formal, fechas dd/mm/aaaa, montos USD 0.000,00). Respuesta: «R1: …», «R2: …». "
              "No inventes datos: si falta algo, dilo.", "",
              " ".join(f"{k}: {str(v).strip().rstrip('.')}." for k, v in [
                  ("Modalidad", m["modalidad"]), ("Beneficiario", m["beneficiario"] or "-"),
                  ("Objeto", m["objeto"] or "-"), ("Suscripción", fechaCorta(m["suscripcion"]) or "-"),
                  ("Plazo", m["plazo"] or "-"), ("Monto", "USD " + (usd(m["monto"]) or "-")),
                  ("Administrador", m["administrador"] or "-")]), ""]
    for mk in marcadores:
        lineas.append(f"## R{mk['n']} – {mk['seccion']}")
        lineas.append(f"Pedido: {mk['instruccion']}.")
        if mk["borrador"]:
            lineas.append(f"Borrador: {mk['borrador']}")
        if mk["contexto"]:
            lineas.append("Datos:")
            lineas.append(mk["contexto"])
        lineas.append("")
    return "\n".join(lineas)

