"""El Excel compensado con el FORMATO del archivador de antes (REGISTRO_DOCUMENTOS_…), tal como lo mandó David el
28/12/2026: títulos en la fila 3 (celeste, Aptos Narrow 10), una pestaña por dependencia y las columnas de siempre.
Se agregan SERIE y SUBSERIE adelante (como él las puso en la pestaña ORD.TERRITORIAL) y ENVIADO POR al final.
Como son ENVIADOS, la primera persona es el DESTINATARIO.

Cargo y entidad: de lo que ya decía el compensado (si alguien lo completó a mano se respeta), del propio documento
(«PARA:» o el saludo del oficio), de los registros viejos que haya junto a las carpetas, y la entidad, del cuadro.
Lo que no se sabe queda en blanco: no se inventa.
"""
from __future__ import annotations

import datetime as dt
import os
import re
from collections import Counter
from pathlib import Path

from piezas import excel

from .cuadro import Cuadro, norm

NOMBRE = "REGISTRO_DOCUMENTOS_ENVIADOS.xlsx"
TODO = "COMPENSADO"
OTROS = "OTROS"
COLUMNAS = [("SERIE DOCUMENTAL", 22.6), ("SUBSERIE DOCUMENTAL", 30.9), ("DESTINATARIO", 23.6), ("CARGO", 23.7),
            ("ENTIDAD", 24.6), ("FECHA EMISION", 16.1), ("NRO DOC", 27.9), ("FECHA RECEPCION", 17.6), ("ASUNTO", 51),
            ("DESCRIPCION ANEXOS", 38), ("DIRECCION", 22.4), ("ENVIADO POR", 23.6)]
FILA_TITULOS = 3
DIRECCION = "GAD MUNICIPAL"
SIN_ANEXOS = "S/A"
VER_EN_SMARTGOB = "REVISAR EN SMARTGOB"      # su lista no dice si tiene anexos: no se puede afirmar «S/A»
# pestaña del formato -> cómo se reconoce en la entidad (o en el cargo, si no hay entidad); manda la primera
PESTANAS = [("PARTICIPACION", r"PARTICIPACION CIUDADANA|GOBERNABILIDAD"),
            ("CONCEJO MUN", r"\bCONCEJO MUNICIPAL|\bCONCEJAL"),
            ("PROYECTOS-ESTRAT", r"PROYECTOS ESTRATEGICOS"),
            ("PROCESOS-INST", r"PROCESOS INSTITUCIONALES"),
            ("COORD. GRAL", r"COORDINACION GENERAL|COORDINADORA? GENERAL"),
            ("ORD.TERRITORIAL", r"ORDENAMIENTO TERRITORIAL"),
            ("G.ADMINIST", r"^DIRECCION (DE GESTION )?ADMINISTRATIVA|^DIRECTORA? ADMINISTRATIV"),
            ("OBRAS PUB", r"OBRAS PUBLICAS"),
            ("ALCALDIA", r"^ALCALD")]
ORDEN = ["PARTICIPACION", "CONCEJO MUN", "ALCALDIA", "COORD. GRAL", "PROYECTOS-ESTRAT", "PROCESOS-INST",
         "ORD.TERRITORIAL", "G.ADMINIST", "OBRAS PUB", OTROS]

_TITULO = (r"(?:SR|SRA|SRTA|SRES|ING|ABG|AB|LIC|LCDO|LCDA|DR|DRA|ARQ|ECON|EC|MSC|MGS|MGTR|MG|TLGO|TLGA|TNLGO|TNLGA|"
           r"TCNLGO|TCNLGA|TEC|PSIC|SOC|CPA|PHD|CRNL|CPTN|TNTE|SGTO|PBRO)")
_TRATO = re.compile(r"^(SENOR(A|ES|AS|ITA)?|INGENIER[OA]|ABOGAD[OA]|LICENCIAD[OA]|DOCTORA?|MAGISTER|MASTER|ECONOMISTA|"
                    r"ARQUITECT[OA]|TECNOLOG[OA]|PSICOLOG[OA]|SOCIOLOG[OA]|CORONEL|CAPITAN|PADRE|REVEREND[OA])"
                    r"( (INGENIER[OA]|ABOGAD[OA]|LICENCIAD[OA]|DOCTORA?|MAGISTER|MASTER|ECONOMISTA|ARQUITECT[OA]))*\.?,?$")
_DESPEDIDA = re.compile(r"^(EN SU DESPACHO|PRESENTE|CIUDAD|DE MI (MAYOR )?CONSIDERACION|SALUDOS CORDIALES)\b")


def es_registro(nombre: str) -> bool:
    """Los Excel que hace el programa (este y los del archivador de antes): no son documentos de la carpeta."""
    n = nombre.upper()
    return n.endswith(".XLSX") and n.startswith(("INDICE ", "REGISTRO_DOCUMENTOS"))


# ------------------------------------------------------------------ a quién va, según el documento
def destinatario(texto: str) -> dict:
    """{"nombre", "cargo", "entidad"} del comienzo del documento de Quipux («» lo que no diga)."""
    lineas = [" ".join(x.split()) for x in texto[:3500].splitlines()]
    lineas = [x for x in lineas if x]
    nada = {"nombre": "", "cargo": "", "entidad": ""}
    for i, x in enumerate(lineas):
        if re.match(r"PARA\s*:", x, re.I):
            bloque = [x.split(":", 1)[1].strip()]
            for y in lineas[i + 1:i + 14]:
                if re.match(r"(ASUNTO|DE|FECHA)\s*:", y, re.I):
                    break
                bloque.append(y)
            else:                                           # no se vio dónde termina: solo el nombre es seguro
                bloque = [b for b in bloque if b][:1]
            return _de_memorando([b for b in bloque if b]) or nada
    for i, x in enumerate(lineas):
        if _TRATO.match(norm(x)):
            bloque = []
            for y in lineas[i + 1:i + 9]:
                if _DESPEDIDA.match(norm(y)):
                    return _de_oficio(bloque) or nada
                bloque.append(y)
            return nada
    return nada


def _de_memorando(bloque: list[str]) -> dict | None:
    if not bloque:
        return None
    grupos = [[bloque[0], []]]
    for x in bloque[1:]:
        if re.match(_TITULO + r"\.\s", norm(x)):
            grupos.append([x, []])
        else:
            grupos[-1][1].append(x)
    return {"nombre": "; ".join(g[0] for g in grupos), "entidad": "",
            "cargo": "; ".join(" ".join(g[1]) for g in grupos if g[1])}


def _de_oficio(bloque: list[str]) -> dict | None:
    if not bloque:
        return None
    resto, entidad = bloque[1:], []
    while resto and resto[-1].isupper():
        entidad.insert(0, resto.pop())
    return {"nombre": bloque[0], "cargo": " ".join(resto), "entidad": " ".join(entidad)}


def entidad_del_cuadro(cargo: str, cuadro: Cuadro) -> str:
    """«Director de Participación Ciudadana» -> el nombre de esa dirección en el cuadro (si hay una sola)."""
    c = norm(cargo)
    for patron, nombre in ((r"^ALCALD(E|ESA)\b", "ALCALDÍA"), (r"^(VICEALCALD|CONCEJAL)", "CONCEJO MUNICIPAL"),
                           (r"^COORDINADORA? GENERAL", "COORDINACIÓN GENERAL"),
                           (r"^SECRETARI[OA] GENERAL", "SECRETARÍA GENERAL"),
                           (r"^PROCURADORA? SINDIC", "PROCURADURÍA SÍNDICA")):
        if re.match(patron, c):
            return nombre
    m = re.match(r"^(DIRECTORA?|RESPONSABLE|JEF[AE])\b(.*)", c)
    if not m:
        return ""
    vacias = {"DE", "DEL", "LA", "LAS", "LOS", "EL", "Y", "E", "GESTION", "UNIDAD", "DIRECCION", "SUBROGANTE", "ENCARGADO",
              "ENCARGADA", "MUNICIPAL"}

    def raices(t: str) -> set[str]:                        # «Administrativo» = «Administrativa», «Financiero» = «…a»
        return {p.rstrip("AOS") for p in re.findall(r"[A-Z]+", t) if p not in vacias}
    busca = raices(m.group(2))
    if not busca:
        return ""
    direccion = m.group(1).startswith("DIRECTOR")
    nombres = {(f.seccion if direccion else f.subseccion) for f in cuadro.filas}
    hay = {n for n in nombres if n and norm(n).startswith("DIRECCION" if direccion else "UNIDAD")
           and busca <= raices(norm(n))}
    iguales = {n for n in hay if raices(norm(n)) == busca}
    hay = iguales or hay
    return hay.pop().upper() if len(hay) == 1 else ""


def pestana(cargo: str, entidad: str) -> str:
    t = norm(entidad) or norm(cargo)
    return next((hoja for hoja, patron in PESTANAS if re.search(patron, t)), OTROS)


# ------------------------------------------------------------------ lo que ya dicen los registros
def _llave(nombre: str) -> frozenset:
    """Las palabras del nombre, sin títulos ni iniciales."""
    n = re.sub(r"^\((SERV|CIUD)\.\)\s*", "", norm(nombre))
    return frozenset(p for p in re.findall(r"[A-Z]+", n) if len(p) > 2 and not re.fullmatch(_TITULO, p))


def _filas(ruta: Path) -> list[dict]:
    """Las filas de un REGISTRO_DOCUMENTOS (recibidos o enviados), con su pestaña en «_hoja»."""
    from openpyxl import load_workbook
    out = []
    try:
        wb = load_workbook(str(ruta), read_only=True, data_only=True)
    except Exception:  # noqa: BLE001  (dañado, abierto sin permiso de leer, no es Excel)
        return out
    try:
        for ws in wb.worksheets:
            cab = None
            for i, f in enumerate(ws.iter_rows(values_only=True)):
                if cab is None:
                    n = [norm(x) for x in f]
                    if "NRO DOC" in n and "ASUNTO" in n:
                        cab = n
                    elif i > 8:
                        break
                elif any(f):
                    d = {k: v for k, v in zip(cab, f) if k and v not in (None, "")}
                    d["PERSONA"] = d.get("DESTINATARIO") or d.get("REMITENTE") or ""
                    out.append({**d, "_hoja": ws.title})
    finally:
        wb.close()
    return out


def buscar_registros(carpetas: list[Path]) -> list[Path]:
    """Los REGISTRO_DOCUMENTOS_*.xlsx de esas carpetas y de la que las contiene."""
    out = {}
    for c in carpetas:
        for d, _, nombres in os.walk(c):
            for n in nombres:
                if n.upper().startswith("REGISTRO_DOCUMENTOS") and es_registro(n):
                    out[os.path.normcase(os.path.join(d, n))] = Path(d) / n
        try:
            for p in Path(c).parent.iterdir():
                if p.name.upper().startswith("REGISTRO_DOCUMENTOS") and es_registro(p.name):
                    out[os.path.normcase(str(p))] = p
        except OSError:
            pass
    return list(out.values())


class Conocidos:
    """Cargo y entidad de cada persona, aprendidos de registros ya hechos (gana lo más repetido)."""

    def __init__(self, rutas: list[Path]):
        self.por: dict[frozenset, dict[str, Counter]] = {}
        for r in rutas:
            for f in _filas(r):
                k = _llave(f["PERSONA"])
                if len(k) >= 2 and ";" not in str(f["PERSONA"]):
                    x = self.por.setdefault(k, {"CARGO": Counter(), "ENTIDAD": Counter()})
                    for c in x:
                        if f.get(c):
                            x[c][str(f[c]).strip()] += 1

    def de(self, nombre: str) -> dict:
        k = _llave(nombre)
        x = self.por.get(k)
        if x is None and len(k) >= 2:
            parecidos = [v for q, v in self.por.items() if q <= k or k <= q]
            x = parecidos[0] if len(parecidos) == 1 else None
        return {c: (x[c].most_common(1)[0][0] if x and x[c] else "") for c in ("CARGO", "ENTIDAD")}


# ------------------------------------------------------------------ el Excel
def _principal(d: dict, archivos: list[str]) -> str:
    num = re.sub(r"\W", "", norm(d.get("numero")))
    for a in archivos:
        if num and re.sub(r"\W", "", norm(Path(a).stem)) == num:
            return a
    for a in archivos:
        if num and num in re.sub(r"\W", "", norm(a)):
            return a
    return next((a for a in archivos if a.lower().endswith(".pdf")), archivos[0] if archivos else "")


def _fecha(t: str):
    try:
        return dt.datetime.strptime(str(t or "")[:10], "%Y-%m-%d")
    except ValueError:
        return str(t or "") or None


def hacer(cuadro: Cuadro, docs: list[dict], destino: Path, fuentes: list[Path], leer_texto, t=None) -> dict:
    """Escribe el registro en `destino`. `leer_texto(ruta)` = texto de las primeras hojas.
    -> {"ruta", "filas", "sin_cargo", "sin_entidad"}"""
    ruta = Path(destino) / NOMBRE
    antes: dict[tuple[str, str], list[str]] = {}           # lo que alguien completó a mano en el de la vez pasada
    propias = _filas(ruta) if ruta.exists() else []
    for f in propias:
        for c in ("CARGO", "ENTIDAD"):
            if f.get(c):
                antes.setdefault((norm(f.get("NRO DOC")), c), []).append(str(f[c]).strip())
    conocidos = Conocidos(([ruta] if propias else []) + [f for f in fuentes if f.resolve() != ruta.resolve()])
    hojas: dict[str, list[list]] = {TODO: [], **{h: [] for h in ORDEN}}
    van = [d for d in docs if d.get("clase") in cuadro.por_clave]
    sin = Counter()
    for i, d in enumerate(sorted(van, key=lambda d: (d.get("fecha", ""), d.get("numero", "")))):
        if t is not None:
            t.avisar(i, len(van), f"Haciendo el Excel compensado: {d.get('numero') or d['id']}")
        archivos = list(d.get("bajado") or d.get("archivos_en") or [])
        propio = _principal(d, archivos)
        if "destinatario" not in d and propio and d.get("ubicacion"):
            d["destinatario"] = destinatario(leer_texto(Path(destino) / d["ubicacion"] / propio))
        doc = d.get("destinatario") or {}
        para = re.sub(r"^\((?:Serv|Ciud)\.\)\s*", "", d.get("para") or "").strip()
        mismo = not para or len(_llave(para) & _llave(doc.get("nombre", ""))) >= 2
        nombre = doc.get("nombre") if mismo and doc.get("nombre") else para
        sabe = conocidos.de(nombre)
        cargo = (doc.get("cargo") if mismo else "") or sabe["CARGO"]
        entidad = (doc.get("entidad") if mismo else "") or sabe["ENTIDAD"]
        numero = str(d.get("numero") or "")
        if not entidad and not re.search(r"^O-|-O$", norm(numero)):       # un oficio puede ir a otra institución
            entidad = entidad_del_cuadro(cargo, cuadro)
        cargo = next((x for x in antes.get((norm(numero), "CARGO"), []) if x != cargo), cargo)
        entidad = next((x for x in antes.get((norm(numero), "ENTIDAD"), []) if x != entidad), entidad)
        sin["cargo"] += not cargo
        sin["entidad"] += not entidad
        f, fecha = cuadro.por_clave[d["clase"]], _fecha(d.get("fecha"))
        anexos = [a for a in archivos if a != propio]
        fila = [f.serie, f.subserie, nombre, cargo, entidad, fecha, numero, fecha, d.get("asunto") or "",
                "DIGITAL: " + ", ".join(anexos) if anexos else
                VER_EN_SMARTGOB if d.get("sistema") == "SmartGob" else SIN_ANEXOS, DIRECCION, d.get("enviado_por") or ""]
        hojas[TODO].append(fila)
        hojas[pestana(cargo, entidad)].append(fila)
    return {"ruta": _escribir(hojas, ruta), "filas": len(van), "sin_cargo": sin["cargo"], "sin_entidad": sin["entidad"]}


def _escribir(hojas: dict[str, list[list]], ruta: Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    borde = Border(*(Side(style="thin"),) * 4)
    letra, negrita = Font(name="Aptos Narrow", size=10), Font(name="Aptos Narrow", size=10, bold=True)
    celeste = PatternFill("solid", fgColor="D9E1F2")
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    arriba = Alignment(vertical="top", wrap_text=True)
    wb = Workbook()
    wb.remove(wb.active)
    ultima = get_column_letter(len(COLUMNAS))
    for titulo, filas in hojas.items():
        ws = wb.create_sheet(titulo)
        for j, (nombre, ancho) in enumerate(COLUMNAS, 1):
            c = ws.cell(FILA_TITULOS, j, nombre)
            c.font, c.fill, c.border, c.alignment = negrita, celeste, borde, centro
            ws.column_dimensions[get_column_letter(j)].width = ancho
        ws.row_dimensions[FILA_TITULOS].height = 30
        ws.freeze_panes = f"A{FILA_TITULOS + 1}"
        for i, fila in enumerate(filas, FILA_TITULOS + 1):
            for j, valor in enumerate(fila, 1):
                c = ws.cell(i, j)
                if isinstance(valor, str) and valor:
                    c.value = valor
                    c.data_type = "s"                      # un asunto que empieza con «=» no es una fórmula
                else:
                    c.value = valor or None
                c.font, c.border, c.alignment = letra, borde, arriba
                if isinstance(valor, dt.datetime):
                    c.number_format = "dd/mm/yyyy"
                elif COLUMNAS[j - 1][0] == "NRO DOC":
                    c.number_format = "@"
        if filas:
            ws.auto_filter.ref = f"A{FILA_TITULOS}:{ultima}{FILA_TITULOS + len(filas)}"
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = f"{FILA_TITULOS}:{FILA_TITULOS}"
    return excel.libro_aunque_este_abierto(wb, ruta)
