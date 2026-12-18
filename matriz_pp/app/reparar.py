"""Reparar la matriz: busca errores de fórmula y arma una COPIA reparada (el original nunca se toca).

Dos clases de arreglo:
- «auto»: seguros, no cambian el dinero que ya muestra el Excel salvo para corregir un total mal hecho
  (un total que no sumaba todas las filas de su sección).
- «decidir»: el programa no puede saber qué iba ahí; propone una sugerencia si la puede deducir y la
  persona elige: dejar como está, usar la sugerencia o poner 0.
Cada celda cambiada lleva una nota con lo que decía antes, y al final va la hoja «CAMBIOS MATRIZ PP»."""
from __future__ import annotations

import re
import shutil
from dataclasses import asdict, dataclass
from difflib import SequenceMatcher
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from .lectura import norm

_REF = re.compile(r"(?<![A-Z0-9_$!])\$?([A-Z]{1,3})\$?(\d+)(?![\d(])")
_SUMA = re.compile(r"^=\s*SUM\(\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)\s*\)\s*$", re.I)
_SUMA_EN = re.compile(r"SUM\(\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)\s*\)")
_TERMINOS = re.compile(r"^=\s*([A-Z]{1,3}\d+|#REF!)(\s*\+\s*([A-Z]{1,3}\d+|#REF!))*\s*$")
HOJA_CAMBIOS = "CAMBIOS MATRIZ PP"


@dataclass
class Arreglo:
    id: str
    tipo: str              # "auto" o "decidir"
    archivo: str           # nombre del archivo (para mostrarlo)
    hoja: str
    celda: str             # "B5" o "(nombre de hoja)"
    antes: str
    despues: str           # lo que se pondrá si es auto; la sugerencia si es decidir ("" = sin sugerencia)
    motivo: str
    opciones: tuple = ()   # para «decidir»: de ("dejar", "sugerencia", "cero")

    def dict(self) -> dict:
        d = asdict(self)
        d["opciones"] = list(self.opciones)
        return d


def _es_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _filas_total(ws) -> dict[int, str]:
    out = {}
    for fila in ws.iter_rows(max_row=min(ws.max_row, 500), max_col=4):
        for c in fila:
            if isinstance(c.value, str) and norm(c.value).startswith("TOTAL"):
                out[c.row] = norm(c.value)
                break
    return out


def _sumar_terminos(formula: str, valores, propia: str) -> float | None:
    """Evalúa =A1+B1+... con los valores ya calculados del libro (la celda propia vale 0)."""
    if not _TERMINOS.match(formula.replace(" ", "")):
        return None
    total = 0.0
    for t in formula[1:].replace(" ", "").split("+"):
        if t == "#REF!":
            return None
        if t == propia:
            continue
        v = valores[t].value
        if v is None:
            continue
        n = _num(v)
        if n is None:
            return None
        total += n
    return total


def _sugerencia_por_vecina(ws, celda) -> str:
    """Si una celda vecina de la misma fila (2 o 1 columnas a los lados) tiene la misma fórmula sin el #REF!,
    se copia su forma moviendo las columnas. Ej.: G124 =G57+#REF!+G72 con I124 =I57+I68+I72 → G68."""
    f = celda.value
    if not _TERMINOS.match(f.replace(" ", "")):
        return ""
    mios = f[1:].replace(" ", "").split("+")
    for delta in (2, -2, 1, -1):
        col = celda.column + delta
        if col < 1:
            continue
        otra = ws.cell(celda.row, col).value
        if not _es_formula(otra) or "#REF!" in otra or not _TERMINOS.match(otra.replace(" ", "")):
            continue
        suyos = otra[1:].replace(" ", "").split("+")
        if len(suyos) != len(mios):
            continue
        nuevos, ok = [], True
        for m, s in zip(mios, suyos):
            ms = re.fullmatch(r"([A-Z]{1,3})(\d+)", s)
            if m == "#REF!":
                if not ms:
                    ok = False
                    break
                c = column_index_from_string(ms.group(1)) - delta
                if c < 1:
                    ok = False
                    break
                nuevos.append(f"{get_column_letter(c)}{ms.group(2)}")
            else:
                mm = re.fullmatch(r"([A-Z]{1,3})(\d+)", m)
                if not (mm and ms and mm.group(2) == ms.group(2)):
                    ok = False          # las demás partes deben ser «las mismas filas, otra columna»
                    break
                nuevos.append(m)
        if ok:
            return "=" + "+".join(nuevos)
    return ""


def diagnosticar(ruta, obras=(), prefijo: str = "A") -> list[Arreglo]:
    wb = openpyxl.load_workbook(ruta)
    val = openpyxl.load_workbook(ruta, data_only=True)
    filas_obra: dict[str, set[int]] = {}
    obs_cols: dict[tuple[str, int], set[int]] = {}
    for o in obras:
        filas_obra.setdefault(o.hoja, set()).add(o.fila)
        obs_cols[(o.hoja, o.fila)] = set(o.col_obs.values())
    arreglos: list[Arreglo] = []

    def nuevo(**k):
        arreglos.append(Arreglo(id=f"{prefijo}{len(arreglos) + 1}", archivo=Path(ruta).name, **k))

    for ws in wb.worksheets:
        if ws.title == HOJA_CAMBIOS:
            continue
        wv = val[ws.title]
        totales = _filas_total(ws)
        mias = sorted(filas_obra.get(ws.title, ()))
        for fila in ws.iter_rows(max_row=min(ws.max_row, 500)):
            for c in fila:
                f = c.value
                if not _es_formula(f):
                    continue
                coord = c.coordinate
                # 1) total de sección que deja filas de obra afuera
                m = _SUMA.match(f)
                if m and c.row in totales and "GENERAL" not in totales[c.row] and m.group(1) == m.group(3):
                    ini, fin = int(m.group(2)), int(m.group(4))
                    otros_totales = [t for t in totales if fin < t < c.row]
                    faltan = [r for r in mias if fin < r < c.row and not any(t < r for t in otros_totales)]
                    if faltan:
                        nueva = f"=SUM({m.group(1)}{ini}:{m.group(1)}{max(faltan)})"
                        dinero = sum(_num(wv[f"{m.group(1)}{r}"].value) or 0 for r in faltan)
                        filas_txt = ", ".join(map(str, faltan))
                        if abs(dinero) < 0.005:
                            nuevo(tipo="auto", hoja=ws.title, celda=coord, antes=f, despues=nueva,
                                  motivo=f"El total no incluía la(s) fila(s) {filas_txt} (obras de esta sección). Hoy "
                                         "están en 0, así que el total no cambia, pero si algún día se les pone un "
                                         "valor ya se sumará.")
                        else:
                            nuevo(tipo="decidir", hoja=ws.title, celda=coord, antes=f, despues=nueva,
                                  motivo=f"El total no incluye la(s) fila(s) {filas_txt}, que tienen "
                                         f"${dinero:,.2f}. Con la corrección el total sube esa cantidad. "
                                         "Recomendado: usar la sugerencia (salvo que se hayan dejado afuera a propósito).",
                                  opciones=("sugerencia", "dejar"))
                    continue
                # 2) fórmula que se usa a sí misma
                if re.search(r"(?<![A-Z0-9])\$?" + c.column_letter + r"\$?" + str(c.row) + r"(?!\d)", f[1:]):
                    seguro = True
                    if _num(wv[coord].value) not in (0.0, None):
                        seguro = False
                    for otra in fila:
                        g = otra.value
                        if otra is c or not _es_formula(g) or not re.search(r"(?<![A-Z0-9])" + coord + r"(?!\d)", g):
                            continue
                        calc = _sumar_terminos(g, wv, coord)
                        guardado = _num(wv[otra.coordinate].value)
                        if calc is None or guardado is None or abs(calc - guardado) > 0.01:
                            seguro = False
                    if seguro:
                        nuevo(tipo="auto", hoja=ws.title, celda=coord, antes=f, despues="0",
                              motivo="La fórmula se usaba a sí misma (referencia circular). Mostraba 0 y ningún total "
                                     "de la fila cambia: se deja 0.")
                    else:
                        nuevo(tipo="decidir", hoja=ws.title, celda=coord, antes=f, despues="0",
                              motivo="La fórmula se usa a sí misma (referencia circular) y el total de su fila arrastra "
                                     "un valor que no se ve. Poner 0 cambia ese total: decida.",
                              opciones=("dejar", "cero"))
                    continue
                # 3) fórmulas rotas
                if "#REF!" in f:
                    if c.column in obs_cols.get((ws.title, c.row), ()):
                        nuevo(tipo="auto", hoja=ws.title, celda=coord, antes=f, despues="",
                              motivo="Fórmula rota en una columna de OBSERVACIONES: no era una observación y mostraba "
                                     "#REF!. Se deja vacía.")
                    else:
                        sug = _sugerencia_por_vecina(ws, c)
                        nuevo(tipo="decidir", hoja=ws.title, celda=coord, antes=f, despues=sug,
                              motivo=("Fórmula rota: la celda a la que apuntaba ya no existe. "
                                      + (f"La celda vecina tiene la misma forma; lo más probable es {sug}."
                                         if sug else "No se puede deducir qué iba aquí.")),
                              opciones=("dejar", "sugerencia", "cero") if sug else ("dejar", "cero"))
    # 5) totales escritos a mano (David 18/12: «en algunas pestañas el total está sumado y en otras solo escrito»)
    por_hoja: dict[str, list] = {}
    for o in obras:
        por_hoja.setdefault(o.hoja, []).append(o)
    for hoja, lista in por_hoja.items():
        if hoja in wb.sheetnames:
            _totales_escritos(wb[hoja], val[hoja], lista, nuevo)
    # 4) nombre de hoja mal escrito (comparado con los nombres de la hoja RESUMEN)
    nombres = set()
    for ws in val.worksheets:
        if norm(ws.title) == "RESUMEN":
            for fila in ws.iter_rows(values_only=True):
                if fila and isinstance(fila[0], str) and len(fila[0].strip()) > 3:
                    nombres.add(fila[0].strip())
    usados = {ws.title for ws in wb.worksheets}
    for ws in wb.worksheets:
        for n in nombres:
            if n != ws.title and norm(n) != norm(ws.title) and n not in usados \
                    and SequenceMatcher(None, norm(n), norm(ws.title)).ratio() >= 0.88 and len(norm(ws.title)) > 5:
                nuevo(tipo="auto", hoja=ws.title, celda="(nombre de hoja)", antes=ws.title, despues=n,
                      motivo=f"El nombre de la hoja está mal escrito; en el RESUMEN se llama «{n}».")
                break
    return arreglos


def _col_total(ws, fila: int, desde_col: int) -> int | None:
    """Columna «TOTAL» de la cabecera más cercana arriba de la fila (a la derecha de los años)."""
    for r in range(fila - 1, 0, -1):
        for c in ws[r]:
            if c.column > desde_col and isinstance(c.value, str) and norm(c.value) == "TOTAL":
                return c.column
    return None


def _totales_escritos(ws, wv, obras, nuevo) -> None:
    """Totales con el número escrito en vez de la fórmula: se proponen como fórmula (=SUM de las obras de la
    sección, la suma de los totales de sección para el TOTAL GENERAL, y =E5+G5+I5 en la columna TOTAL de cada obra).
    Si el número escrito es igual a lo que suman las filas, es «auto»; si no, se decide (recomendado: la fórmula)."""
    def numero(c):
        return _num(c.value) if not _es_formula(c.value) else None

    def proponer(celda, formula, filas_suma):
        escrito = numero(celda)
        if escrito is None:
            return
        if any(_es_formula(ws[x].value) and wv[x].value is None for x in filas_suma):
            nuevo(tipo="decidir", hoja=ws.title, celda=celda.coordinate, antes=str(celda.value), despues=formula,
                  motivo=f"El total está ESCRITO a mano (${escrito:,.2f}). No pude comprobar si es igual a lo que suman "
                         "las filas (el Excel no tiene los resultados guardados: ábralo y guárdelo en Excel). "
                         "Recomendado: usar la fórmula.", opciones=("sugerencia", "dejar"))
            return
        suma = round(sum(_num(wv[x].value) or 0 for x in filas_suma), 2)
        if abs(escrito - suma) < 0.01:
            nuevo(tipo="auto", hoja=ws.title, celda=celda.coordinate, antes=str(celda.value), despues=formula,
                  motivo=f"El total estaba ESCRITO a mano (${escrito:,.2f}); ahora es fórmula y da lo mismo. Así se "
                         "actualiza solo si cambian las filas.")
        else:
            nuevo(tipo="decidir", hoja=ws.title, celda=celda.coordinate, antes=str(celda.value), despues=formula,
                  motivo=f"El total está ESCRITO a mano (${escrito:,.2f}) pero las filas suman ${suma:,.2f} "
                         f"(diferencia ${escrito - suma:,.2f}). Recomendado: usar la fórmula.",
                  opciones=("sugerencia", "dejar"))

    filas_obra = sorted({o.fila for o in obras})
    cols_valor = sorted({c for o in obras for c in o.col_valor.values()})
    if not filas_obra or not cols_valor:
        return
    col_tot: dict[int, int | None] = {}
    for o in obras:                                   # columna TOTAL de cada obra
        ct = col_tot.setdefault(o.fila, _col_total(ws, o.fila, max(o.col_valor.values())))
        if ct and o.col_valor:
            refs = [f"{get_column_letter(c)}{o.fila}" for c in sorted(o.col_valor.values())]
            proponer(ws.cell(o.fila, ct), "=" + "+".join(refs), refs)
    cols = sorted(set(cols_valor) | {c for c in col_tot.values() if c})
    seccion = {o.fila: o.seccion for o in obras}
    totales = _filas_total(ws)
    de_total: dict[int, list[int]] = {}               # fila de total de sección -> sus obras
    previo, partes, inicio_general = 0, [], 0          # partes: filas que debe sumar el TOTAL GENERAL (totales de sección y obras sueltas)
    for t in sorted(totales):
        general = "GENERAL" in totales[t] or "PARROQUIAL" in totales[t]
        entre = [r for r in filas_obra if previo < r < t]
        if general:
            partes += [r for r in entre if r not in partes]                 # obras sueltas justo antes del total
            if partes:
                for c in cols:
                    _total_general(ws, wv, ws.cell(t, c), [r for r in filas_obra if inicio_general < r < t],
                                   sorted(set(partes)), de_total, proponer, nuevo)
            partes, inicio_general = [], t
        else:
            # la sección del total = las obras seguidas de la MISMA sección que la última obra antes del total
            mias = []
            for r in reversed(entre):
                if mias and seccion.get(r) != seccion.get(mias[-1]):
                    break
                mias.append(r)
            mias.reverse()
            if mias:
                de_total[t] = mias
                partes += [r for r in entre if r < mias[0]]                  # obras sueltas antes de la sección
                partes.append(t)
                for c in cols:
                    le = get_column_letter(c)
                    proponer(ws.cell(t, c), f"=SUM({le}{mias[0]}:{le}{mias[-1]})", [f"{le}{r}" for r in mias])
            else:
                partes.append(t)
        previo = t


def _cubre(ws, formula: str, col: str, de_total: dict, nivel: int = 0) -> set[int]:
    """Filas (de la columna col) que suma una fórmula, entrando en los subtotales que nombra. Un total de sección
    cubre TODAS las obras de su sección (de_total), aunque hoy esté escrito o le falte alguna: eso se corrige aparte."""
    filas: set[int] = set()
    for m in _SUMA_EN.finditer(formula.upper()):
        if m.group(1) == col and m.group(3) == col:
            filas |= set(range(int(m.group(2)), int(m.group(4)) + 1))
    sin_rangos = _SUMA_EN.sub("", formula.upper())
    for m in _REF.finditer(sin_rangos):
        if m.group(1) != col:
            continue
        r = int(m.group(2))
        filas.add(r)
        v = ws[f"{col}{r}"].value
        if r in de_total:
            filas |= set(de_total[r])
        elif nivel < 2 and _es_formula(v):
            filas |= _cubre(ws, v, col, de_total, nivel + 1)
    return filas


def _total_general(ws, wv, celda, entre_obras, partes, de_total, proponer, nuevo) -> None:
    """TOTAL GENERAL: debe sumar TODAS las obras de la hoja (por sus subtotales o directo).
    Escrito a mano -> fórmula (totales de sección + obras sueltas). Fórmula que deja obras afuera -> se le agregan."""
    le = celda.column_letter
    if not _es_formula(celda.value):
        refs = [f"{le}{r}" for r in partes]
        proponer(celda, "=" + "+".join(refs), refs)
        return
    cubiertas = _cubre(ws, celda.value, le, de_total)
    faltan = [f"{le}{r}" for r in entre_obras if r not in cubiertas]
    if not faltan:
        return
    formula = celda.value + "+" + "+".join(faltan)
    if any(_es_formula(ws[x].value) and wv[x].value is None for x in faltan):
        dinero = None
    else:
        dinero = round(sum(_num(wv[x].value) or 0 for x in faltan), 2)
    if dinero == 0:
        nuevo(tipo="auto", hoja=ws.title, celda=celda.coordinate, antes=celda.value, despues=formula,
              motivo=f"El TOTAL GENERAL no sumaba {', '.join(faltan)} (hoy en 0, el total no cambia; si algún día "
                     "tienen valor, ya se sumará).")
    else:
        nuevo(tipo="decidir", hoja=ws.title, celda=celda.coordinate, antes=celda.value, despues=formula,
              motivo=f"El TOTAL GENERAL no suma {', '.join(faltan)}"
                     + (f", que tienen ${dinero:,.2f}" if dinero is not None else "")
                     + ". Recomendado: agregarlas.", opciones=("sugerencia", "dejar"))


def reparar(ruta, destino, arreglos: list[Arreglo], decisiones: dict | None = None) -> tuple[Path, list[dict]]:
    """Copia el Excel a «destino» y aplica los arreglos automáticos y las decisiones tomadas.
    decisiones: {id: "dejar" | "sugerencia" | "cero"}; lo «decidir» sin decisión se deja como está (con nota)."""
    decisiones = decisiones or {}
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(ruta, destino)
    wb = openpyxl.load_workbook(destino)
    hechos = []
    renombres = []

    def nota(celda, texto):
        previo = celda.comment.text + "\n\n" if celda.comment else ""
        celda.comment = Comment(previo + "Matriz PP: " + texto, "Matriz PP", width=360, height=150)

    for a in arreglos:
        if a.hoja not in wb.sheetnames:
            continue
        ws = wb[a.hoja]
        if a.celda == "(nombre de hoja)":
            renombres.append(a)
            continue
        celda = ws[a.celda]
        eleccion = "auto" if a.tipo == "auto" else decisiones.get(a.id, "dejar")
        if eleccion == "auto" or (eleccion == "sugerencia" and a.despues) or eleccion == "cero":
            valor = a.despues if eleccion in ("auto", "sugerencia") else "0"
            if valor == "":
                celda.value = None
            elif valor.startswith("="):
                celda.value = valor
            else:
                celda.value = float(valor) if "." in valor else int(valor)
            nota(celda, f"antes: {a.antes}\nahora: {valor or '(vacía)'}\n{a.motivo}")
            hechos.append({"tipo": "CORREGIDO", "hoja": a.hoja, "celda": a.celda, "antes": a.antes,
                           "ahora": valor or "(vacía)", "motivo": a.motivo})
        else:
            nota(celda, "SIN CORREGIR: " + a.motivo)
            hechos.append({"tipo": "PARA DECIDIR", "hoja": a.hoja, "celda": a.celda, "antes": a.antes,
                           "ahora": "(sin cambio)", "motivo": a.motivo})
    for a in renombres:
        wb[a.hoja].title = a.despues
        hechos.append({"tipo": "CORREGIDO", "hoja": a.despues, "celda": a.celda, "antes": a.antes,
                       "ahora": a.despues, "motivo": a.motivo})
    _hoja_cambios(wb, hechos)
    try:
        wb.calculation.fullCalcOnLoad = True      # Excel recalcula todo al abrir la copia
    except AttributeError:
        pass
    wb.save(destino)
    return destino, hechos


def _hoja_cambios(wb, hechos):
    if HOJA_CAMBIOS in wb.sheetnames:
        ws = wb[HOJA_CAMBIOS]
        inicio = ws.max_row + 2
    else:
        ws = wb.create_sheet(HOJA_CAMBIOS)
        ws["A1"] = ("Cambios hechos por Matriz PP sobre una COPIA del Excel (el original no se tocó). "
                    "Cada celda cambiada tiene una nota con su valor anterior.")
        ws["A1"].font = Font(italic=True)
        inicio = 3
    fino = Side(style="thin", color="BFBFBF")
    borde = Border(left=fino, right=fino, top=fino, bottom=fino)
    cols = [("Tipo", "tipo", 14), ("Hoja", "hoja", 16), ("Celda", "celda", 14), ("Antes", "antes", 34),
            ("Ahora", "ahora", 30), ("Motivo", "motivo", 90)]
    for j, (t, _k, ancho) in enumerate(cols, 1):
        c = ws.cell(inicio, j, t)
        c.fill, c.font, c.border = PatternFill("solid", fgColor="1F4E78"), Font(color="FFFFFF", bold=True), borde
        ws.column_dimensions[get_column_letter(j)].width = ancho
    for i, h in enumerate(hechos, inicio + 1):
        for j, (_t, k, _a) in enumerate(cols, 1):
            c = ws.cell(i, j, h[k])
            if isinstance(h[k], str) and h[k].startswith("="):
                c.data_type = "s"            # la fórmula anterior se guarda como TEXTO, no se calcula
            c.border, c.alignment = borde, Alignment(wrap_text=True, vertical="top")
            if h["tipo"] == "PARA DECIDIR":
                c.fill = PatternFill("solid", fgColor="FFF2CC")
