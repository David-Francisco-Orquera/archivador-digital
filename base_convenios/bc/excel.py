"""Arma el Excel de la base de datos de convenios.

Hojas:
  Convenios   una fila por convenio (si el mismo convenio está en Word y en PDF, una sola fila)
  Por barrio  una fila por cada barrio de cada convenio (para filtrar o contar por barrio)
  Resumen     cuántos convenios y barrios hay en cada parroquia
Las celdas amarillas son datos que no se encontraron o que hay que mirar; la columna "Revisar" dice por qué.
"""
from __future__ import annotations

import datetime as dt
import re
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import campos

AMARILLO = PatternFill("solid", fgColor="FFF2CC")
ENCABEZADO = PatternFill("solid", fgColor="1F4E78")
BORDE = Border(*(Side(style="thin", color="BFBFBF"),) * 4)

COLUMNAS = [  # (título, campo, ancho)
    ("No.", None, 6),
    ("Número de convenio", "numero", 20),
    ("Fecha de suscripción", "fecha", 13),
    ("Parroquia", "parroquia", 24),
    ("Barrio(s)", "barrios", 32),
    ("Calle(s)", "calles", 34),
    ("Tramo (como dice el convenio)", "tramo", 60),
    ("Persona que suscribe", "persona", 32),
    ("Cédula", "cedula", 13),
    ("Beneficiarios (claves catastrales)", "beneficiarios", 15),
    ("Archivo(s)", "archivo", 40),
    ("Revisar", "revisar", 55),
]


def barrios_de(fila: dict) -> list[str]:
    v = fila["valores"]
    if "barrios" in fila.get("editado", []):
        return [campos.limpio(b) for b in re.split(r"[,;]", v["barrios"]) if campos.limpio(b)]
    return fila.get("barrios_lista") or ([v["barrios"]] if v["barrios"] else [])


def _clave_numero(fila: dict) -> str:
    num = fila["valores"].get("numero", "")
    if not num or not re.search(r"-", num):
        return ""
    return re.sub(r"[^A-Z0-9]", "", campos.sin_tildes(num))


def unir(filas: list[dict]) -> list[dict]:
    """Junta los archivos del mismo convenio (mismo número): se queda con el mejor leído y completa
    lo que le falte con los otros. Avisa si los archivos no dicen lo mismo."""
    grupos: dict[str, list[dict]] = defaultdict(list)
    sueltas = []
    for f in filas:
        k = _clave_numero(f)
        (grupos[k].append(f) if k else sueltas.append(f))
    salida = []
    for k, g in grupos.items():
        if len(g) == 1:
            salida.append(_copia(g[0]))
            continue
        g = sorted(g, key=lambda f: (-len(f.get("editado", [])), len(f["revisar"]), not f["tipo"].startswith("Word")))
        base = _copia(g[0])
        base["archivos"] = [f["archivo"] for f in g]
        for otra in g[1:]:
            for c in campos.CAMPOS:
                vo = otra["valores"].get(c, "")
                if not vo:
                    continue
                if c == "beneficiarios":
                    continue  # el mismo convenio en Word y PDF: no se suman, se toma el del mejor archivo
                if not base["valores"].get(c):
                    base["valores"][c] = vo
                    base["revisar"].pop(c, None)
                    if c == "barrios":
                        base["barrios_lista"] = otra.get("barrios_lista", [])
                elif c in ("numero", "parroquia", "persona", "calles") and campos.parecido(vo, base["valores"][c]) < 0.6:
                    base["revisar"].setdefault(c, f"otro archivo dice «{vo}» ({Path(otra['archivo']).name})")
        if not base.get("claves"):
            for otra in g[1:]:
                if otra.get("claves"):
                    base["claves"], base["valores"]["beneficiarios"] = otra["claves"], otra["valores"].get("beneficiarios", "")
                    base["revisar"].pop("beneficiarios", None)
                    break
        salida.append(base)
    salida += [_copia(f) for f in sueltas]
    return salida


def _copia(f: dict) -> dict:
    return {**f, "valores": dict(f["valores"]), "revisar": dict(f["revisar"]), "notas": list(f.get("notas", [])),
            "archivos": list(f.get("archivos") or [f["archivo"]])}


def _orden(f: dict):
    v = f["valores"]
    num = re.match(r"(\d+)", v.get("numero") or "")
    anio = re.search(r"(\d{4})$", v.get("numero") or "")
    return (v.get("parroquia") or "ZZZ", (barrios_de(f) or ["ZZZ"])[0], anio.group(1) if anio else "9999",
            int(num.group(1)) if num else 99999)


def texto_revisar(f: dict) -> str:
    partes = [f"{campos.NOMBRES_CAMPO.get(c, c).capitalize()}: {m}" for c, m in f["revisar"].items()]
    return " | ".join(partes + list(f.get("notas", [])))


def _fecha(s: str):
    try:
        return dt.date.fromisoformat(s)
    except (TypeError, ValueError):
        return s or None


def _hoja(ws, titulos, anchos):
    ws.append(titulos)
    for j, (t, a) in enumerate(zip(titulos, anchos), start=1):
        c = ws.cell(row=1, column=j)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = ENCABEZADO
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = a
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 32


def guardar(filas: list[dict], ruta: str | Path) -> dict:
    ruta = Path(ruta)
    convenios = sorted(unir(filas), key=_orden)
    wb = Workbook()
    ws = wb.active
    ws.title = "Convenios"
    _hoja(ws, [c[0] for c in COLUMNAS], [c[2] for c in COLUMNAS])
    por_revisar = 0
    for i, f in enumerate(convenios, start=1):
        v = f["valores"]
        fila = []
        for _, campo, _ in COLUMNAS:
            if campo is None:
                fila.append(i)
            elif campo == "fecha":
                fila.append(_fecha(v.get("fecha", "")))
            elif campo == "archivo":
                fila.append("; ".join(Path(a).name for a in f["archivos"]))
            elif campo == "revisar":
                fila.append(texto_revisar(f))
            elif campo == "beneficiarios":
                b = str(v.get("beneficiarios", "")).strip()
                fila.append(int(b) if b.isdigit() else (b or None))
            else:
                fila.append(v.get(campo, ""))
        ws.append(fila)
        r = ws.max_row
        amarillas = 0
        for j, (_, campo, _) in enumerate(COLUMNAS, start=1):
            c = ws.cell(row=r, column=j)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = BORDE
            if campo in f["revisar"] or (campo in campos.OBLIGATORIOS and not v.get(campo)):
                c.fill = AMARILLO
                amarillas += 1
            if campo == "fecha" and isinstance(c.value, dt.date):
                c.number_format = "DD/MM/YYYY"
            if campo == "archivo" and f["archivos"]:
                c.hyperlink = Path(f["archivos"][0]).as_uri() if Path(f["archivos"][0]).is_absolute() else None
                c.font = Font(color="0563C1", underline="single")
        if amarillas:
            ws.cell(row=r, column=len(COLUMNAS)).fill = AMARILLO
            por_revisar += 1
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNAS))}{max(ws.max_row, 2)}"

    # una fila por barrio
    wb2 = wb.create_sheet("Por barrio")
    _hoja(wb2, ["Parroquia", "Barrio", "Número de convenio", "Calle(s)", "Persona que suscribe", "Fecha de suscripción"],
          [24, 30, 20, 40, 32, 13])
    filas_b = []
    for f in convenios:
        v = f["valores"]
        for b in barrios_de(f) or [""]:
            filas_b.append([v["parroquia"], b, v["numero"], v["calles"], v["persona"], _fecha(v.get("fecha", ""))])
    filas_b.sort(key=lambda x: (x[0] or "ZZZ", x[1] or "ZZZ", str(x[2])))
    for x in filas_b:
        wb2.append(x)
        for j in range(1, 7):
            c = wb2.cell(row=wb2.max_row, column=j)
            c.border = BORDE
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if j in (1, 2, 3, 5) and not x[j - 1]:
                c.fill = AMARILLO
            if j == 6 and isinstance(x[5], dt.date):
                c.number_format = "DD/MM/YYYY"
    wb2.auto_filter.ref = f"A1:F{max(wb2.max_row, 2)}"

    # resumen por parroquia
    wb3 = wb.create_sheet("Resumen")
    _hoja(wb3, ["Parroquia", "Convenios", "Beneficiarios (claves catastrales)", "Barrios distintos", "Barrios"],
          [26, 12, 16, 12, 80])
    resumen: dict[str, dict] = defaultdict(lambda: {"n": 0, "barrios": set(), "claves": set(), "a_mano": 0})

    def _benef(grupo: dict) -> int:
        return len(grupo["claves"]) + grupo["a_mano"]

    total = {"claves": set(), "a_mano": 0}
    for f in convenios:
        p = f["valores"]["parroquia"] or "(sin parroquia)"
        resumen[p]["n"] += 1
        resumen[p]["barrios"].update(barrios_de(f))
        b = str(f["valores"].get("beneficiarios", "")).strip()
        if f.get("claves") and "beneficiarios" not in f.get("editado", []):
            resumen[p]["claves"].update(f["claves"])  # un lote en dos convenios cuenta una sola vez
            total["claves"].update(f["claves"])
        elif b.isdigit():
            resumen[p]["a_mano"] += int(b)
            total["a_mano"] += int(b)
    for p in sorted(resumen):
        bs = sorted(resumen[p]["barrios"])
        wb3.append([p, resumen[p]["n"], _benef(resumen[p]), len(bs), ", ".join(bs)])
        for j in range(1, 6):
            wb3.cell(row=wb3.max_row, column=j).alignment = Alignment(wrap_text=True, vertical="top")
    wb3.append([])
    wb3.append(["TOTAL", len(convenios), _benef(total), len({b for f in convenios for b in barrios_de(f)})])
    for j in range(1, 5):
        wb3.cell(row=wb3.max_row, column=j).font = Font(bold=True)
    wb3.append([])
    wb3.append([f"Hecho el {dt.datetime.now():%d/%m/%Y %H:%M} con {len(filas)} archivos. "
                "Amarillo = dato que no se encontró o que hay que mirar (ver columna Revisar). "
                "Beneficiarios = claves catastrales distintas de la tabla de frentistas (un lote que está en "
                "dos convenios cuenta una vez)."])

    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(ruta))
    return {"convenios": len(convenios), "archivos": len(filas), "por_revisar": por_revisar,
            "repetidos": len(filas) - len(convenios)}
