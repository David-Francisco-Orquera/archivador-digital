"""La matriz Excel (hoja MATRIZ): crearla desde la plantilla, ver cuántas filas tiene usadas, buscar si
un informe ya está, y escribir las filas revisadas (con respaldo antes). Sin ventana."""
from __future__ import annotations

import datetime as dt
import re
import shutil
from copy import copy
from dataclasses import dataclass
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from piezas import rutas

from .lector import sin_tildes
from .nucleo import CLAVES, FECHAS, Celda

NOMBRE_PLANTILLA = "MATRIZ_MONITOREO_CUMPLIMIENTO_ORDENANZAS.xlsx"
PRIMERA = 10            # primera fila de datos (la 9 es el ejemplo gris)
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
ROJO = PatternFill("solid", fgColor="F8CBAD")
LILA = "E4DFEC"          # corregido / no coincide con el informe


def plantilla() -> Path:
    for p in (rutas.recurso("plantilla", NOMBRE_PLANTILLA),
              Path(__file__).resolve().parents[1] / "plantilla" / NOMBRE_PLANTILLA):
        if p.exists():
            return p
    raise FileNotFoundError("Falta la plantilla de la matriz dentro del programa.")


def crear(destino: str | Path) -> Path:
    """Parte 1: una matriz nueva, vacía, lista para llenar."""
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(plantilla(), destino)
    return destino


def _hoja(wb):
    return wb["MATRIZ"] if "MATRIZ" in wb.sheetnames else wb.worksheets[0]


def _ultima_fila_datos(ws) -> int:
    """Fila antes del pie (donde dice 'Fecha:'), o la última con el N.º automático."""
    for r in range(PRIMERA, ws.max_row + 1):
        v = ws.cell(r, 2).value
        if isinstance(v, str) and sin_tildes(v).startswith("FECHA:") and r > PRIMERA:
            fin = r - 1
            while fin > PRIMERA and ws.cell(fin, 1).value in (None, "") and \
                    all(ws.cell(fin, c).value in (None, "") for c in range(2, 29)):
                fin -= 1
            # hay una fila en blanco de separación antes del pie
            return max(fin, PRIMERA)
    ultima = PRIMERA
    for r in range(PRIMERA, ws.max_row + 1):
        if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.startswith("="):
            ultima = r
    return max(ultima, PRIMERA)


def _usada(ws, r: int) -> bool:
    return any(ws.cell(r, c).value not in (None, "") for c in range(2, 29))


@dataclass
class Info:
    ruta: Path
    usadas: int
    libres: int
    fin: int


def info(ruta: str | Path) -> Info:
    wb = openpyxl.load_workbook(str(ruta))
    try:
        ws = _hoja(wb)
        fin = _ultima_fila_datos(ws)
        usadas = sum(_usada(ws, r) for r in range(PRIMERA, fin + 1))
        return Info(Path(ruta), usadas, (fin - PRIMERA + 1) - usadas, fin)
    finally:
        wb.close()


def _clave(direccion, ordenanza, desde, hasta) -> str:
    def f(x):
        if isinstance(x, dt.datetime):
            x = x.date()
        return x.isoformat() if isinstance(x, dt.date) else re.sub(r"\W+", "", sin_tildes(str(x or "")))
    return "|".join(f(x) for x in (direccion, ordenanza, desde, hasta))


def clave_resultado(fila: dict[str, Celda]) -> str:
    return _clave(fila["direccion"].valor, fila["ordenanza"].valor, fila["desde"].valor, fila["hasta"].valor)


def filas_del_informe(ruta: str | Path, clave: str) -> list[int]:
    """Filas de la matriz que ya tienen ese mismo informe (misma dirección, ordenanza y período)."""
    wb = openpyxl.load_workbook(str(ruta))
    try:
        ws = _hoja(wb)
        fin = _ultima_fila_datos(ws)
        col = {k: i + 1 for i, k in enumerate(CLAVES)}
        return [r for r in range(PRIMERA, fin + 1)
                if _usada(ws, r) and _clave(ws.cell(r, col["direccion"]).value, ws.cell(r, col["ordenanza"]).value,
                                            ws.cell(r, col["desde"]).value, ws.cell(r, col["hasta"]).value) == clave]
    finally:
        wb.close()


# ------------------------------------------------------------------ agrandar la tabla
def _agrandar(ws, fin: int, cuantas: int) -> int:
    """Agrega `cuantas` filas de datos antes del pie y corrige fórmulas, listas y colores."""
    nuevo_fin = fin + cuantas
    alturas = {r: ws.row_dimensions[r].height for r in range(fin + 1, ws.max_row + 1)}
    ws.insert_rows(fin + 1, cuantas)
    for r, h in alturas.items():
        ws.row_dimensions[r + cuantas].height = h
    for r in range(fin + 1, nuevo_fin + 1):
        ws.row_dimensions[r].height = ws.row_dimensions[fin].height
        for c in range(1, 29):
            o, d = ws.cell(fin, c), ws.cell(r, c)
            if o.has_style:
                d._style = copy(o._style)
        ws.cell(r, 1).value = f'=IF(COUNTA(B{r}:AB{r})=0,"",ROW()-9)'
    # Fórmulas del resumen: $59 -> nuevo fin
    patron = re.compile(r"(\$?[A-Z]{1,2}\$?)" + str(fin) + r"\b")
    for fila in ws.iter_rows(min_row=1, max_row=PRIMERA - 1):
        for celda in fila:
            if isinstance(celda.value, str) and celda.value.startswith("="):
                celda.value = patron.sub(lambda m: m.group(1) + str(nuevo_fin), celda.value)
    # Listas desplegables y validación de fechas
    for dv in ws.data_validations.dataValidation:
        dv.sqref = openpyxl.worksheet.cell_range.MultiCellRange(
            re.sub(r"(\d+)", lambda m: str(nuevo_fin) if m.group(1) == str(fin) else m.group(1), str(dv.sqref)))
    # Colores del estado
    from openpyxl.formatting.formatting import ConditionalFormattingList
    viejas = ws.conditional_formatting
    ws.conditional_formatting = ConditionalFormattingList()
    for rango in viejas:
        ref = re.sub(r"(\d+)", lambda m: str(nuevo_fin) if m.group(1) == str(fin) else m.group(1), str(rango.sqref))
        for regla in rango.rules:
            ws.conditional_formatting.add(ref, regla)
    return nuevo_fin


# ------------------------------------------------------------------ guardar
def carpeta_respaldos() -> Path:
    d = rutas.carpeta_trabajo() / "respaldos"
    d.mkdir(parents=True, exist_ok=True)
    return d


def escribir(ruta: str | Path, informes: list[list[dict[str, Celda]]], reemplazar: list[int] | None = None,
             respaldo: bool = True, archivos: list[str | Path] | None = None) -> tuple[list[int], Path | None]:
    """Escribe las filas en los primeros espacios libres. `reemplazar` = filas viejas del mismo informe
    que se borran antes. `archivos` = de qué archivo salió cada informe (se anota en una hoja oculta para
    volver a cargarlos solos al abrir la matriz). Devuelve (filas escritas, respaldo)."""
    ruta = Path(ruta)
    copia = None
    if respaldo:
        copia = carpeta_respaldos() / f"{ruta.stem} antes de {dt.datetime.now():%Y-%m-%d %H%M%S}{ruta.suffix}"
        shutil.copy2(ruta, copia)
    wb = openpyxl.load_workbook(str(ruta))
    ws = _hoja(wb)
    try:
        base = openpyxl.load_workbook(str(plantilla()))
        estilo_limpio = {c: copy(_hoja(base).cell(PRIMERA, c).fill) for c in range(1, 29)}
        base.close()
    except Exception:  # noqa: BLE001
        estilo_limpio = {}
    fin = _ultima_fila_datos(ws)
    for r in reemplazar or []:
        for c in range(2, 29):
            ws.cell(r, c).value = None
    filas = [f for inf in informes for f in inf]
    libres = [r for r in range(PRIMERA, fin + 1) if not _usada(ws, r)]
    if len(libres) < len(filas):
        faltan = len(filas) - len(libres) + 10
        nuevo = _agrandar(ws, fin, faltan)
        libres += list(range(fin + 1, nuevo + 1))
    escritas = []
    corregida = PatternFill("solid", fgColor=LILA)
    for fila, r in zip(filas, libres):
        for i, clave in enumerate(CLAVES):
            if clave == "n":
                continue
            c = ws.cell(r, i + 1)
            celda = fila[clave]
            v = celda.valor
            if clave in FECHAS and isinstance(v, dt.date):
                c.value = dt.datetime(v.year, v.month, v.day)
                c.number_format = "DD/MM/YYYY"
            else:
                c.value = v if v not in ("",) else None
            c.comment = None
            if celda.estado in ("revisar", "falta"):
                c.fill = copy(AMARILLO if celda.estado == "revisar" else ROJO)
                if celda.nota:
                    c.comment = Comment(celda.nota, "Matriz de ordenanzas", width=300, height=110)
            elif celda.estado == "corregido" and "decía" in celda.nota:
                c.fill = copy(corregida)              # corregido a mano: distinto de lo que dice el informe
                c.comment = Comment(celda.nota, "Matriz de ordenanzas", width=300, height=110)
            elif i + 1 in estilo_limpio:
                c.fill = copy(estilo_limpio[i + 1])
        escritas.append(r)
    if archivos:
        _anotar(wb, reemplazar or [], informes, archivos, escritas)
    try:
        wb.save(str(ruta))
    except PermissionError as e:
        raise PermissionError("No se pudo guardar: la matriz está abierta en Excel. Ciérrela e intente otra vez.") from e
    finally:
        wb.close()
    return escritas, copia


def cambiar_celdas(ruta: str | Path, cambios: dict[tuple[int, str], object], respaldo: bool = True) -> Path | None:
    """Pone en la matriz lo que dice el informe (sugerencias aceptadas una por una). Respaldo antes."""
    ruta = Path(ruta)
    copia = None
    if respaldo:
        copia = carpeta_respaldos() / f"{ruta.stem} antes de {dt.datetime.now():%Y-%m-%d %H%M%S}{ruta.suffix}"
        shutil.copy2(ruta, copia)
    wb = openpyxl.load_workbook(str(ruta))
    try:
        ws = _hoja(wb)
        try:
            base = openpyxl.load_workbook(str(plantilla()))
            limpio = {c: copy(_hoja(base).cell(PRIMERA, c).fill) for c in range(1, 29)}
            base.close()
        except Exception:  # noqa: BLE001
            limpio = {}
        for (r, clave), v in cambios.items():
            col = CLAVES.index(clave) + 1
            c = ws.cell(r, col)
            if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
                c.value = dt.datetime(v.year, v.month, v.day)
                c.number_format = "DD/MM/YYYY"
            else:
                c.value = v if v != "" else None
            c.comment = None
            if col in limpio:
                c.fill = copy(limpio[col])
        try:
            wb.save(str(ruta))
        except PermissionError as e:
            raise PermissionError("No se pudo cambiar: la matriz está abierta en Excel. Ciérrela e intente otra vez.") from e
    finally:
        wb.close()
    return copia


# ------------------------------------------------------------------ qué informes tiene la matriz (hoja oculta)
HOJA_INFORMES = "INFORMES_CARGADOS"
EXTENSIONES = (".docx", ".pdf", ".doc")


def _anotar(wb, reemplazadas: list[int], informes, archivos, escritas: list[int]) -> None:
    if HOJA_INFORMES in wb.sheetnames:
        ws = wb[HOJA_INFORMES]
    else:
        ws = wb.create_sheet(HOJA_INFORMES)
        ws.sheet_state = "hidden"
        ws.append(["Archivo", "Ruta", "Filas", "Guardado"])
    viejas = [[c.value for c in fila] for fila in ws.iter_rows(min_row=2, max_col=4)]
    nombres = {Path(str(a)).name for a in archivos}
    quitar = set(reemplazadas)
    quedan = []
    for v in viejas:
        if not v or not v[0] or v[0] in nombres:
            continue
        filas_v = [int(x) for x in str(v[2] or "").split(",") if x.strip().isdigit()]
        if filas_v and set(filas_v) <= quitar:
            continue
        quedan.append(v)
    k = 0
    for inf, arch in zip(informes, archivos):
        mias = escritas[k:k + len(inf)]
        k += len(inf)
        quedan.append([Path(str(arch)).name, str(arch), ",".join(map(str, mias)),
                       dt.datetime.now().strftime("%d/%m/%Y %H:%M")])
    ws.delete_rows(2, ws.max_row)
    for v in quedan:
        ws.append(v)


def informes_anotados(ruta: str | Path) -> list[dict]:
    """Los informes que se guardaron en esta matriz con el programa (archivo, ruta, filas)."""
    wb = openpyxl.load_workbook(str(ruta))
    try:
        if HOJA_INFORMES not in wb.sheetnames:
            return []
        out = []
        for v in wb[HOJA_INFORMES].iter_rows(min_row=2, max_col=4, values_only=True):
            if v and v[0]:
                out.append({"archivo": str(v[0]), "ruta": str(v[1] or ""),
                            "filas": [int(x) for x in str(v[2] or "").split(",") if x.strip().isdigit()]})
        return out
    finally:
        wb.close()


def _archivos_en(carpeta: Path, profundidad: int = 3, maximo: int = 400) -> list[Path]:
    out: list[Path] = []
    pendientes = [(carpeta, 0)]
    while pendientes and len(out) < maximo:
        d, n = pendientes.pop(0)
        try:
            hijos = sorted(d.iterdir())
        except OSError:
            continue
        for h in hijos:
            if h.name.startswith(("~$", ".")):
                continue
            if h.is_dir():
                if n < profundidad and h.name.lower() != "respaldos":
                    pendientes.append((h, n + 1))
            elif h.suffix.lower() in EXTENSIONES:
                out.append(h)
    return out


def buscar_informes(ruta_matriz: str | Path) -> tuple[list[Path], list[str], bool]:
    """Los informes con los que se trabajó esta matriz: (encontrados, nombres que no aparecen, anotados).
    Primero los anotados en la hoja oculta (si se movieron, se buscan por nombre en la carpeta de la
    matriz y en Documentos). Si la matriz no tiene esa hoja (llenada antes o a mano), se devuelven los
    Word/PDF de la carpeta de la matriz para ver cuáles están en ella."""
    ruta_matriz = Path(ruta_matriz)
    anotados = informes_anotados(ruta_matriz)
    carpetas = [ruta_matriz.parent]
    try:
        carpetas.append(rutas.carpeta_trabajo())
    except Exception:  # noqa: BLE001
        pass
    if not anotados:
        return _archivos_en(ruta_matriz.parent, 2, 150), [], False
    encontrados, faltan = [], []
    cerca: list[Path] | None = None
    for e in anotados:
        p = Path(e["ruta"])
        if not p.is_file():
            if cerca is None:
                cerca = [x for c in carpetas for x in _archivos_en(c)]
            p = next((x for x in cerca if x.name == e["archivo"]), None)
        if p is None:
            faltan.append(e["archivo"])
        elif p not in encontrados:
            encontrados.append(p)
    return encontrados, faltan, True


def letra(i: int) -> str:
    return get_column_letter(i + 1)


# ------------------------------------------------------------------ vista previa de toda la matriz
def leer_filas(ruta: str | Path) -> list[tuple[int, list]]:
    """Las filas que ya tiene la matriz: (número de fila en Excel, valores de A..AB)."""
    wb = openpyxl.load_workbook(str(ruta))
    try:
        ws = _hoja(wb)
        fin = _ultima_fila_datos(ws)
        out = []
        for r in range(PRIMERA, fin + 1):
            if _usada(ws, r):
                vals = [ws.cell(r, c).value for c in range(1, 29)]
                vals = [(v.date() if isinstance(v, dt.datetime) else v) for v in vals]
                out.append((r, vals))
        return out
    finally:
        wb.close()


def filas_destino(ruta: str | Path, cuantas: int) -> list[int]:
    """En qué filas del Excel caerían `cuantas` filas nuevas (las primeras libres; si se acaban, debajo)."""
    wb = openpyxl.load_workbook(str(ruta))
    try:
        ws = _hoja(wb)
        fin = _ultima_fila_datos(ws)
        libres = [r for r in range(PRIMERA, fin + 1) if not _usada(ws, r)]
    finally:
        wb.close()
    while len(libres) < cuantas:
        fin += 1
        libres.append(fin)
    return libres[:cuantas]


def resumen(estados: list[str]) -> str:
    """Lo mismo que calcula la fila 6 del Excel."""
    n = len(estados)
    c = {e: sum(1 for x in estados if x == e) for e in ("Cumplida", "Parcial", "Pendiente", "No aplica")}
    aplican = n - c["No aplica"]
    pct = f"{round(100 * c['Cumplida'] / aplican)}%" if aplican > 0 else "—"
    return (f"Obligaciones: {n} · Cumplidas: {c['Cumplida']} · Parciales: {c['Parcial']} · "
            f"Pendientes: {c['Pendiente']} · No aplica: {c['No aplica']} · % de cumplimiento: {pct}")
