"""Revisar y ordenar la carpeta de trabajo de un convenio (pantalla 9).

David guarda cada convenio en una carpeta (CONVENIOS\\33-PSM-2020_AMBUQUI o
CONVENIOS\\PARROQUIA_LA_CAROLINA\\29-PSM-2020_LA_CAROLINA) con subcarpetas (00_CONTROL,
01_HABILITANTES, 05_FINANCIERO...), escaneados grandes y archivos de analisis.

Este modulo:
  - encuentra las carpetas de convenio (una, o todas dentro de CONVENIOS),
  - lee todos los PDF (texto o OCR con cache), separa los documentos y los compara entre si,
  - dice que tiene (checklist A01-A13 y documentos, con archivo y pagina), que esta repetido
    (archivo identico, o archivo cuyo contenido ya esta en otro lado) y que falta,
  - escribe <NRO>_INVENTARIO_CARPETA.xlsx (en 00_CONTROL si existe),
  - mueve lo repetido a _REPETIDOS_cuarentena (con registro para devolverlo, o borrarlo
    para siempre cuando el usuario decida). Nunca borra nada por su cuenta.
Los Word, Excel y demas archivos de analisis solo se listan: no se tocan.
"""
from __future__ import annotations

import datetime as _dt
import hashlib
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from salida.paquete_cierre import (COPIA, SUFIJO_CARPETA, DocPaquete, analizarPdfs, armarChecklist,
                                   cargarReglas, fechaCorta)

CUARENTENA = "_REPETIDOS_cuarentena"
NOMBRE_INVENTARIO = "INVENTARIO_CARPETA.xlsx"
SALTAR_CARPETAS = {CUARENTENA.lower(), "$recycle.bin", "system volume information"}
SALTAR_ARCHIVOS = {"desktop.ini", "thumbs.db", ".ds_store"}
_ES_CONVENIO = re.compile(r"^\s*\d{1,4}\s*-\s*[A-Za-z].*20\d\d")
_COPIA_EN_NOMBRE = re.compile(r"(\s-\s*copia|\bcopia\b|\bcopy\b|\(\d{1,2}\)\s*$)", re.I)


# ---------------------------------------------------------------------- convenios
def esConvenio(nombre: str) -> bool:
    return bool(_ES_CONVENIO.match(nombre))


def numeroConvenio(nombre: str) -> str:
    """'33-PSM-2020_AMBUQUI' -> '33-PSM-2020'; '31- PCIS-2020-1246-M_LITA' -> '31-PCIS-2020-1246-M'."""
    return re.sub(r"\s+", "", nombre.split("_")[0]).strip("-") or nombre


def _saltar(ruta: Path) -> bool:
    return any(p.lower() in SALTAR_CARPETAS or p.endswith(SUFIJO_CARPETA) for p in ruta.parts)


def buscarConvenios(raiz: str | Path, profundidad: int = 3) -> list[Path]:
    """La carpeta misma si es de un convenio; si no, las de convenio que tenga adentro
    (tambien dentro de PARROQUIA_...)."""
    raiz = Path(raiz)
    if esConvenio(raiz.name):
        return [raiz]
    hallados: list[Path] = []

    def bajar(c: Path, nivel: int):
        try:
            hijos = sorted(x for x in c.iterdir() if x.is_dir())
        except OSError:
            return
        for h in hijos:
            if h.name.lower() in SALTAR_CARPETAS or h.name.endswith(SUFIJO_CARPETA):
                continue
            if esConvenio(h.name):
                hallados.append(h)
            elif nivel < profundidad:
                bajar(h, nivel + 1)
    bajar(raiz, 1)
    return hallados


def rango(rel: str) -> tuple:
    """Que copia se conserva: primero las subcarpetas numeradas (01_HABILITANTES...), despues
    otras subcarpetas, al final lo suelto en la raiz; sin 'copia' ni '(2)' en el nombre."""
    partes = Path(rel).parts
    numerada = len(partes) > 1 and bool(re.match(r"^\d{2}_", partes[0]))
    sub = len(partes) > 1
    return (0 if numerada else 1 if sub else 2, bool(_COPIA_EN_NOMBRE.search(Path(rel).stem)), len(partes), rel.lower())


def _huella(ruta: Path) -> str:
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(1 << 20), b""):
            h.update(bloque)
    return h.hexdigest()


# ---------------------------------------------------------------------- inventario
@dataclass
class Repetido:
    quitar: str              # ruta relativa del archivo que sobra
    conservar: str           # donde ya esta
    motivo: str
    tam: int = 0


@dataclass
class Inventario:
    convenio: str
    carpeta: Path
    docs: list[DocPaquete] = field(default_factory=list)
    checklist: list[dict] = field(default_factory=list)
    repetidos: list[Repetido] = field(default_factory=list)
    otros: list[tuple[str, int, float]] = field(default_factory=list)
    pdfs: list[str] = field(default_factory=list)
    paginas: int = 0
    docs_por_pdf: dict = field(default_factory=dict)
    excel: Path | None = None

    def donde(self, d: DocPaquete) -> str:
        return f"{d.pdf} pág. {d.pags}"

    def porId(self) -> dict[str, DocPaquete]:
        return {d.id: d for d in self.docs}


def inventariar(carpeta: str | Path, config: dict, cache_ruta: str | Path | None = None,
                avance: Callable[[str], None] | None = None, cancelado: Callable[[], bool] | None = None,
                reglas: dict | None = None) -> Inventario:
    from salida.escaneado import CacheOcr

    carpeta = Path(carpeta)
    avance = avance or (lambda t: None)
    reglas = reglas or cargarReglas()
    inv = Inventario(convenio=numeroConvenio(carpeta.name), carpeta=carpeta)

    pdfs: list[Path] = []
    for raiz, dirs, archivos in os.walk(carpeta):
        dirs[:] = sorted(d for d in dirs if d.lower() not in SALTAR_CARPETAS and not d.endswith(SUFIJO_CARPETA))
        for nom in sorted(archivos):
            if nom.lower() in SALTAR_ARCHIVOS or nom.startswith("~$"):
                continue
            ruta = Path(raiz) / nom
            if ruta.suffix.lower() == ".pdf":
                pdfs.append(ruta)
            else:
                try:
                    st = ruta.stat()
                    inv.otros.append((str(ruta.relative_to(carpeta)), st.st_size, st.st_mtime))
                except OSError:
                    pass
    rel = {p: str(p.relative_to(carpeta)) for p in pdfs}
    pdfs.sort(key=lambda p: rango(rel[p]))

    # 1) archivos identicos (byte a byte): se lee solo uno
    unicos, por_huella = [], {}
    for k, p in enumerate(pdfs, start=1):
        if cancelado and cancelado():
            from ocr.procesador import CanceladoPorUsuario
            raise CanceladoPorUsuario()
        avance(f"Comparando archivos {k}/{len(pdfs)}…")
        try:
            h = _huella(p)
        except OSError:
            continue
        if h in por_huella:
            inv.repetidos.append(Repetido(rel[p], rel[por_huella[h]], "archivo idéntico", p.stat().st_size))
        else:
            por_huella[h] = p
            unicos.append(p)
    if not unicos:
        inv.checklist = armarChecklist([], reglas)
        return inv

    # 2) leer, separar documentos y buscar copias entre archivos
    cache = CacheOcr(Path(cache_ruta) if cache_ruta else None)
    a = analizarPdfs(unicos, config, cache, reglas, avance, cancelado, nombrar=lambda p: rel[p])
    inv.docs, inv.pdfs, inv.paginas = a["docs"], a["nombres"], a["paginas"]
    inv.checklist = armarChecklist(inv.docs, reglas)
    for d in inv.docs:
        inv.docs_por_pdf.setdefault(d.pdf, []).append(d)

    # 3) archivo cuyo contenido entero ya esta en otro archivo
    ids = inv.porId()
    for nombre in inv.pdfs:
        propios = inv.docs_por_pdf.get(nombre, [])
        if not propios or any(d.detalle != COPIA for d in propios):
            continue
        otros = {ids[d.copia_de].pdf for d in propios if d.copia_de in ids}
        if otros and nombre not in otros:
            ruta = carpeta / nombre
            inv.repetidos.append(Repetido(nombre, "; ".join(sorted(otros)), "su contenido ya está en otro archivo",
                                          ruta.stat().st_size if ruta.exists() else 0))
    return inv


def estadoDoc(inv: Inventario, d: DocPaquete) -> tuple[str, str]:
    """(estado, nota) de un documento para el Excel y la pantalla."""
    ids = inv.porId()
    if d.detalle == COPIA and d.copia_de in ids:
        o = ids[d.copia_de]
        return "Repetido", f"ya está en {o.pdf} pág. {o.pags}"
    en_archivo = len(inv.docs_por_pdf.get(d.pdf, []))
    if en_archivo > 1:
        return "Único", f"dentro de un archivo con {en_archivo} documentos (se puede separar)"
    return "Único", ""


# ---------------------------------------------------------------------- Excel
def rutaExcel(inv: Inventario) -> Path:
    control = next((c for c in inv.carpeta.iterdir() if c.is_dir() and c.name.upper().startswith("00_CONTROL")), None) \
        if inv.carpeta.is_dir() else None
    base = re.sub(r'[\\/:*?"<>|]', "-", inv.convenio)
    return (control or inv.carpeta) / f"{base}_{NOMBRE_INVENTARIO}"


def escribirInventario(inv: Inventario, ruta: Path | None = None, hoy: _dt.datetime | None = None) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    hoy = hoy or _dt.datetime.now()
    ruta = ruta or rutaExcel(inv)
    azul, blanco = PatternFill("solid", fgColor="305496"), Font(bold=True, color="FFFFFF")
    colores = {"Está": "C6EFCE", "Solo citado": "FFEB9C", "No hallado": "FFC7CE",
               "Repetido": "FCE4D6", "Único": "FFFFFF"}

    def hoja(wb, titulo, columnas, primera=False):
        h = wb.active if primera else wb.create_sheet(titulo)
        h.title = titulo
        h.append([t for t, _ in columnas])
        for i, (_, ancho) in enumerate(columnas, start=1):
            c = h.cell(row=h.max_row, column=i)
            c.font, c.fill = blanco, azul
            h.column_dimensions[c.column_letter].width = ancho
        return h

    wb = Workbook()
    r = wb.active
    r.title = "Resumen"
    r.append([f"Inventario de la carpeta del convenio {inv.convenio}"])
    r["A1"].font = Font(bold=True, size=13)
    r.append([f"{inv.carpeta}  ·  revisado el {hoy:%d/%m/%Y %H:%M}  ·  {len(inv.pdfs)} PDF leídos, "
              f"{inv.paginas} páginas, {len(inv.docs)} documentos, {len(inv.repetidos)} archivos repetidos, "
              f"{len(inv.otros)} archivos de otro tipo (no se tocan)."])
    r.append(["Automático: verificar. «Está» = el documento está en la carpeta; «Solo citado» = otro documento "
              "lo menciona pero no se encontró; «No hallado» = falta."])
    r.append([])
    r.append(["ID", "Documento del checklist", "Estado", "Dónde está"])
    for i, ancho in enumerate((6, 50, 14, 90), start=1):
        c = r.cell(row=r.max_row, column=i)
        c.font, c.fill = blanco, azul
        r.column_dimensions[c.column_letter].width = ancho
    ids = inv.porId()
    for c in inv.checklist:
        corto = c["corto"]
        if c["estado"] == "Está":
            lugar = "; ".join(inv.donde(ids[x.strip()]) for x in corto.split(",") if x.strip() in ids)
        elif c["estado"] == "Solo citado":
            lugar = "citado en " + "; ".join(inv.donde(ids[x.strip()]) for x in
                                             corto.replace("citado en", "").split(",") if x.strip() in ids)
        else:
            lugar = ""
        r.append([c["id"], c["nombre"], c["estado"], lugar])
        r.cell(row=r.max_row, column=3).fill = PatternFill("solid", fgColor=colores[c["estado"]])
        r.cell(row=r.max_row, column=4).alignment = Alignment(wrap_text=True, vertical="top")

    d = hoja(wb, "Documentos", [("ID", 6), ("Carpeta", 24), ("Archivo", 40), ("Págs.", 9), ("Tipo", 26),
                                ("Número", 26), ("Fecha", 11), ("Monto mayor USD", 15), ("Estado", 11),
                                ("Nota", 60)])
    for x in inv.docs:
        estado, nota = estadoDoc(inv, x)
        partes = Path(x.pdf).parts
        mayor = max((m.valor for m in x.montos if m.con_moneda), default=None)
        d.append([x.id, str(Path(*partes[:-1])) if len(partes) > 1 else "(raíz)", partes[-1], x.pags, x.tipo,
                  x.numero, fechaCorta(x.fecha), mayor, estado, nota])
        d.cell(row=d.max_row, column=8).number_format = "#,##0.00"
        d.cell(row=d.max_row, column=9).fill = PatternFill("solid", fgColor=colores[estado])
    d.freeze_panes = "A2"
    d.auto_filter.ref = f"A1:J{max(d.max_row, 1)}"

    rp = hoja(wb, "Repetidos", [("Archivo que sobra", 55), ("Ya está en", 55), ("Por qué", 32), ("Tamaño KB", 11)])
    for x in inv.repetidos:
        rp.append([x.quitar, x.conservar, x.motivo, round(x.tam / 1024)])
    if not inv.repetidos:
        rp.append(["(no hay archivos repetidos)"])
    rp.freeze_panes = "A2"

    o = hoja(wb, "Otros archivos", [("Archivo", 70), ("Tamaño KB", 11), ("Modificado", 17)])
    for nombre, tam, mtime in sorted(inv.otros):
        o.append([nombre, round(tam / 1024), _dt.datetime.fromtimestamp(mtime).strftime("%d/%m/%Y %H:%M")])
    o.freeze_panes = "A2"

    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    inv.excel = ruta
    return ruta


def escribirResumenGeneral(inventarios: list[Inventario], ruta: Path, hoy: _dt.datetime | None = None) -> Path:
    """Una fila por convenio con el estado de A01-A13 (cuando se revisa CONVENIOS entera)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    hoy = hoy or _dt.datetime.now()
    wb = Workbook()
    h = wb.active
    h.title = "Convenios"
    ids = [c["id"] for c in (inventarios[0].checklist if inventarios else [])]
    h.append(["Convenio", "Carpeta", "PDF", "Págs.", "Docs.", "Repetidos", "Faltan"] + ids + ["Inventario"])
    for c in h[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="305496")
    colores = {"Está": "C6EFCE", "Solo citado": "FFEB9C", "No hallado": "FFC7CE"}
    corto = {"Está": "Sí", "Solo citado": "Citado", "No hallado": "No"}
    for inv in inventarios:
        faltan = sum(c["estado"] != "Está" for c in inv.checklist)
        h.append([inv.convenio, str(inv.carpeta), len(inv.pdfs), inv.paginas, len(inv.docs), len(inv.repetidos),
                  faltan] + [corto[c["estado"]] for c in inv.checklist] + [str(inv.excel or "")])
        for k, c in enumerate(inv.checklist):
            h.cell(row=h.max_row, column=8 + k).fill = PatternFill("solid", fgColor=colores[c["estado"]])
    for col, ancho in zip("ABCDEFG", (22, 50, 6, 7, 7, 10, 7)):
        h.column_dimensions[col].width = ancho
    h.freeze_panes = "C2"
    h.append([])
    h.append([f"Revisado el {hoy:%d/%m/%Y %H:%M}. Automático: verificar en el inventario de cada convenio."])
    wb.save(ruta)
    return ruta


# ---------------------------------------------------------------------- cuarentena
def moverRepetidos(inv: Inventario, cuales: list[Repetido]) -> tuple[list[str], list[tuple[str, str]], list[str]]:
    """Mueve los archivos que sobran a <convenio>\\_REPETIDOS_cuarentena\\<fecha>\\ con registro
    (mismo formato que Quitar Repetidos: se devuelven o se borran para siempre desde ahi)."""
    from herramientas import repetidos_motor as rm

    pares = []
    for x in cuales:
        a = inv.carpeta / x.quitar
        queda = inv.carpeta / x.conservar.split("; ")[0]
        try:
            st = a.stat()
        except OSError:
            continue
        pares.append((rm.Archivo(str(a), st.st_size, st.st_mtime, str(inv.carpeta), 0),
                      rm.Archivo(str(queda), 0, 0, str(inv.carpeta), 0)))
    movidos, fallidos, sesiones = rm.mover_a_cuarentena(pares)
    return [os.path.relpath(m.ruta, inv.carpeta) for m in movidos], fallidos, sesiones


def sesionesCuarentena(carpeta: str | Path) -> list[tuple[Path, int, int]]:
    """(carpeta de la sesion, archivos, bytes) de cada vez que se movio algo a cuarentena."""
    from herramientas import repetidos_motor as rm
    base = Path(carpeta) / CUARENTENA
    if not base.is_dir():
        return []
    salida = []
    for s in sorted(base.iterdir()):
        if s.is_dir():
            n, b = rm.contar_sesion(str(s))
            salida.append((s, n, b))
    return salida


def devolverCuarentena(carpeta: str | Path) -> tuple[int, list]:
    from herramientas import repetidos_motor as rm
    total, fallos = 0, []
    for s, _, _ in sesionesCuarentena(carpeta):
        n, f = rm.restaurar_sesion(str(s))
        total += n
        fallos += f
        if not f and rm.contar_sesion(str(s))[0] == 0:
            rm.borrar_sesion_definitivo(str(s))
    return total, fallos


def borrarCuarentena(carpeta: str | Path) -> int:
    """Borra PARA SIEMPRE lo que esta en la cuarentena del convenio (la pantalla pide confirmar)."""
    from herramientas import repetidos_motor as rm
    n = 0
    for s, k, _ in sesionesCuarentena(carpeta):
        rm.borrar_sesion_definitivo(str(s))
        n += k
    return n
