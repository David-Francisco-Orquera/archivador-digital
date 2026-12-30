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

from salida.generados import carpetaGenerada, esGenerado
from salida.paquete_cierre import (COPIA, SUFIJO_CARPETA, DocPaquete, analizarPdfs, armarChecklist,
                                   cargarReglas, fechaCorta, rangos)

CUARENTENA = "_REPETIDOS_cuarentena"
NOMBRE_INVENTARIO = "INVENTARIO_CARPETA.xlsx"
SALTAR_CARPETAS = {CUARENTENA.lower(), "$recycle.bin", "system volume information"}
SALTAR_ARCHIVOS = {"desktop.ini", "thumbs.db", ".ds_store"}
_ES_CONVENIO = re.compile(r"^\s*\d{1,4}\s*-\s*[A-Za-z].*20\d\d")
NUEVO = "[NUEVO] "
REGISTRO_ORDEN = "_ORDEN_registro.csv"
# subcarpetas de David: 00 control (Excel maestro), 01 habilitantes (todos los documentos),
# 05 financiero (expedientes de Financiero tal como llegan), 06 campo (fotos, actas de visitas),
# 09 informe de cierre (informes, versiones e indices). Lo demas es para ordenar.
CARPETAS = {"00": "00_CONTROL", "01": "01_HABILITANTES", "05": "05_FINANCIERO", "06": "06_CAMPO",
            "09": "09_INFORME_CIERRE"}
PROTEGIDAS = {"00_", "05_", "06_", "09_"}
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
    rutas: dict = field(default_factory=dict)          # nombre en el inventario -> ruta real
    ya_tenias: list = field(default_factory=list)      # (nuevo, donde ya esta) archivos identicos
    propuesta: list = field(default_factory=list)      # acciones de proponerOrden (las muestra la pantalla)
    omitidos: list = field(default_factory=list)       # PDF que el usuario salto (no se leyeron)
    errores: dict = field(default_factory=dict)        # PDF que no se pudieron leer -> motivo (no van en omitidos)
    vacias: list = field(default_factory=list)         # carpetas vacías (relativas) que se pueden quitar
    # carpetas cuyo contenido entero ya está en otro lado: (carpeta, dónde está, n.º archivos)
    carpetas_repetidas: list = field(default_factory=list)

    def donde(self, d: DocPaquete) -> str:
        return f"{d.pdf} pág. {d.pags}"

    def porId(self) -> dict[str, DocPaquete]:
        return {d.id: d for d in self.docs}


def _esEstandar(rel: Path) -> bool:
    """Las subcarpetas numeradas de David (00_CONTROL, 01_HABILITANTES...) no se quitan aunque estén vacías."""
    return len(rel.parts) == 1 and bool(re.match(r"^\d{2}_", rel.parts[0]))


MAX_HUELLA_OTROS = 300 * 1024 * 1024   # Word, Excel, fotos: más grandes que esto no se comparan


def _otrosIdenticos(inv: "Inventario", cancelado=None) -> None:
    """Word, Excel, fotos... idénticos byte a byte: sobra el que está más desordenado."""
    por_tam: dict[tuple, list[str]] = {}
    for nombre, tam, _ in inv.otros:
        if 0 < tam <= MAX_HUELLA_OTROS:   # mismo tamaño y mismo tipo de archivo
            por_tam.setdefault((tam, Path(nombre).suffix.lower()), []).append(nombre)
    for (tam, _ext), nombres in por_tam.items():
        if len(nombres) < 2:
            continue
        grupos: dict[str, list[str]] = {}
        for n in nombres:
            if cancelado and cancelado():
                from ocr.procesador import CanceladoPorUsuario
                raise CanceladoPorUsuario()
            try:
                grupos.setdefault(_huella(inv.carpeta / n), []).append(n)
            except OSError:
                continue
        for iguales in grupos.values():
            if len(iguales) < 2:
                continue
            iguales.sort(key=rango)
            for n in iguales[1:]:
                inv.repetidos.append(Repetido(n, iguales[0], "archivo idéntico", tam))


def _carpetasRepetidas(inv: "Inventario") -> None:
    """Carpetas que solo tienen archivos repetidos (todo ya está en otra parte): «DOCUMENTOS
    ESCANEADOS (2)», una copia vieja de 01_HABILITANTES… Se informa la de más arriba."""
    sobra = {x.quitar: x.conservar for x in inv.repetidos}
    archivos = [r for r in inv.rutas if not r.startswith(NUEVO)] + [n for n, _, _ in inv.otros]
    por_carpeta: dict[Path, list[str]] = {}
    for a in archivos:
        for padre in list(Path(a).parents)[:-1]:   # todas las carpetas que lo contienen (sin la raíz)
            por_carpeta.setdefault(padre, []).append(a)
    halladas: list[Path] = []
    for c in sorted(por_carpeta, key=lambda x: len(x.parts)):
        if any(h in c.parents for h in halladas):
            continue
        lista = por_carpeta[c]
        if len(lista) >= 2 and all(a in sobra for a in lista):   # con 1 archivo basta su fila
            donde = sorted({str(Path(sobra[a].split("; ")[0]).parent) for a in lista})
            if all(Path(d) != c and c not in Path(d).parents for d in donde):
                halladas.append(c)
                inv.carpetas_repetidas.append((str(c), "; ".join(donde[:3]) + (" …" if len(donde) > 3 else ""),
                                               len(lista)))


def inventariar(carpeta: str | Path, config: dict, cache_ruta: str | Path | None = None,
                avance: Callable[[str], None] | None = None, cancelado: Callable[[], bool] | None = None,
                reglas: dict | None = None, nuevos: list[str | Path] | None = None,
                progreso=None, saltar=None) -> Inventario:
    """nuevos: PDF que llegaron (otro expediente, lo que separo el Archivador...) para cruzarlos con lo
    que ya tiene el convenio: van al final, asi lo repetido son ellos y no lo que ya esta."""
    from salida.escaneado import CacheOcr
    from salida.lote import listarPdfs

    carpeta = Path(carpeta)
    avance = avance or (lambda t: None)
    reglas = reglas or cargarReglas()
    inv = Inventario(convenio=numeroConvenio(carpeta.name), carpeta=carpeta)

    pdfs: list[Path] = []
    for raiz, dirs, archivos in os.walk(carpeta):
        # lo que armó el programa (ENTREGA_…, …_QUIPUX, cuarentenas, reemplazados) no es
        # expediente: no se lee ni cuenta como repetido (David 2026-12-30)
        dirs[:] = sorted(d for d in dirs if d.lower() not in SALTAR_CARPETAS and not d.endswith(SUFIJO_CARPETA)
                         and not carpetaGenerada(d))
        r = Path(raiz)
        if r != carpeta and not dirs and not archivos and not _esEstandar(r.relative_to(carpeta)):
            inv.vacias.append(str(r.relative_to(carpeta)))
        for nom in sorted(archivos):
            if nom.lower() in SALTAR_ARCHIVOS or nom.startswith("~$") or nom.startswith(REGISTRO_ORDEN[:7]):
                continue
            ruta = Path(raiz) / nom
            # el informe, los índices y el maestro (en PDF) solo se listan: no son documentos
            if ruta.suffix.lower() == ".pdf" and not esGenerado(ruta, carpeta):
                pdfs.append(ruta)
            else:
                try:
                    st = ruta.stat()
                    inv.otros.append((str(ruta.relative_to(carpeta)), st.st_size, st.st_mtime))
                except OSError:
                    pass
    rel = {p: str(p.relative_to(carpeta)) for p in pdfs}
    pdfs.sort(key=lambda p: rango(rel[p]))
    for p in listarPdfs(nuevos or []):
        if p in rel or carpeta in p.parents:
            continue
        nombre, k = NUEVO + p.name, 2
        while nombre in rel.values():
            nombre, k = f"{NUEVO}{p.stem} ({k}){p.suffix}", k + 1
        rel[p] = nombre
        pdfs.append(p)
    inv.rutas = {r: p for p, r in rel.items()}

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
            if not rel[p].startswith(NUEVO):
                inv.repetidos.append(Repetido(rel[p], rel[por_huella[h]], "archivo idéntico", p.stat().st_size))
            else:
                inv.ya_tenias.append((rel[p], rel[por_huella[h]]))
        else:
            por_huella[h] = p
            unicos.append(p)
    _otrosIdenticos(inv, cancelado)
    if not unicos:
        inv.checklist = armarChecklist([], reglas)
        _carpetasRepetidas(inv)
        return inv

    # 2) leer, separar documentos y buscar copias entre archivos
    cache = CacheOcr(Path(cache_ruta) if cache_ruta else None)
    a = analizarPdfs(unicos, config, cache, reglas, avance, cancelado, nombrar=lambda p: rel[p],
                     progreso=progreso, saltar=saltar)
    inv.errores = {rel[p]: m for p, m in a["errores"].items()}
    inv.omitidos = [rel[p] for p in a["omitidos"] if p not in a["errores"]]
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
        if nombre.startswith(NUEVO) or Path(nombre).parts[0][:3] in PROTEGIDAS:
            continue    # lo nuevo se informa aparte; financiero, campo, control y cierre no se vacian
        if otros and nombre not in otros:
            ruta = carpeta / nombre
            inv.repetidos.append(Repetido(nombre, "; ".join(sorted(otros)), "su contenido ya está en otro archivo",
                                          ruta.stat().st_size if ruta.exists() else 0))
    _carpetasRepetidas(inv)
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
              + (f"{len(inv.carpetas_repetidas)} carpeta(s) repetida(s) (ver hoja Repetidos), "
                 if inv.carpetas_repetidas else "") +
              f"{len(inv.otros)} archivos de otro tipo (no se tocan)."
              + (f" OMITIDOS (los saltó el usuario, no se revisaron): {'; '.join(inv.omitidos)}." if inv.omitidos else "")
              + (f" NO SE PUDIERON LEER: {'; '.join(f'{k} ({m})' for k, m in inv.errores.items())}."
                 if inv.errores else "")])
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
    for x in inv.omitidos:
        partes = Path(x).parts
        d.append(["—", str(Path(*partes[:-1])) if len(partes) > 1 else "(raíz)", partes[-1], "", "", "", "", None,
                  "Omitido", "lo saltó el usuario: no se revisó (vuelva a Revisar sin saltarlo)"])
        d.cell(row=d.max_row, column=9).fill = PatternFill("solid", fgColor="FFEB9C")
    for x, motivo in inv.errores.items():
        partes = Path(x).parts
        d.append(["—", str(Path(*partes[:-1])) if len(partes) > 1 else "(raíz)", partes[-1], "", "", "", "", None,
                  "No se pudo leer", motivo + ": revíselo a mano (si está vacío, se puede borrar)"])
        d.cell(row=d.max_row, column=9).fill = PatternFill("solid", fgColor="FFC7CE")
    d.freeze_panes = "A2"
    d.auto_filter.ref = f"A1:J{max(d.max_row, 1)}"

    rp = hoja(wb, "Repetidos", [("Archivo que sobra", 55), ("Ya está en", 55), ("Por qué", 32), ("Tamaño KB", 11)])
    for x in inv.repetidos:
        rp.append([x.quitar, x.conservar, x.motivo, round(x.tam / 1024)])
    if not inv.repetidos:
        rp.append(["(no hay archivos repetidos)"])
    if inv.carpetas_repetidas:
        rp.append([])
        rp.append(["CARPETAS REPETIDAS (todo lo que tienen ya está en otra carpeta)"])
        rp.cell(row=rp.max_row, column=1).font = Font(bold=True)
        for c, donde, n in inv.carpetas_repetidas:
            rp.append([c + "\\", donde, f"carpeta repetida: sus {n} archivo(s) ya están", None])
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


# ---------------------------------------------------------------------- propuesta de orden
SEPARAR, MOVER, COPIAR, CUARENTENA_ACCION, YA_ESTA = "Separar", "Mover", "Copiar", "Cuarentena", "Ya lo tienes"
QUITAR_VACIA = "Quitar carpeta vacía"
__all__ = ["rangos"]  # rangos se usa desde la pantalla
_FOTOS = {".jpg", ".jpeg", ".png", ".heic", ".gif", ".bmp", ".tif", ".tiff", ".mp4", ".mov", ".3gp"}
_CIERRE = re.compile(r"(?i)informe|indice|índice|entrega|liquidaci|cierre")
_MAESTRO = re.compile(r"(?i)registro[\s_-]*maestro")


@dataclass
class Accion:
    tipo: str               # Separar / Mover / Copiar / Cuarentena / Ya lo tienes
    origen: str             # nombre en el inventario (relativo, o "[NUEVO] archivo.pdf")
    destino: str            # relativo a la carpeta del convenio ("" si no se copia)
    motivo: str
    paginas: list[int] = field(default_factory=list)   # 0-based, para Separar
    marcada: bool = True
    repetido: Repetido | None = None


def carpetaReal(carpeta: Path, codigo: str) -> str:
    """La subcarpeta que ya tiene el usuario con ese numero (01_HABILITANTES...), o la estandar."""
    if carpeta.is_dir():
        for c in sorted(carpeta.iterdir()):
            if c.is_dir() and c.name.startswith(codigo + "_"):
                return c.name
    return CARPETAS[codigo]


def nombreDocumento(d: DocPaquete) -> str:
    from salida.pdf_capa_texto import sanearNombre
    return sanearNombre(f"{d.fecha or 'SIN_FECHA'}_{d.tipo}_{d.numero or 'SIN_NUMERO'}") + ".pdf"


def _libre(carpeta: Path, rel: str, usados: set[str]) -> str:
    base, ext = os.path.splitext(rel)
    cand, n = rel, 2
    while (carpeta / cand).exists() or cand.lower() in usados:
        cand, n = f"{base}_({n}){ext}", n + 1
    usados.add(cand.lower())
    return cand


def _en(rel: str) -> str:
    """Subcarpeta de primer nivel donde esta (o "" si esta suelto en la raiz o es nuevo)."""
    partes = Path(rel).parts
    return partes[0] if len(partes) > 1 and not rel.startswith(NUEVO) else ""


def proponerOrden(inv: Inventario, financiero: bool = False, aprendido=None) -> list[Accion]:
    """Que hacer para que la carpeta quede como la ordena David. Nada se aplica sin que el
    usuario lo acepte. financiero: los PDF nuevos son un expediente de Financiero (el archivo
    entero va a 05_FINANCIERO, ademas de separar a 01 lo que no estaba)."""
    c = inv.carpeta
    hab, fin = carpetaReal(c, "01"), carpetaReal(c, "05")
    usados: set[str] = set()
    acciones: list[Accion] = []
    ids = inv.porId()

    # lo nuevo que ya estaba
    for nuevo, donde in inv.ya_tenias:
        acciones.append(Accion(YA_ESTA, nuevo, "", f"archivo idéntico a {donde}: no hace falta ponerlo", marcada=False))
    nuevos_pdf = [n for n in inv.pdfs if n.startswith(NUEVO)]
    for n in nuevos_pdf:
        if financiero:
            acciones.append(Accion(COPIAR, n, _libre(c, str(Path(fin) / n[len(NUEVO):]), usados),
                                   "expediente de Financiero: se guarda entero"))
        for d in inv.docs_por_pdf.get(n, []):
            if d.detalle == COPIA and d.copia_de in ids:
                o = ids[d.copia_de]
                acciones.append(Accion(YA_ESTA, f"{n} pág. {d.pags}", "",
                                       f"{d.titulo()}: ya está en {o.pdf} pág. {o.pags}", marcada=False))
            else:
                solo = len(inv.docs_por_pdf[n]) == 1
                acciones.append(Accion(COPIAR if solo else SEPARAR, n,
                                       _libre(c, str(Path(hab) / nombreDocumento(d)), usados),
                                       f"{d.titulo()}: no lo tenías", paginas=list(d.paginas)))

    # repetidos dentro de la carpeta -> cuarentena
    for x in inv.repetidos:
        acciones.append(Accion(CUARENTENA_ACCION, x.quitar, "", f"{x.motivo}; ya está en {x.conservar}",
                               marcada=x.motivo == "archivo idéntico", repetido=x))
    en_cuarentena = {x.quitar for x in inv.repetidos}

    # documentos fuera de su lugar
    for nombre in inv.pdfs:
        if nombre.startswith(NUEVO) or nombre in en_cuarentena:
            continue
        sub = _en(nombre)
        if sub.startswith("01_") or sub[:3] in {"00_", "06_", "09_"}:
            continue
        docs = [d for d in inv.docs_por_pdf.get(nombre, []) if d.detalle != COPIA]
        todos = inv.docs_por_pdf.get(nombre, [])
        if sub.startswith("05_"):
            # el expediente de Financiero se queda como llego; a 01 va una copia de cada documento
            for d in docs:
                acciones.append(Accion(SEPARAR if len(todos) > 1 else COPIAR, nombre,
                                       _libre(c, str(Path(hab) / nombreDocumento(d)), usados),
                                       f"{d.titulo()}: está solo en el expediente de Financiero",
                                       paginas=list(d.paginas)))
            continue
        if len(todos) == 1 and docs:
            acciones.append(Accion(MOVER, nombre, _libre(c, str(Path(hab) / nombreDocumento(docs[0])), usados),
                                   f"{docs[0].titulo()}: documento suelto fuera de {hab}"))
        else:
            for d in docs:
                acciones.append(Accion(SEPARAR, nombre, _libre(c, str(Path(hab) / nombreDocumento(d)), usados),
                                       f"{d.titulo()}: está dentro de un archivo de {len(todos)} documentos",
                                       paginas=list(d.paginas)))

    # otros archivos sueltos (Word, Excel, fotos) fuera de las carpetas
    for nombre, _, _ in inv.otros:
        if _en(nombre)[:3] in {"00_", "01_", "05_", "06_", "09_"} or nombre in en_cuarentena:
            continue
        p = Path(nombre)
        if _MAESTRO.search(p.stem) and p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
            destino, por = carpetaReal(c, "00"), "versión del Excel REGISTRO MAESTRO"
        elif p.suffix.lower() in _FOTOS:
            destino, por = carpetaReal(c, "06"), "foto o video (campo)"
        elif _CIERRE.search(p.stem) and p.suffix.lower() in (".docx", ".doc", ".xlsx", ".xls", ".md"):
            destino, por = carpetaReal(c, "09"), "informe, índice o entrega"
        elif aprendido is not None and aprendido.sugerirCarpeta(nombre)[0] in CARPETAS:
            cod, k, acuerdo = aprendido.sugerirCarpeta(nombre)
            destino = carpetaReal(c, cod)
            por = f"aprendido: {k} archivos parecidos están en {destino} ({round(acuerdo * 100)} %)"
        else:
            continue
        acciones.append(Accion(MOVER, nombre, _libre(c, str(Path(destino) / p.name), usados), por))

    # carpetas vacías (viejas o que quedaron así)
    for rel in inv.vacias:
        acciones.append(Accion(QUITAR_VACIA, rel, "", "carpeta vacía: no tiene nada adentro"))
    if aprendido is not None:
        aprendido.ajustar(acciones)
    return acciones


def aplicarOrden(inv: Inventario, acciones: list[Accion], aprendido=None) -> dict:
    """Aplica las acciones marcadas. Separar y Copiar crean archivos nuevos (el original no se
    toca); Mover y Cuarentena mueven. Todo queda en _ORDEN_registro.csv para deshacer."""
    import csv
    import shutil

    import pymupdf as fitz

    c = inv.carpeta
    hechas, fallas = [], []
    sesion = _dt.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    cuar = [a.repetido for a in acciones if a.marcada and a.tipo == CUARENTENA_ACCION and a.repetido]
    registro = []
    movidos_de: set[Path] = set()
    for a in acciones:
        if not a.marcada or a.tipo in (CUARENTENA_ACCION, YA_ESTA):
            continue
        origen = Path(inv.rutas.get(a.origen) or c / a.origen)
        if a.tipo == QUITAR_VACIA:
            try:
                origen.rmdir()   # solo si sigue vacía (rmdir no borra nada que tenga adentro)
                registro.append([sesion, QUITAR_VACIA, str(origen), ""])
                hechas.append(a)
            except OSError as e:
                fallas.append((a, f"{a.origen}: ya no está vacía o no se pudo quitar ({e.strerror or e})"))
            continue
        destino = c / a.destino
        try:
            destino.parent.mkdir(parents=True, exist_ok=True)
            if destino.exists():
                raise FileExistsError(f"ya existe {a.destino}")
            if a.tipo == SEPARAR:
                with fitz.open(str(origen)) as doc, fitz.open() as nuevo:
                    for i in a.paginas:
                        nuevo.insert_pdf(doc, from_page=i, to_page=i)
                    nuevo.save(str(destino), garbage=3, deflate=True)
            elif a.tipo == COPIAR:
                shutil.copy2(origen, destino)
            elif a.tipo == MOVER:
                shutil.move(str(origen), str(destino))
                movidos_de.add(origen.parent)
            registro.append([sesion, a.tipo, str(origen), str(destino)])
            hechas.append(a)
        except Exception as e:  # se informa y se sigue con lo demas
            fallas.append((a, str(e)))
    movidos, fallidos, _ = moverRepetidos(inv, cuar) if cuar else ([], [], [])
    movidos_de |= {(c / m).parent for m in movidos}
    # carpetas que quedaron vacías al sacar sus archivos (nunca las numeradas ni la del convenio)
    for d in sorted(movidos_de, key=lambda x: len(x.parts), reverse=True):
        while d != c and c in d.parents and not _esEstandar(d.relative_to(c)):
            try:
                if any(d.iterdir()):
                    break
                d.rmdir()
                registro.append([sesion, QUITAR_VACIA, str(d), ""])
            except OSError:
                break
            d = d.parent
    if aprendido is not None:
        aprendido.registrarDecisiones([a for a in acciones if a.tipo != YA_ESTA])
    if registro:
        ruta = c / REGISTRO_ORDEN
        nuevo = not ruta.exists()
        with open(ruta, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            if nuevo:
                w.writerow(["sesion", "accion", "origen", "destino"])
            w.writerows(registro)
    return {"hechas": hechas, "fallas": fallas + [(None, f"{r}: {m}") for r, m in fallidos],
            "cuarentena": movidos}


def deshacerUltimoOrden(carpeta: str | Path) -> tuple[int, list[str]]:
    """Deshace la ultima vez que se aplico el orden: borra lo que se creo (Separar/Copiar) y
    devuelve lo que se movio. La cuarentena se devuelve aparte."""
    import csv
    import shutil

    ruta = Path(carpeta) / REGISTRO_ORDEN
    if not ruta.exists():
        return 0, []
    with open(ruta, newline="", encoding="utf-8-sig") as f:
        filas = [x for x in csv.reader(f, delimiter=";")][1:]
    if not filas:
        return 0, []
    ultima = filas[-1][0]
    n, fallas = 0, []
    pendientes: list = []   # lo que no se pudo deshacer queda en el registro (revisión 2026-12-22)
    for fila in reversed([x for x in filas if x[0] == ultima]):
        sesion, accion, origen, destino = fila
        try:
            if accion == QUITAR_VACIA:
                Path(origen).mkdir(parents=True, exist_ok=True)
            elif accion == MOVER:
                if Path(origen).exists():
                    raise FileExistsError(f"ya hay otro archivo en {origen}")
                Path(origen).parent.mkdir(parents=True, exist_ok=True)
                shutil.move(destino, origen)
            elif Path(destino).exists():
                Path(destino).unlink()
            n += 1
        except Exception as e:
            fallas.append(f"{Path(destino).name}: {e}")
            pendientes.append(fila)
    resto = [x for x in filas if x[0] != ultima] + list(reversed(pendientes))
    with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["sesion", "accion", "origen", "destino"])
        w.writerows(resto)
    if not resto:
        ruta.unlink()
    return n, fallas


def hayOrdenParaDeshacer(carpeta: str | Path) -> bool:
    return (Path(carpeta) / REGISTRO_ORDEN).exists()
