"""Tablero de un convenio (pantalla Inicio, pedido de David 2026-12-07).

Mira la carpeta del convenio (y la carpeta <convenio>_PAQUETE_CIERRE de al lado) y dice qué
pasos del cierre ya están hechos según los archivos que dejó cada pantalla, cuál sigue y en
qué pantalla se hace. Solo lee: no crea ni mueve nada.
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path

from salida.paquete_cierre import SUFIJO_CARPETA

PROFUNDIDAD = 4   # subcarpetas que se miran dentro del convenio
# 179-GPI-PS-2020, 33-PSM-2020; en carpetas suele seguir "_PARROQUIA" (el _ cuenta como letra
# para \b, por eso aquí se usan bordes propios)
_NRO = re.compile(r"(?<![0-9A-Z])\d{1,4}-(?:[A-Z]{2,6}-){1,3}20\d\d(?!\d)")
_SALTAR = ("_repetidos", "_cuarentena", "_reemplazados", "_originales")


@dataclass
class Paso:
    clave: str            # identificador
    etapa: str            # PREPARAR / ANALIZAR / ENTREGAR
    titulo: str
    pantalla: str         # clave de la pantalla donde se hace
    para_que: str         # qué hace, en una línea
    necesita: str
    sale: str
    opcional: bool = False
    hecho: bool = False
    detalle: str = ""     # qué se encontró (o qué falta)
    ruta: str = ""        # archivo o carpeta encontrada (para abrir)


@dataclass
class EstadoConvenio:
    carpeta: Path
    numero: str
    pasos: list[Paso] = field(default_factory=list)

    @property
    def siguiente(self) -> Paso | None:
        for p in self.pasos:
            if not p.hecho and not p.opcional:
                return p
        return None

    @property
    def hechos(self) -> int:
        return sum(p.hecho for p in self.pasos if not p.opcional)

    @property
    def total(self) -> int:
        return sum(not p.opcional for p in self.pasos)


def numeroConvenio(carpeta: str | Path) -> str:
    """Número del convenio desde el nombre de la carpeta (o de sus padres): 179-GPI-PS-2020."""
    for parte in reversed(Path(carpeta).parts):
        m = _NRO.search(parte.upper())
        if m:
            return m.group(0)
    return ""


def carpetaPaquete(carpeta: Path) -> Path:
    return carpeta.parent / (carpeta.name + SUFIJO_CARPETA)


def _recorrer(raiz: Path, profundidad: int = PROFUNDIDAD):
    """(carpetas, archivos) dentro de `raiz`, sin entrar en cuarentenas ni carpetas de entrega."""
    carpetas: list[Path] = []
    archivos: list[Path] = []
    if not raiz.is_dir():
        return carpetas, archivos
    base = len(raiz.parts)
    for actual, dirs, files in os.walk(raiz):
        a = Path(actual)
        nivel = len(a.parts) - base
        dentro = []
        for d in dirs:
            p = a / d
            carpetas.append(p)
            bajo = d.lower()
            if nivel + 1 < profundidad and not bajo.startswith("entrega_") \
                    and not any(bajo.startswith(s) for s in _SALTAR) and not d.endswith("_QUIPUX"):
                dentro.append(d)
        dirs[:] = dentro
        archivos.extend(a / f for f in files if not f.startswith("~$"))
    return carpetas, archivos


def _masNuevo(rutas: list[Path]) -> Path | None:
    vivas = []
    for r in rutas:
        try:
            vivas.append((r.stat().st_mtime, r))
        except OSError:
            continue
    return max(vivas)[1] if vivas else None


def _buscar(archivos: list[Path], patron: str, extensiones: tuple[str, ...]) -> Path | None:
    rx = re.compile(patron, re.IGNORECASE)
    return _masNuevo([a for a in archivos if a.suffix.lower() in extensiones and rx.search(a.name)])


def pasosBase() -> list[Paso]:
    """Los pasos del cierre en el orden en que se trabajan (también es el orden del menú)."""
    return [
        Paso("ordenar", "PREPARAR", "Ordenar la carpeta del convenio", "carpetas",
             "Revisa todo lo que hay, dice qué falta y qué está repetido, y propone en qué "
             "subcarpeta va cada archivo.",
             "La carpeta del convenio.",
             "<NRO>_INVENTARIO_CARPETA.xlsx en 00_CONTROL."),
        Paso("repetidos", "PREPARAR", "Quitar archivos repetidos", "repetidos",
             "Encuentra archivos iguales y los manda a una cuarentena (se pueden devolver).",
             "Una o varias carpetas.", "Carpeta de cuarentena con registro.",
             opcional=True),
        Paso("separar", "PREPARAR", "Separar y nombrar escaneados", "cargar",
             "Lee un PDF escaneado grande, lo corta en documentos y les pone nombre "
             "(tipo, número, fecha).",
             "PDF escaneados.", "Un PDF por documento + índice Excel. Luego se revisan los nombres.",
             opcional=True),
        Paso("paquete", "ANALIZAR", "Armar paquete para Claude", "paquete",
             "Lee el expediente y arma un texto corto para pedir el análisis a Claude "
             "(gasta muchos menos tokens).",
             "La carpeta del convenio (o sus PDF).",
             "Carpeta <convenio>_PAQUETE_CIERRE con PAQUETE_PARA_CLAUDE.md."),
        Paso("maestro", "ANALIZAR", "Registro maestro (Excel)", "paquete",
             "Excel REGISTRO MAESTRO pre-llenado; usted lo completa con Claude.",
             "El paquete del paso anterior.", "<NRO>_00_REGISTRO-MAESTRO_borrador.xlsx."),
        Paso("informe", "ANALIZAR", "Informe técnico económico (Word)", "paquete",
             "Con el Excel maestro completo arma el informe Word; en amarillo lo que hay que "
             "redactar.",
             "El Excel maestro completo (Paso 2 de la pantalla).",
             "<NRO>_INFORME_TECNICO_ECONOMICO_borrador.docx."),
        Paso("indice", "ENTREGAR", "Índice de documentos de respaldo", "entrega",
             "Lee el informe final y arma el índice con cada documento que cita.",
             "El informe final (.docx) y las carpetas del convenio.",
             "<NRO>_INDICE_DOCUMENTOS_RESPALDO.docx + Excel de revisión."),
        Paso("entrega", "ENTREGAR", "Carpeta de entrega", "entrega",
             "Copia los documentos del índice numerados, con OCR e índice PDF con enlaces.",
             "El índice y las carpetas del convenio.", "Carpeta ENTREGA_<NRO>."),
        Paso("escaneado", "ENTREGAR", "Revisar escaneado", "escaneado",
             "Compara lo que usted imprimió y escaneó con la carpeta de entrega y dice qué falta.",
             "El PDF escaneado y la carpeta de entrega.", "<escaneado>_REVISION.xlsx.",
             opcional=True),
        Paso("quipux", "ENTREGAR", "Partes para Quipux", "quipux",
             "Comprime y divide los respaldos en partes de menos de 10 MB para subir a Quipux.",
             "La carpeta de entrega (o un RAR/ZIP).", "Carpeta <NOMBRE>_QUIPUX con las partes."),
    ]


def estadoConvenio(carpeta: str | Path) -> EstadoConvenio:
    carpeta = Path(carpeta)
    numero = numeroConvenio(carpeta)
    carpetas, archivos = _recorrer(carpeta)
    paq = carpetaPaquete(carpeta)
    c_paq, a_paq = _recorrer(paq, 2)
    todos = archivos + a_paq
    vecinas = []
    try:
        vecinas = [p for p in carpeta.parent.iterdir() if p.is_dir()]
    except OSError:
        pass

    est = EstadoConvenio(carpeta, numero, pasosBase())
    p = {x.clave: x for x in est.pasos}

    def marcar(clave: str, ruta: Path | None, detalle: str = ""):
        if ruta is not None:
            p[clave].hecho = True
            p[clave].ruta = str(ruta)
            p[clave].detalle = detalle or ruta.name

    marcar("ordenar", _buscar(archivos, r"INVENTARIO_CARPETA", (".xlsx",)))
    rep = _masNuevo([c for c in carpetas + vecinas
                     if c.name.lower().startswith(("_repetidos", "_cuarentena"))])
    marcar("repetidos", rep)
    marcar("paquete", (paq / "PAQUETE_PARA_CLAUDE.md") if (paq / "PAQUETE_PARA_CLAUDE.md").is_file() else None)
    maestro = _buscar(todos, r"REGISTRO[-_ ]MAESTRO", (".xlsx", ".xlsm", ".xls"))
    if maestro is not None:
        marcar("maestro", maestro, maestro.name + (" (borrador)" if "borrador" in maestro.name.lower() else ""))
    informe = _buscar(todos, r"INFORME[-_ ]TECNICO", (".docx",))
    marcar("informe", informe)
    # el índice es el Word; el Excel «…_revision.xlsx» que se crea junto a él es solo para revisar
    # (revisión 2026-12-22: Inicio tomaba ese Excel porque era el más nuevo)
    indices = [a for a in todos if re.search(r"(?i)INDICE[-_ ]DOCUMENTOS|INDICE[-_ ]DE[-_ ]DOCUMENTOS", a.name)
               and not re.search(r"(?i)_revision\.xlsx$", a.name)]
    marcar("indice", _masNuevo([a for a in indices if a.suffix.lower() == ".docx"])
           or _masNuevo([a for a in indices if a.suffix.lower() == ".xlsx"]))
    entrega = _masNuevo([c for c in carpetas + vecinas if c.name.upper().startswith("ENTREGA_")
                         and (not numero or numero.upper() in c.name.upper() or c.parent == carpeta)])
    marcar("entrega", entrega)
    # «<escaneado>_REVISION.xlsx» (en mayúsculas, como lo escribe Revisar escaneado), no el Excel
    # de revisión del índice
    marcar("escaneado", _masNuevo([a for a in todos if a.name.endswith("_REVISION.xlsx")
                                   and not re.search(r"(?i)INDICE", a.name)]))
    quipux = _masNuevo([c for c in carpetas + vecinas if c.name.upper().endswith("_QUIPUX")
                        and (not numero or numero.upper() in c.name.upper() or c.parent == carpeta)])
    marcar("quipux", quipux)
    return est


def buscarArchivo(estado: EstadoConvenio, clave: str) -> str:
    """Ruta encontrada para un paso (vacío si no se hizo)."""
    for p in estado.pasos:
        if p.clave == clave:
            return p.ruta
    return ""
