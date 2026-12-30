"""Lo que el propio Archivador (o Claude) armó NO es información del expediente.

Pedido de David (2026-12-30): «cuidado con reconocer archivos que hemos generado nosotros como
información para justificar el informe, para no caer en ser redundantes». Las copias de la
carpeta de entrega, las partes para Quipux, el paquete para Claude, las cuarentenas de
repetidos, lo reemplazado, el informe, los índices y el registro maestro se SALTAN cuando se
recorre la carpeta de un convenio para leer sus documentos.

Un solo lugar para decidirlo: lo usan listarPdfs (Separar, Informe de cierre, convenio en
curso), Ordenar carpeta, la carpeta de entrega y el índice desde el informe.
"""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path

# carpetas que deja el programa (o Windows) y que nunca son expediente
_RE_CARPETA = re.compile(
    r"^(?:ENTREGA_.*|.*_QUIPUX|.*_PAQUETE_CIERRE|_REPETIDOS.*|_REEMPLAZADOS_.*|\.~.*|_lecturas|"
    r"\$RECYCLE\.BIN|System Volume Information)$", re.IGNORECASE)

# archivos que deja el programa o que son el informe y lo armado para redactarlo
RE_INFORME_NOMBRE = re.compile(
    r"informe[\W_]*(?:tecnico[\W_]*)?economico|liquidacion[\W_]*y[\W_]*cierre|"
    r"indice[\W_]*(?:de[\W_]*)?documentos|registro[\W_]*maestro|para[\W_]*claude|"
    r"^novedades_|^00_indice_|_indice(?:_quipux)?$|^paquete_para|inventario_carpeta|"
    r"^resumen_convenios$|^entrega_.*_informe$|^_orden_registro$", re.IGNORECASE)
# 09_INFORME_CIERRE: informes, sus versiones e índices (todo lo armamos nosotros)
RE_CARPETA_INFORME = re.compile(r"^09[\W_]*informe", re.IGNORECASE)


def sinTildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn")


def carpetaGenerada(nombre: str) -> bool:
    """True si la carpeta la dejó el programa (ENTREGA_…, …_QUIPUX, …_PAQUETE_CIERRE, cuarentena…)."""
    return bool(_RE_CARPETA.match(nombre or ""))


def archivoGenerado(nombre: str) -> bool:
    """True si por el NOMBRE es el informe, un índice, el registro maestro, un inventario, un
    informe de entrega o algo armado para Claude."""
    return bool(RE_INFORME_NOMBRE.search(sinTildes(Path(nombre).stem)))


def dentroDeGenerada(ruta: str | Path, raiz: str | Path | None = None, con_informe: bool = False) -> bool:
    """True si `ruta` está dentro de una carpeta generada. Solo se miran las carpetas por DEBAJO
    de `raiz` (si usted eligió a propósito la carpeta ENTREGA_…, lo de adentro sí cuenta).
    con_informe=True también salta 09_INFORME_CIERRE."""
    ruta = Path(ruta)
    partes = ruta.parent.parts
    if raiz is not None:
        try:
            partes = ruta.parent.relative_to(Path(raiz)).parts
        except ValueError:
            pass
    return any(carpetaGenerada(p) or (con_informe and RE_CARPETA_INFORME.match(p)) for p in partes)


def esGenerado(ruta: str | Path, raiz: str | Path | None = None) -> bool:
    """Carpeta generada, carpeta 09_INFORME_CIERRE o nombre de informe/índice/maestro."""
    return dentroDeGenerada(ruta, raiz, con_informe=True) or archivoGenerado(Path(ruta).name)
