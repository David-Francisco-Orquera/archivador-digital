"""Los archivos más parecidos a un documento que no se encontró (pedido de David 2026-12-15).

En vez de un «sí o no» por regla, se suman señales y se explica cada una:
- su número en el nombre del archivo (aunque tenga una letra distinta) o dentro del PDF,
- un número parecido (mismas siglas iniciales, año y número final: caso PCI-DGVI-2025-035),
- un número que David ya eligió antes para ese mismo número del índice (memoria_entrega),
- el mismo tipo (oficio, memorando, acta…), la misma fecha y palabras del documento.

Solo usa el nombre del archivo y el texto que ya se leyó (OCR guardado): no lee nada nuevo, así
que no hace más lenta la entrega. La vista previa muestra los 3 mejores con un botón «Usar este».
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

PUNTAJE_MINIMO = 30
CUANTOS = 3
_RE_FECHA_NOMBRE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})")
_VACIAS = {"para", "como", "sobre", "entre", "desde", "segun", "documento", "archivo", "copia",
           "convenio", "gobierno", "parroquial", "municipal", "ibarra"}


@dataclass
class Candidato:
    ruta: Path
    puntaje: int
    motivos: list[str] = field(default_factory=list)

    def texto(self) -> str:
        return f"«{self.ruta.name}» ({self.puntaje} %: {'; '.join(self.motivos)})"


def _comoClave(s: str) -> str:
    """Una cadena en forma textoNorm pasada a la forma de claveCodigo (o=0, sin ceros delante)."""
    return re.sub(r"(?<=_)0+(?=\d)", "", s.replace("o", "0"))


def _fechaNombre(nombre: str) -> date | None:
    m = _RE_FECHA_NOMBRE.match(nombre)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _palabras(texto: str) -> set[str]:
    from salida.extraer_documento import textoNorm
    return {w for w in textoNorm(texto).strip("_").split("_")
            if len(w) >= 5 and not w.isdigit() and w not in _VACIAS}


def puntuar(b, nombre: str, texto_clave: str = "", alias: dict | None = None
            ) -> tuple[int, list[str]]:
    """Puntaje (0-100) y motivos de que el archivo `nombre` sea el documento de la búsqueda `b`
    (extraer_documento.preparar). `texto_clave`: texto del PDF en forma claveCodigo, o ''."""
    from salida import extraer_documento as ed
    stem = Path(nombre).stem
    clave_nom = ed.claveCodigo(stem)
    texto_clave = texto_clave or ""
    motivos: list[str] = []

    # 1) el número (vale lo más fuerte que se encuentre, no se suma)
    num, por = 0, ""
    for k in b.codigos:
        mostrar = b.mostrar(k)
        if ed.esDebil(k):
            if k in clave_nom:
                num, por = max((num, por), (25, f"el número {mostrar} está en el nombre"))
            elif re.search(ed.patronNumero(k.strip("_"), b.tipo), texto_clave):
                num, por = max((num, por), (20, f"dice «Nro. {mostrar}» adentro"))
            continue
        if k in clave_nom:
            cand = (55, f"su número {mostrar} está en el nombre")
        elif ed.codigoEnNombre(k, stem):
            cand = (45, f"su número {mostrar} está en el nombre con una letra distinta")
        elif k in texto_clave:
            cand = (45, f"su número {mostrar} aparece dentro del PDF")
        else:
            pat = ed.patronParecido(k)
            m = re.search(pat, clave_nom + texto_clave) if pat else None
            cand = ((30, f"número parecido {m.group(0).strip('_').replace('_', '-').upper()} "
                         f"(el índice dice {mostrar})") if m else (0, ""))
        for a in (alias or {}).get(k, []):
            if a in clave_nom or a in texto_clave:
                cand = max(cand, (55, f"antes elegiste {a.strip('_').replace('_', '-').upper()} "
                                      f"para el número {mostrar}"))
        num, por = max((num, por), cand)
    for n in b.numeros:
        if re.search(rf"_0*{n}_", clave_nom):
            num, por = max((num, por), (25, f"el número {n} está en el nombre"))
        elif re.search(ed.patronNumero(n, b.tipo), texto_clave):
            num, por = max((num, por), (20, f"dice «Nro. {n}» adentro"))
    if por:
        motivos.append(por)
    total = num

    # 2) el tipo de documento
    if b.tipo:
        t = ed.claveCodigo(b.tipo)
        if t in clave_nom:
            total += 15
            motivos.append(f"es un {b.tipo} según el nombre")
        elif t in texto_clave[:400]:
            total += 10
            motivos.append(f"empieza como {b.tipo}")

    # 3) la fecha
    if b.fecha:
        if _fechaNombre(stem) == b.fecha:
            total += 20
            motivos.append("misma fecha en el nombre")
        elif any(_comoClave(f) in texto_clave for f in ed._fechasTexto(b.fecha)):
            total += 15
            motivos.append("la fecha aparece dentro")

    # 4) el mismo papel con otro nombre (acta de fiel cumplimiento = de recepción definitiva)
    nom_t = ed.textoNorm(stem)
    for x, y in ed.equivalentesDe(b.documento):
        if f"_{y}_" in nom_t or _comoClave(f"_{y}_") in texto_clave[:600]:
            total += 35
            motivos.append(f"acta de {y.replace('_', ' ')} (a veces es la de "
                           f"{x.replace('_', ' ')})")
            break

    # 5) palabras del documento en el nombre (ACTA DE RECEPCION DEFINITIVA.pdf)
    comunes = sorted(_palabras(b.documento) & _palabras(stem))
    if comunes:
        total += min(12, 4 * len(comunes))
        motivos.append("palabras del nombre: " + ", ".join(comunes[:4]))
    return min(100, total), motivos


def mejores(documento: str, fecha: date | None, archivos: list[tuple[Path, str]],
            alias: dict | None = None, excluir: list[str] = (), cuantos: int = CUANTOS,
            minimo: int = PUNTAJE_MINIMO) -> list[Candidato]:
    """Los `cuantos` archivos más parecidos al documento del índice. `archivos`: (ruta, texto en
    forma claveCodigo o '' si no se leyó)."""
    from salida.extraer_documento import preparar
    b = preparar(documento, fecha, excluir=list(excluir))
    out = []
    for ruta, texto in archivos:
        p, motivos = puntuar(b, ruta.name, texto, alias)
        # sin número ni fecha, solo palabras o tipo: demasiado débil para proponerlo
        if p >= minimo and any(not m.startswith(("palabras", "es un", "empieza")) for m in motivos):
            out.append(Candidato(ruta, p, motivos))
    out.sort(key=lambda c: (-c.puntaje, c.ruta.name))
    return out[:cuantos]


def textoCandidatos(cands: list[Candidato]) -> str:
    if not cands:
        return ""
    return ("Los más parecidos en las carpetas: "
            + "; ".join(f"{i}) {c.texto()}" for i, c in enumerate(cands, 1))
            + ". Si alguno es, márquelo en «Revisar con vista previa» (botón «Usar este»).")
