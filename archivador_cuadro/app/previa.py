"""La carpeta donde la persona YA tiene archivados sus enviados (hecha con este programa, con el viejo o a mano):
qué Quipux hay adentro, para no repetirlos y revisar solo los que faltan (David 24/12/2026). SOLO LEE.

Un Quipux «está» si su propio archivo está: no basta con que otro documento lo cite. Se reconoce, en este orden:
  1. la carpeta lleva su número y adentro está su archivo (el resto de esa carpeta son sus anexos);
  2. el «Nro.» del encabezado del documento (manda sobre el nombre: «Respuesta a IMI-…» es otro documento);
  3. el número en el nombre del archivo, si es uno solo (escaneados sin texto).
"""
from __future__ import annotations

import os
import re
from pathlib import Path

from .cuadro import norm
from .revisar import LEER, NUMERO_QUIPUX, SALTAR, _texto_archivo, numeros_quipux

ENCABEZADO = re.compile(r"\bN(?:RO|UM|UMERO|O)?\s*[.:º°]*\s*(" + NUMERO_QUIPUX.pattern + ")")
LETRAS_ENCABEZADO = 1500


def clave_num(numero: str) -> str:
    return "".join(norm(str(numero or "")).split())


def numero_encabezado(texto: str) -> str:
    """El número propio del documento (el primero que lleva «Nro.» al comienzo)."""
    m = ENCABEZADO.search(norm(texto[:LETRAS_ENCABEZADO]).replace(" - ", "-"))
    return m.group(1) if m else ""


def _uno(nombre: str) -> str:
    n = numeros_quipux(nombre)
    return n[0] if len(n) == 1 else ""


def buscar_quipux(raiz: Path, t=None, saltar: tuple = (), cubiertas=(),
                  textos: dict | None = None) -> tuple[dict, dict]:
    """-> ({número: {"ubicacion": carpeta relativa, "archivos_en": [nombres]}}, {número: [otros sitios]}).
    `cubiertas`: carpetas relativas que no hace falta mirar. `textos`: si se da, queda ahí el texto de cada archivo."""
    raiz = Path(raiz)
    carpetas = []
    for d, subs, nombres in os.walk(raiz):
        subs[:] = sorted(s for s in subs if s not in saltar)
        utiles = sorted(n for n in nombres if n.lower() not in SALTAR and not n.startswith(("~$", "_datos_archivo"))
                        and not (n.upper().startswith("INDICE ") and n.lower().endswith(".xlsx")))
        if utiles and Path(d).relative_to(raiz).as_posix() not in cubiertas:
            carpetas.append((Path(d), utiles))
    total, i = sum(len(n) for _, n in carpetas), 0
    hallados: dict[str, dict] = {}
    otros: dict[str, list[str]] = {}

    def poner(num: str, carpeta: Path, archivos: list[str]):
        rel = carpeta.relative_to(raiz).as_posix()
        if num in hallados:
            otros.setdefault(num, []).append(f"{rel}/{archivos[0]}")
        else:
            hallados[num] = {"ubicacion": rel, "archivos_en": archivos}

    for carpeta, nombres in carpetas:
        de_carpeta = _uno(carpeta.name) if carpeta != raiz else ""
        propios = []
        for n in nombres:
            i += 1
            if t is not None:
                if getattr(t, "parar", False):
                    from piezas.quipux import QuipuxError
                    raise QuipuxError("Se detuvo.")
                t.avisar(i, total, f"Mirando lo que ya tiene: {n[:60]} ({i} de {total})")
            p = carpeta / n
            if p.suffix.lower() not in LEER:
                continue
            texto = _texto_archivo(p)
            if textos is not None:
                textos[p.relative_to(raiz).as_posix() if carpeta != raiz else f"./{n}"] = texto
            num = numero_encabezado(texto) or _uno(p.stem)
            if num:
                propios.append((num, n))
        if de_carpeta and any(num == de_carpeta for num, _ in propios):
            poner(de_carpeta, carpeta, nombres)             # es la carpeta de ese Quipux: lo demás son sus anexos
            continue
        for num, n in propios:
            poner(num, carpeta, [n])
    return hallados, otros
