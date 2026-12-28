"""Huellas del código de David: números que permiten reconocer un archivo suyo SIN llevar el código adentro.

huellas.bin se arma con herramientas/armar_huellas.py a partir de sus repositorios y NO está en este repo
(viaja solo dentro del zip que se le entrega). Tiene tres listas de números de 8 bytes ordenados:
  archivos  todas las versiones de cada archivo que alguna vez estuvo en GitHub (sha1 de git)
  codigo    las que son código o archivos propios de un repositorio (sin librerías de otros)
  lineas    renglones largos de su código (para reconocer copias cambiadas)
  commits   los cambios que ya están en GitHub (para saber si un repositorio tiene algo sin subir)
"""
from __future__ import annotations

import hashlib
import json
import re
import sys
from array import array
from bisect import bisect_left
from pathlib import Path

LISTAS = ("archivos", "codigo", "lineas", "commits")
MARCA = b"HUELLAS1\n"
_ESPACIOS = re.compile(r"\s+")
MIN_LINEA = 25


def sha_git(datos: bytes) -> str:
    return hashlib.sha1(b"blob %d\0" % len(datos) + datos, usedforsecurity=False).hexdigest()


def shas_posibles(datos: bytes) -> list[int]:
    """El archivo tal cual y con los finales de renglón de Linux y de Windows (git los cambia al bajar)."""
    lista = [datos]
    if b"\0" not in datos[:8000]:
        unix = datos.replace(b"\r\n", b"\n")
        lista += [unix, unix.replace(b"\n", b"\r\n")]
    return [numero(sha_git(d)) for d in lista]


def numero(sha_hex: str) -> int:
    return int(sha_hex[:16], 16)


def linea(texto: str) -> int | None:
    """Huella de un renglón, o None si es corto o muy común (llaves, imports cortos...)."""
    t = _ESPACIOS.sub(" ", texto).strip()
    if len(t) < MIN_LINEA or sum(c.isalnum() for c in t) < 12:
        return None
    return int.from_bytes(hashlib.blake2b(t.encode("utf-8", "replace"), digest_size=8).digest(), "big")


def texto_de(datos: bytes) -> str:
    if datos[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return datos.decode("utf-16", "replace")
    return datos.decode("utf-8-sig", "replace")


def lineas_de(texto: str) -> set[int]:
    return {h for h in map(linea, texto.splitlines()) if h is not None}


class Huellas:
    def __init__(self, fecha: str = "", **listas):
        self.fecha = fecha
        for n in LISTAS:
            setattr(self, n, array("Q", sorted(set(listas.get(n, ())))))

    @staticmethod
    def _esta(lista: array, n: int) -> bool:
        i = bisect_left(lista, n)
        return i < len(lista) and lista[i] == n

    def en_github(self, datos: bytes) -> bool:
        return any(self._esta(self.archivos, n) for n in shas_posibles(datos))

    def es_codigo(self, datos: bytes) -> bool:
        return any(self._esta(self.codigo, n) for n in shas_posibles(datos))

    def commit_subido(self, sha: str) -> bool:
        return self._esta(self.commits, numero(sha))

    def parecido(self, texto: str) -> tuple[int, int]:
        """(renglones suyos, renglones largos que tiene el archivo)."""
        ls = lineas_de(texto)
        return sum(self._esta(self.lineas, n) for n in ls), len(ls)

    def guardar(self, ruta) -> None:
        cab = {"fecha": self.fecha, **{n: len(getattr(self, n)) for n in LISTAS}}
        with open(ruta, "wb") as f:
            f.write(MARCA + json.dumps(cab).encode() + b"\n")
            for n in LISTAS:
                a = array("Q", getattr(self, n))
                if sys.byteorder != "little":
                    a.byteswap()
                f.write(a.tobytes())

    @classmethod
    def leer(cls, ruta) -> "Huellas":
        h = cls()
        with open(Path(ruta), "rb") as f:
            if f.readline() != MARCA:
                raise ValueError("huellas.bin no es válido")
            cab = json.loads(f.readline())
            h.fecha = cab["fecha"]
            for n in LISTAS:
                a = array("Q")
                a.frombytes(f.read(8 * cab[n]))
                if len(a) != cab[n]:
                    raise ValueError("huellas.bin está incompleto")
                if sys.byteorder != "little":
                    a.byteswap()
                setattr(h, n, a)
        return h
