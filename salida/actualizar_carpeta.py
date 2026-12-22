"""Actualizar una carpeta de salida que ya existe en vez de crear otra (_2, _3…).

Pedido de David (2026-12-04): «siempre que pongo crear carpeta el programa crea otra carpeta;
que actualice la que ya creó y que cree una solamente si no existe».

Cómo: el programa arma todo en una carpeta temporal al lado y después la pasa a la carpeta de
siempre:
- archivo igual (mismo nombre y mismo contenido): no se toca;
- archivo nuevo o que cambió: se pone (el anterior se reemplaza); si el anterior lo cambió el
  usuario a mano (no es el que dejó el programa la vez pasada), antes va a la Papelera o a
  _REEMPLAZADOS_ (revisión 2026-12-22: se perdía);
- archivo que el programa había hecho antes y ya no sale (p. ej. cambió la numeración): va a la
  Papelera de Windows; en flash o red, a la carpeta _REEMPLAZADOS_<carpeta> al lado (se puede
  recuperar);
- archivos que el usuario puso a mano en la carpeta: NO se tocan.
"""
from __future__ import annotations

import filecmp
import os
import shutil
from datetime import datetime
from pathlib import Path
from typing import Callable

PREFIJO_TEMPORAL = ".~"
PREFIJO_REEMPLAZADOS = "_REEMPLAZADOS_"


def carpetaTemporal(destino: Path) -> Path:
    t = destino.with_name(f"{PREFIJO_TEMPORAL}{destino.name}.nuevo")
    if t.exists():
        shutil.rmtree(t, ignore_errors=True)
    return t


def _retirar(p: Path, destino: Path, momento: str) -> str:
    """Papelera (disco fijo de Windows) o carpeta _REEMPLAZADOS_. Devuelve a dónde fue."""
    try:
        from herramientas import repetidos_motor as rm
        if rm.tiene_papelera(str(p)):
            rm.a_papelera(str(p))
            return "Papelera"
    except Exception:
        pass
    caja = destino.with_name(f"{PREFIJO_REEMPLAZADOS}{destino.name}") / momento
    caja.mkdir(parents=True, exist_ok=True)
    shutil.move(str(p), str(caja / p.name))
    return str(caja)


def firma(p: Path) -> list[int]:
    """[tamaño, fecha de modificación] para saber si alguien cambió el archivo."""
    try:
        st = p.stat()
        return [int(st.st_size), int(st.st_mtime)]
    except OSError:
        return [0, 0]


def firmasDe(destino: Path, es_del_programa: Callable[[str], bool]) -> dict:
    """{nombre: firma} de los archivos del programa que hay en `destino`."""
    if not destino.is_dir():
        return {}
    return {p.name: firma(p) for p in destino.iterdir() if p.is_file() and es_del_programa(p.name)}


def sincronizar(nueva: Path, destino: Path, es_del_programa: Callable[[str], bool],
                conocidos: dict | None = None) -> dict:
    """Pasa lo armado en `nueva` a `destino` (ver arriba) y borra `nueva`.
    `conocidos` = {nombre: firma} de lo que dejó el programa la vez pasada (None = no se sabe:
    todo lo que cambia se guarda antes, por si acaso).
    Devuelve {"iguales", "nuevos", "cambiados", "quitados", "a_donde", "abiertos", "nombres",
    "a_mano", "entregados"}: `nombres` = {nombre en nueva: nombre final en destino} (cambia solo
    si el viejo estaba abierto y no se pudo reemplazar); `a_mano` = los que el usuario había
    cambiado y se guardaron; `entregados` = firmas de lo que quedó (para la próxima vez)."""
    destino.mkdir(parents=True, exist_ok=True)
    r = {"iguales": 0, "nuevos": 0, "cambiados": 0, "quitados": 0, "a_donde": "", "abiertos": [],
         "nombres": {}, "a_mano": []}
    momento = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    hechos = {p.name for p in nueva.iterdir() if p.is_file()}
    # lo que el programa había dejado antes y ahora ya no sale
    for viejo in sorted(destino.iterdir()):
        if viejo.is_file() and viejo.name not in hechos and es_del_programa(viejo.name):
            try:
                r["a_donde"] = _retirar(viejo, destino, momento)
                r["quitados"] += 1
            except OSError:
                r["abiertos"].append(viejo.name)
    for p in sorted(nueva.iterdir()):
        if not p.is_file():
            continue
        final = destino / p.name
        r["nombres"][p.name] = p.name
        if final.exists():
            try:
                if filecmp.cmp(p, final, shallow=False):
                    r["iguales"] += 1
                    continue
            except OSError:
                pass
            try:
                if conocidos is None or list(conocidos.get(p.name) or []) != firma(final):
                    # lo cambió el usuario (o no se sabe): se guarda antes de reemplazarlo
                    r["a_donde"] = _retirar(final, destino, momento)
                    r["a_mano"].append(p.name)
                os.replace(p, final)
                r["cambiados"] += 1
            except OSError:   # abierto en Acrobat/Excel: se deja el nuevo con otro nombre
                otro = final.with_name(f"{final.stem} (nuevo){final.suffix}")
                os.replace(p, otro)
                r["abiertos"].append(final.name)
                r["nombres"][p.name] = otro.name
        else:
            shutil.move(str(p), str(final))
            r["nuevos"] += 1
    shutil.rmtree(nueva, ignore_errors=True)
    r["entregados"] = firmasDe(destino, es_del_programa)
    return r


def textoResumen(r: dict) -> str:
    t = (f"actualizada: {r['nuevos']} nuevos, {r['cambiados']} cambiados, {r['iguales']} iguales, "
         f"{r['quitados']} que ya no van")
    if r["quitados"]:
        t += " (a la Papelera)" if r["a_donde"] == "Papelera" else f" (movidos a {r['a_donde']})"
    if r.get("a_mano"):
        donde = "la Papelera" if r["a_donde"] == "Papelera" else r["a_donde"]
        t += (f". {len(r['a_mano'])} que usted había cambiado a mano se guardaron antes en {donde}: "
              + ", ".join(r["a_mano"][:5]))
    if r["abiertos"]:
        t += ". Estaban abiertos y no se pudieron reemplazar: " + ", ".join(r["abiertos"][:5])
    return t
