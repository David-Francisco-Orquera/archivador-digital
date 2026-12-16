"""Usuario y clave de cada sitio, guardados SOLO en esta PC y cifrados con Windows (DPAPI).

Salió de explorador_sitios/app/credenciales.py (Matriz PP 3.4). Archivo: Documentos\\<Programa>\\datos\\credenciales.json

DPAPI cifra con la cuenta de Windows del usuario: el archivo copiado a otra PC u otra cuenta no sirve
para leer la clave. En otros sistemas (pruebas) no se guarda la clave, solo el usuario.
"""
from __future__ import annotations

import base64
import json
import os
from pathlib import Path

from . import rutas

ENTROPIA = b"PiezasCredenciales-v1"


def _archivo() -> Path:
    return rutas.carpeta_datos() / "credenciales.json"


def disponible() -> bool:
    return os.name == "nt"


def _blob(datos: bytes):
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(datos, len(datos))
    return BLOB(len(datos), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char))), buf, BLOB


def _dpapi(datos: bytes, cifrar: bool) -> bytes:
    import ctypes
    entrada, _b1, BLOB = _blob(datos)
    extra, _b2, _ = _blob(ENTROPIA)
    salida = BLOB()
    crypt32, kernel32 = ctypes.windll.crypt32, ctypes.windll.kernel32
    f = crypt32.CryptProtectData if cifrar else crypt32.CryptUnprotectData
    # 0x01 = CRYPTPROTECT_UI_FORBIDDEN (nunca muestra ventanas)
    if cifrar:
        ok = f(ctypes.byref(entrada), "Clave guardada", ctypes.byref(extra), None, None, 0x01,
               ctypes.byref(salida))
    else:
        ok = f(ctypes.byref(entrada), None, ctypes.byref(extra), None, None, 0x01, ctypes.byref(salida))
    if not ok:
        raise OSError("Windows no pudo " + ("cifrar" if cifrar else "descifrar") + " la clave")
    try:
        return ctypes.string_at(salida.pbData, salida.cbData)
    finally:
        kernel32.LocalFree(salida.pbData)


def tiene(sitio: str) -> bool:
    """True si hay usuario y clave guardados para el sitio (sin descifrarla)."""
    item = _leer_todo().get(sitio) or {}
    return bool(item.get("usuario") and item.get("clave"))


def _leer_todo() -> dict:
    try:
        return json.loads(_archivo().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar(sitio: str, usuario: str, clave: str) -> bool:
    """True si la clave quedó guardada cifrada. Nunca se guarda la clave sin cifrar."""
    todo = _leer_todo()
    item = {"usuario": usuario}
    guardada = False
    if clave and disponible():
        item["clave"] = base64.b64encode(_dpapi(clave.encode("utf-8"), True)).decode("ascii")
        guardada = True
    todo[sitio] = item
    _archivo().write_text(json.dumps(todo, ensure_ascii=False, indent=2), encoding="utf-8")
    return guardada


def leer(sitio: str) -> tuple[str, str]:
    """(usuario, clave). Clave vacía si no hay o no se pudo descifrar (otra PC/otra cuenta)."""
    item = _leer_todo().get(sitio) or {}
    clave = ""
    if item.get("clave") and disponible():
        try:
            clave = _dpapi(base64.b64decode(item["clave"]), False).decode("utf-8")
        except Exception:  # noqa: BLE001
            clave = ""
    return item.get("usuario", ""), clave


def olvidar(sitio: str) -> None:
    todo = _leer_todo()
    if todo.pop(sitio, None) is not None:
        _archivo().write_text(json.dumps(todo, ensure_ascii=False, indent=2), encoding="utf-8")
