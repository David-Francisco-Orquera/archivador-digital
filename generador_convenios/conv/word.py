"""Abre el Word instalado en la computadora (sin mostrarlo) para sacar PDF: así se mide dónde cae
cada hoja (ver hojas.py) y se arma la vista previa. Si no hay Word, el programa calcula las hojas
por su cuenta.
"""
from __future__ import annotations

import logging
import os

log = logging.getLogger("convenios")


class SinWord(RuntimeError):
    pass


def _abrir_word():
    if os.name != "nt":
        raise SinWord("Word solo existe en Windows.")
    try:
        import comtypes
        import comtypes.client
        comtypes.CoInitialize()
        word = comtypes.client.CreateObject("Word.Application", dynamic=True)
    except Exception as e:  # noqa: BLE001
        raise SinWord(f"No se pudo abrir Word: {e}") from e
    word.Visible = False
    word.DisplayAlerts = 0
    return word


def _cerrar(word, documento=None, guardar=False):
    try:
        if documento is not None:
            documento.Close(-1 if guardar else 0)
    except Exception:  # noqa: BLE001
        log.exception("cerrar documento")
    try:
        word.Quit(0)
    except Exception:  # noqa: BLE001
        log.exception("cerrar Word")
    try:
        import comtypes
        comtypes.CoUninitialize()
    except Exception:  # noqa: BLE001
        pass
