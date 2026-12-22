"""Leer y guardar lo aprendido (archivos .json de datos\\) sin perderlo nunca
(revisión 2026-12-22, error 9).

- Al guardar: se escribe en un temporal y recién entonces reemplaza al archivo; la versión
  anterior (si se leía bien) queda como <nombre>.respaldo.json.
- Al leer: si el archivo está dañado (p. ej. se sacó la USB mientras guardaba), se aparta como
  <nombre>.dañado-<fecha>.json (no se borra) y se usa el respaldo; si tampoco hay respaldo se
  empieza vacío, pero lo dañado sigue ahí para recuperarlo a mano.
"""
from __future__ import annotations

import json
import shutil
from datetime import datetime
from pathlib import Path


def _respaldo(ruta: Path) -> Path:
    return ruta.with_name(ruta.stem + ".respaldo.json")


def _anotar(texto: str) -> None:
    try:
        from gui.herramientas_comun import log_error
        log_error(texto)
    except Exception:
        pass


def _cargar(ruta: Path):
    with open(ruta, encoding="utf-8-sig") as f:
        d = json.load(f)
    if not isinstance(d, dict):
        raise ValueError("no es un diccionario")
    return d


def leer(ruta: str | Path) -> dict:
    """Contenido del .json ({} si no existe). Nunca falla."""
    ruta = Path(ruta)
    if not ruta.exists():
        return {}
    try:
        return _cargar(ruta)
    except Exception as e:
        momento = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        apartado = ruta.with_name(f"{ruta.stem}.dañado-{momento}.json")
        try:
            shutil.copy2(ruta, apartado)
            _anotar(f"{ruta.name} no se pudo leer ({type(e).__name__}); se apartó como {apartado.name}")
        except OSError:
            pass
        r = _respaldo(ruta)
        if r.exists():
            try:
                d = _cargar(r)
                _anotar(f"{ruta.name}: se usó el respaldo {r.name}")
                return d
            except Exception:
                pass
        return {}


def guardar(ruta: str | Path, datos: dict, indent: int | None = 1) -> bool:
    """Guarda `datos`; la versión anterior queda como respaldo. False si no se pudo."""
    ruta = Path(ruta)
    try:
        ruta.parent.mkdir(parents=True, exist_ok=True)
        tmp = ruta.with_suffix(".tmp")
        tmp.write_text(json.dumps(datos, ensure_ascii=False, indent=indent), encoding="utf-8")
        if ruta.exists():
            try:
                _cargar(ruta)                       # solo se respalda lo que se lee bien
                shutil.copy2(ruta, _respaldo(ruta))
            except Exception:
                pass
        tmp.replace(ruta)
        return True
    except OSError as e:
        _anotar(f"No se pudo guardar {ruta.name}: {e}")
        return False
