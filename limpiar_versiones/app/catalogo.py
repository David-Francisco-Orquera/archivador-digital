"""Catálogo de versiones publicadas (catalogo.json, lo arma GitHub con herramientas/armar_catalogo.py).

De dónde se toma (gana el más reciente):
  1. Internet: publicación "catalogo-versiones" del repo PRIVADO de descargas, con la llave de solo
     lectura que ya trae el programa (actualizacion.json).
  2. Copia guardada la última vez: Documentos\\Limpiar versiones viejas\\datos\\catalogo.json
  3. El que viene dentro del programa (del día en que se armó).
"""
from __future__ import annotations

import json
import urllib.error
import urllib.request
from pathlib import Path

from piezas import actualizacion, rutas

ETIQUETA = "catalogo-versiones"
ARCHIVO = "catalogo.json"


def _pedir(url: str, token: str = "", accept: str = "application/vnd.github+json", tiempo: float = 15) -> bytes:
    h = {"User-Agent": "limpiar-versiones", "Accept": accept}
    if token:
        h["Authorization"] = "Bearer " + token
    with urllib.request.urlopen(urllib.request.Request(url, headers=h), timeout=tiempo) as r:  # noqa: S310
        return r.read()


def url_directa(repo: str, asset_id: int, token: str, tiempo: float = 15) -> str:
    """Link firmado de un archivo de una publicación privada (se baja SIN la llave: GitHub no la acepta ahí)."""
    class _NoSeguir(urllib.request.HTTPRedirectHandler):
        def redirect_request(self, *a, **k):
            return None
    req = urllib.request.Request(f"https://api.github.com/repos/{repo}/releases/assets/{asset_id}",
                                 headers={"Authorization": "Bearer " + token, "Accept": "application/octet-stream",
                                          "User-Agent": "limpiar-versiones"})
    try:
        urllib.request.build_opener(_NoSeguir).open(req, timeout=tiempo)
    except urllib.error.HTTPError as e:
        if e.code in (301, 302, 303, 307, 308):
            return e.headers["Location"]
        raise
    raise RuntimeError("GitHub no redirigió la descarga")


def _leer(ruta: Path) -> dict | None:
    try:
        d = json.loads(Path(ruta).read_text(encoding="utf-8"))
        return d if isinstance(d, dict) and "programas" in d else None
    except (OSError, ValueError):
        return None


def de_internet(tiempo: float = 15) -> dict | None:
    cfg = actualizacion.configuracion() or {}
    if not (cfg.get("repo") and cfg.get("token")):
        return None
    pub = json.loads(_pedir(f"https://api.github.com/repos/{cfg['repo']}/releases/tags/{ETIQUETA}", cfg["token"],
                            tiempo=tiempo))
    for a in pub.get("assets", []):
        if a["name"] == ARCHIVO:
            d = json.loads(_pedir(url_directa(cfg["repo"], a["id"], cfg["token"], tiempo), accept="*/*", tiempo=tiempo))
            return d if isinstance(d, dict) and "programas" in d else None
    return None


def cargar(con_internet: bool = True) -> tuple[dict, str]:
    """(catálogo, de dónde salió). Sin ninguno: ({'programas': {}}, 'ninguno')."""
    opciones: list[tuple[dict, str]] = []
    guardado = rutas.carpeta_datos() / ARCHIVO
    if con_internet:
        try:
            d = de_internet()
            if d:
                try:
                    guardado.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
                except OSError:
                    pass
                opciones.append((d, "internet"))
        except Exception:  # noqa: BLE001 - sin internet o llave vencida: se usa lo guardado
            pass
    for ruta, origen in ((guardado, "guardado"), (rutas.recurso(ARCHIVO), "incluido")):
        d = _leer(ruta)
        if d:
            opciones.append((d, origen))
    if not opciones:
        return {"programas": {}}, "ninguno"
    return max(opciones, key=lambda x: x[0].get("generado", ""))
