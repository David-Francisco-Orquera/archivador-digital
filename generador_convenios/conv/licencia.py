"""Uso por periodos: 30 días libres en cada computadora y luego una clave para seguir.

El estado se guarda firmado en dos lugares (carpeta del usuario y carpeta datos del programa); si
alguien borra uno se recupera del otro, y si se edita a mano la firma deja de coincidir. Si el reloj
de la computadora se atrasa respecto de la última vez que se usó, también se pide la clave.
La clave nunca se guarda: solo su huella (PBKDF2), en HUELLA_CLAVE.
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
from datetime import date, timedelta
from pathlib import Path

DIAS = 30
# sal y huella PBKDF2-SHA256 (200 000 vueltas) de la clave; se generan con herramientas/huella_clave.py
SAL_CLAVE = "5bd9a15918d2b5fed666eb2760a62885"
HUELLA_CLAVE = "9050d5f9b60a5b5e693cba471ff9b4a7c66e25d4db271f4c247e6aca3a959ebb"
_K = b"\x5b\x13\xa7\x02\x9e\x44\xd1\x6c\x38\xf0\x21\x8d\x77\xc5\x0a\xe2"


def _sitios() -> list[Path]:
    from .rutas import carpeta_datos
    sitios = []
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("XDG_CACHE_HOME") or str(Path.home() / ".cache")
    sitios.append(Path(base) / "Microsoft" / "CLR_v4.0" / "UsageData" / "gcv.dat")
    sitios.append(carpeta_datos() / ".cache.bin")
    return sitios


def _oculto(ruta: Path, si: bool) -> None:
    """Marca o desmarca el archivo como oculto (directo con Windows: sin abrir ninguna ventana)."""
    if os.name != "nt" or not ruta.exists():
        return
    try:
        import ctypes
        ctypes.windll.kernel32.SetFileAttributesW(str(ruta), 0x2 if si else 0x80)
    except Exception:  # noqa: BLE001
        pass


def _firma(cuerpo: bytes) -> str:
    return hmac.new(_K + b"conv", cuerpo, hashlib.sha256).hexdigest()


def _leer(ruta: Path) -> dict | None:
    try:
        bruto = base64.b64decode(ruta.read_bytes())
        cuerpo, firma = bruto.rsplit(b"|", 1)
        if not hmac.compare_digest(firma.decode(), _firma(cuerpo)):
            return {"alterado": True}
        return json.loads(cuerpo)
    except FileNotFoundError:
        return None
    except Exception:  # noqa: BLE001 - archivo dañado o editado
        return {"alterado": True}


def _escribir(estado: dict) -> None:
    cuerpo = json.dumps(estado, sort_keys=True).encode()
    datos = base64.b64encode(cuerpo + b"|" + _firma(cuerpo).encode())
    for ruta in _sitios():
        try:
            ruta.parent.mkdir(parents=True, exist_ok=True)
            _oculto(ruta, False)
            ruta.write_bytes(datos)
            _oculto(ruta, True)
        except OSError:
            pass


def estado(hoy: date | None = None) -> dict:
    """{'activo': bool, 'hasta': 'AAAA-MM-DD'}. La primera vez empieza el periodo de 30 días."""
    hoy = hoy or date.today()
    leidos = [e for e in (_leer(r) for r in _sitios()) if e is not None]
    if any(e.get("alterado") for e in leidos):
        actual = {"inicio": hoy.isoformat(), "hasta": "2000-01-01", "visto": hoy.isoformat()}
    elif not leidos:
        actual = {"inicio": hoy.isoformat(), "hasta": (hoy + timedelta(days=DIAS)).isoformat(),
                  "visto": hoy.isoformat()}
    else:  # se toma lo más restrictivo de las dos copias
        actual = {"inicio": min(e["inicio"] for e in leidos), "hasta": min(e["hasta"] for e in leidos),
                  "visto": max(e["visto"] for e in leidos)}
    reloj_atrasado = hoy.isoformat() < (date.fromisoformat(actual["visto"]) - timedelta(days=1)).isoformat()
    if reloj_atrasado:
        actual["hasta"] = "2000-01-01"
    actual["visto"] = max(actual["visto"], hoy.isoformat())
    _escribir(actual)
    return {"activo": hoy.isoformat() <= actual["hasta"], "hasta": actual["hasta"]}


def huella(clave: str, sal: str) -> str:
    return hashlib.pbkdf2_hmac("sha256", clave.strip().encode("utf-8"), bytes.fromhex(sal), 200_000).hex()


def desbloquear(clave: str, hoy: date | None = None) -> bool:
    """Si la clave es correcta, habilita otros 30 días desde hoy."""
    if not (SAL_CLAVE and HUELLA_CLAVE and clave):
        return False
    clave = clave.strip().strip("¨\"'“”")  # por si se escribe entre comillas
    if not hmac.compare_digest(huella(clave, SAL_CLAVE), HUELLA_CLAVE):
        return False
    hoy = hoy or date.today()
    leidos = [e for e in (_leer(r) for r in _sitios()) if e and not e.get("alterado")]
    inicio = min((e["inicio"] for e in leidos), default=hoy.isoformat())
    _escribir({"inicio": inicio, "hasta": (hoy + timedelta(days=DIAS)).isoformat(), "visto": hoy.isoformat()})
    return True
