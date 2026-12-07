"""Bloqueo por días con clave: N días libres en cada computadora; después pide una clave que solo
sabe David, y la clave da otros N días.

Origen: generador_convenios/conv/licencia.py (en uso desde v1.0, 2026-11-16). Igual lógica, pero
con el nombre del programa y la huella como parámetros, para que cada programa tenga los suyos.

- El estado se guarda firmado (HMAC) en dos lugares ocultos; si se borra uno se recupera del otro,
  si se edita a mano deja de valer, y si se atrasa el reloj de la PC se pide la clave.
- La clave NUNCA se guarda: solo su huella PBKDF2 (herramientas/huella_clave.py la genera).
  No escribir la clave en el código, en la memoria del proyecto ni en mensajes.

Uso:
    from piezas.licencia import Licencia
    LIC = Licencia("Generador de oficios", sal="...", huella="...", dias=30)
    LIC.estado()          -> {'activo': True, 'hasta': '2026-12-21'}
    LIC.desbloquear(txt)  -> True si la clave es correcta (y da otros 30 días)
    ventana_qt.pedir_clave_si_hace_falta(LIC) hace la pantalla de "escriba la clave".
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
from datetime import date, timedelta
from pathlib import Path


def huella(clave: str, sal: str) -> str:
    return hashlib.pbkdf2_hmac("sha256", clave.strip().encode("utf-8"), bytes.fromhex(sal), 200_000).hex()


def nueva_huella(clave: str) -> tuple[str, str]:
    """-> (sal, huella) para copiar en el programa."""
    sal = os.urandom(16).hex()
    return sal, huella(clave, sal)


class Licencia:
    def __init__(self, programa: str, sal: str, huella: str, dias: int = 30, sitios: list[Path] | None = None):
        self.programa, self.sal, self.huella, self.dias = programa, sal, huella, dias
        self._k = hashlib.sha256(("lic|" + programa).encode()).digest()[:16]
        self._sitios = sitios

    # ----------------------------------------------------------------- dónde se guarda
    def sitios(self) -> list[Path]:
        if self._sitios is not None:
            return self._sitios
        from . import rutas
        corto = hashlib.sha1(self.programa.encode()).hexdigest()[:6]
        base = os.environ.get("LOCALAPPDATA") or os.environ.get("XDG_CACHE_HOME") or str(Path.home() / ".cache")
        nombre = re.sub(r"\W+", "", self.programa)[:12].lower()
        return [Path(base) / "Microsoft" / "CLR_v4.0" / "UsageData" / f"u{corto}.dat",
                rutas.carpeta_datos() / f".cache_{nombre}.bin"]

    @staticmethod
    def _oculto(ruta: Path, si: bool) -> None:
        if os.name != "nt" or not ruta.exists():
            return
        try:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(str(ruta), 0x2 if si else 0x80)
        except Exception:  # noqa: BLE001
            pass

    def _firma(self, cuerpo: bytes) -> str:
        return hmac.new(self._k, cuerpo, hashlib.sha256).hexdigest()

    def _leer(self, ruta: Path) -> dict | None:
        try:
            bruto = base64.b64decode(ruta.read_bytes())
            cuerpo, firma = bruto.rsplit(b"|", 1)
            if not hmac.compare_digest(firma.decode(), self._firma(cuerpo)):
                return {"alterado": True}
            return json.loads(cuerpo)
        except FileNotFoundError:
            return None
        except Exception:  # noqa: BLE001
            return {"alterado": True}

    def _escribir(self, estado: dict) -> None:
        cuerpo = json.dumps(estado, sort_keys=True).encode()
        datos = base64.b64encode(cuerpo + b"|" + self._firma(cuerpo).encode())
        for ruta in self.sitios():
            try:
                ruta.parent.mkdir(parents=True, exist_ok=True)
                self._oculto(ruta, False)
                ruta.write_bytes(datos)
                self._oculto(ruta, True)
            except OSError:
                pass

    # ----------------------------------------------------------------- lo que usa el programa
    def estado(self, hoy: date | None = None) -> dict:
        """{'activo': bool, 'hasta': 'AAAA-MM-DD', 'dias_restantes': int}. La primera vez empieza el periodo."""
        hoy = hoy or date.today()
        leidos = [e for e in (self._leer(r) for r in self.sitios()) if e is not None]
        if any(e.get("alterado") for e in leidos):
            actual = {"inicio": hoy.isoformat(), "hasta": "2000-01-01", "visto": hoy.isoformat()}
        elif not leidos:
            actual = {"inicio": hoy.isoformat(), "hasta": (hoy + timedelta(days=self.dias)).isoformat(),
                      "visto": hoy.isoformat()}
        else:
            actual = {"inicio": min(e["inicio"] for e in leidos), "hasta": min(e["hasta"] for e in leidos),
                      "visto": max(e["visto"] for e in leidos)}
        if hoy < date.fromisoformat(actual["visto"]) - timedelta(days=1):  # reloj atrasado
            actual["hasta"] = "2000-01-01"
        actual["visto"] = max(actual["visto"], hoy.isoformat())
        self._escribir(actual)
        hasta = date.fromisoformat(actual["hasta"])
        return {"activo": hoy <= hasta, "hasta": actual["hasta"], "dias_restantes": max(0, (hasta - hoy).days)}

    def desbloquear(self, clave: str, hoy: date | None = None) -> bool:
        if not (self.sal and self.huella and clave):
            return False
        clave = clave.strip().strip("¨\"'“”")
        if not hmac.compare_digest(huella(clave, self.sal), self.huella):
            return False
        hoy = hoy or date.today()
        leidos = [e for e in (self._leer(r) for r in self.sitios()) if e and not e.get("alterado")]
        inicio = min((e["inicio"] for e in leidos), default=hoy.isoformat())
        self._escribir({"inicio": inicio, "hasta": (hoy + timedelta(days=self.dias)).isoformat(),
                        "visto": hoy.isoformat()})
        return True
