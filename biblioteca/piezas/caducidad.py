"""Fecha de caducidad: el programa funciona hasta un último día fijo y después ya no abre.

Origen: regla de David 2026-11-30 (nuevo). Usa la misma forma de guardar el estado que
piezas/licencia.py (firmado con HMAC, en dos lugares ocultos).

- Hasta el último día (inclusive) el programa abre normal; los últimos días avisa cuántos quedan.
- Desde el día siguiente ya no abre: muestra un aviso y se cierra.
- Si atrasan el reloj de la PC (más de 1 día antes del último día visto), también se cierra.
- Si el archivo de estado se edita a mano, deja de valer y el programa no abre.
- El actualizador (actualizar.bat) sigue funcionando aunque el programa haya caducado: para
  alargar el uso se arma una versión nueva con otra fecha y se actualiza.

No depende de otras piezas ni de Qt: en un programa que ya existía (al sacar su versión nueva) se
COPIA este archivo a su paquete y se agregan 2 líneas al inicio de su main():
    from .caducidad import Caducidad, detener_si_vencio
    detener_si_vencio(Caducidad("Base de convenios", "2026-12-30"))   # aviso de Windows y sale

Uso en programas nuevos (ya lo trae la plantilla):
    from piezas.caducidad import Caducidad
    CAD = Caducidad("Generador de oficios", "2026-12-30")   # último día que SÍ funciona
    CAD.estado()  -> {'vigente': True, 'ultimo_dia': '2026-12-30', 'dias_restantes': 30}
    vq.arrancar(Ventana, ..., caducidad=CAD)   # lo revisa antes de abrir la ventana
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import sys
from datetime import date, timedelta
from pathlib import Path

AVISAR_DIAS = 7   # desde cuántos días antes se avisa al abrir


class Caducidad:
    def __init__(self, programa: str, ultimo_dia: str | date, sitios: list[Path] | None = None):
        self.programa = programa
        self.ultimo_dia = ultimo_dia if isinstance(ultimo_dia, date) else date.fromisoformat(ultimo_dia)
        self._k = hashlib.sha256(("cad|" + programa).encode()).digest()[:16]
        self._sitios = sitios

    # ----------------------------------------------------------------- dónde se guarda
    def sitios(self) -> list[Path]:
        if self._sitios is not None:
            return self._sitios
        corto = hashlib.sha1(("cad" + self.programa).encode()).hexdigest()[:6]
        base = os.environ.get("LOCALAPPDATA") or os.environ.get("XDG_CACHE_HOME") or str(Path.home() / ".cache")
        roaming = os.environ.get("APPDATA") or str(Path.home() / ".config")
        nombre = re.sub(r"\W+", "", self.programa)[:12].lower()
        return [Path(base) / "Microsoft" / "CLR_v4.0" / "UsageData" / f"c{corto}.dat",
                Path(roaming) / "Microsoft" / "Crypto" / "Keys" / f".uso_{nombre}_{corto}.bin"]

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
        """{'vigente': bool, 'ultimo_dia': 'AAAA-MM-DD', 'dias_restantes': int, 'motivo': str}."""
        hoy = hoy or date.today()
        leidos = [e for e in (self._leer(r) for r in self.sitios()) if e is not None]
        motivo = ""
        if any(e.get("alterado") for e in leidos):
            visto, motivo = hoy, "alterado"
        else:
            visto = max([date.fromisoformat(e["visto"]) for e in leidos] + [hoy])
            if hoy < visto - timedelta(days=1):
                motivo = "reloj"
        if not motivo and hoy > self.ultimo_dia:
            motivo = "fecha"
        if motivo != "alterado":
            self._escribir({"visto": visto.isoformat()})
        return {"vigente": not motivo, "ultimo_dia": self.ultimo_dia.isoformat(),
                "dias_restantes": max(0, (self.ultimo_dia - hoy).days), "motivo": motivo}

    def mensaje(self, est: dict | None = None) -> str:
        """Texto para la gente ('' si no hay nada que decir)."""
        est = est or self.estado()
        fecha = self.ultimo_dia.strftime("%d/%m/%Y")
        if est["motivo"] == "reloj":
            return ("La fecha de esta computadora está atrasada.\n"
                    "Corrija la fecha y la hora de Windows y vuelva a abrir el programa.")
        if not est["vigente"]:
            return (f"Esta versión de {self.programa} funcionó hasta el {fecha} y ya no se puede usar.\n"
                    "Pida la versión nueva a David (o use actualizar.bat si ya está publicada).")
        if est["dias_restantes"] <= AVISAR_DIAS:
            d = est["dias_restantes"]
            cuando = "hoy es el último día" if d == 0 else f"quedan {d} día{'s' if d != 1 else ''}"
            return f"Esta versión de {self.programa} funciona hasta el {fecha} ({cuando})."
        return ""


def _cuadro(texto: str, titulo: str, error: bool) -> None:
    """Aviso nativo de Windows (sirve en programas Qt, tkinter o web); fuera de Windows, al log/consola."""
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, texto, titulo, 0x10 if error else 0x40)
            return
        except Exception:  # noqa: BLE001
            pass
    print(f"{titulo}: {texto}", file=sys.stderr)


def detener_si_vencio(cad: "Caducidad") -> None:
    """Para programas que NO usan ventana_qt.arrancar: si caducó, avisa y sale; los últimos días avisa.
    Llamar al inicio de main(), después de atender --diagnostico."""
    est = cad.estado()
    texto = cad.mensaje(est)
    if not est["vigente"]:
        _cuadro(texto, "Programa vencido", True)
        sys.exit(0)
    if texto:
        _cuadro(texto, "Aviso", False)
