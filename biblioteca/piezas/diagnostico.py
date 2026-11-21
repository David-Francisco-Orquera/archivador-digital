"""Diagnóstico: el .exe se prueba solo con datos FICTICIOS (nunca reales) y deja logs\\diagnostico.txt.

Lo usa GitHub Actions después de armar ("Programa.exe --diagnostico --silencioso": si falla, no se
publica) y lo puede abrir el usuario desde el botón Diagnóstico.

Origen: patrón de base_convenios, invitaciones y registro_personas (función diagnostico()).

Uso:
    from piezas.diagnostico import Diagnostico
    dg = Diagnostico("Generador de oficios 1.0")
    dg.prueba("Plantilla Word", lambda: pw.llenar(...) and "ok")   # devuelve texto o True; error = falla
    dg.prueba("Tesseract", lambda: ocr.disponible() or False)       # False = falla
    codigo = dg.terminar(silencioso)   # escribe el archivo, muestra ventana si no es silencioso
"""
from __future__ import annotations

import datetime as dt
import traceback

from . import rutas


class Diagnostico:
    def __init__(self, titulo: str):
        self.lineas = [f"{titulo} - diagnóstico {dt.datetime.now():%Y-%m-%d %H:%M}"]
        self.ok = True

    def prueba(self, nombre: str, funcion, obligatoria: bool = True):
        try:
            r = funcion()
            bien = r is not False and r is not None
            detalle = "" if r in (True, None, False) else f": {r}"
            self.lineas.append(f"[{'OK' if bien else 'FALLA'}] {nombre}{detalle}")
        except Exception:  # noqa: BLE001
            bien, r = False, None
            self.lineas.append(f"[FALLA] {nombre}\n{traceback.format_exc()}")
        if not bien and obligatoria:
            self.ok = False
        return r

    def texto(self) -> str:
        return "\n".join(self.lineas + ["RESULTADO: OK" if self.ok else "RESULTADO: FALLÓ"])

    def terminar(self, silencioso: bool = True) -> int:
        d = rutas.carpeta_programa() / "logs"
        try:
            d.mkdir(parents=True, exist_ok=True)
        except OSError:
            d = rutas.carpeta_trabajo() / "logs"
            d.mkdir(parents=True, exist_ok=True)
        (d / "diagnostico.txt").write_text(self.texto(), encoding="utf-8")
        if not silencioso:
            try:
                import sys
                from PySide6.QtWidgets import QApplication, QMessageBox
                _app = QApplication.instance() or QApplication(sys.argv)  # noqa: F841
                (QMessageBox.information if self.ok else QMessageBox.warning)(None, "Diagnóstico", self.texto())
            except ImportError:
                pass
        return 0 if self.ok else 1
