"""Excel de pagos desde el reporte de SmartGob (auxiliares de egresos por certificaciones y compromisos).

Resultado: una pestaña por parroquia (sus obras con lo certificado, comprometido y pagado, y en qué planilla
va) y al final el cuadro ARRASTRES: parroquias contra años 2020 a 2026 (y lo que pasa a 2027).
Se termina con el Excel real del reporte (en espera): todavía no se conocen sus columnas.
"""
from __future__ import annotations

from pathlib import Path


def armar_excel(archivos: list[str], destino: Path, proyecto=None) -> Path:
    raise RuntimeError("Esta parte se termina cuando llegue un Excel real del reporte de SmartGob.")
