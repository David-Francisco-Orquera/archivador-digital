"""Genera la sal y la huella de una clave para piezas/licencia.py.

Uso:  python biblioteca/herramientas/huella_clave.py
Pide la clave sin mostrarla y escribe sal y huella para pegar en Licencia(...). La clave no se guarda.
"""
import getpass
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from piezas.licencia import nueva_huella  # noqa: E402

clave = getpass.getpass("Clave: ")
if clave != getpass.getpass("Repita la clave: "):
    sys.exit("Las claves no coinciden.")
sal, huella = nueva_huella(clave)
print(f'sal="{sal}", huella="{huella}"')
