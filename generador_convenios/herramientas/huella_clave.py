"""Genera la sal y la huella de la clave de desbloqueo para conv/licencia.py.

Uso:  python herramientas/huella_clave.py
Pide la clave sin mostrarla y escribe las dos líneas para copiar en conv/licencia.py.
La clave en sí no se guarda en ningún lado.
"""
import getpass
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from conv.licencia import huella  # noqa: E402

clave = getpass.getpass("Clave: ")
if clave != getpass.getpass("Repita la clave: "):
    sys.exit("Las claves no coinciden.")
sal = os.urandom(16).hex()
print(f'SAL_CLAVE = "{sal}"')
print(f'HUELLA_CLAVE = "{huella(clave, sal)}"')
