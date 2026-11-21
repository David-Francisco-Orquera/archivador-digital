"""PROGRAMA MODELO: copie esta carpeta para empezar un programa nuevo (ver biblioteca/LEEME.md).

Cambie: el nombre de este archivo, NOMBRE/VERSION en app/__init__.py, y lo que hace app/ventana.py.
"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):  # la biblioteca del repo (en el .exe ya va adentro)
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app.ventana import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
