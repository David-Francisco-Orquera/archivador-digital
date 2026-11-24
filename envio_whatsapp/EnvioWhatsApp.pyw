"""Envio WhatsApp: envía una plantilla aprobada de WhatsApp (Cloud API de Meta) a una lista de Excel.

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
