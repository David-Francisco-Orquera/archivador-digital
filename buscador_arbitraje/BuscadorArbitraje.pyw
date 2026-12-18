"""Buscador de arbitraje entre casas de apuestas (solo muestra resultados, no apuesta).

"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):  # la biblioteca del repo (en el .exe ya va adentro)
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

if __name__ == "__main__":
    if "--grabador" in sys.argv and "--diagnostico" not in sys.argv:
        from app.grabador import main   # modo escondido que graba cuotas 24/7 (ver app/grabador.py)
    else:
        from app.ventana import main
    sys.exit(main())
