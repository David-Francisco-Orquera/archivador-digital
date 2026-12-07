"""Generador de invitaciones: un oficio Word por cada fila (o representante) de la matriz Excel."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "actualizador_programas"))  # autoactualizar, caducidad

from inv.ventana import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
