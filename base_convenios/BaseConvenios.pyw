"""Base de convenios: carga convenios (Word / PDF / escaneados) y saca un Excel con número, parroquia, barrio, calle y quien suscribe."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "actualizador_programas"))  # autoactualizar, caducidad

from bc.ventana import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
