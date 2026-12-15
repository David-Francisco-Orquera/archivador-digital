"""Analizar videos: saca fotogramas cada N segundos, arma mosaicos con el minuto marcado y transcribe
el audio, para subir el resultado a Claude."""
import os
import sys
from pathlib import Path

# El .exe sin consola no tiene stdout/stderr: algunas librerías escriben ahí y fallarían.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")
os.environ.setdefault("HF_HUB_DISABLE_PROGRESS_BARS", "1")
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
os.environ.setdefault("HF_HUB_DISABLE_TELEMETRY", "1")

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):  # la biblioteca del repo (en el .exe ya va adentro)
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app.ventana import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
