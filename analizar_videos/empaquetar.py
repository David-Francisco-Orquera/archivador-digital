"""Arma la carpeta portable (sin consola, con actualizador).  Uso: python analizar_videos/empaquetar.py"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app import EXE, NOMBRE, VERSION  # noqa: E402
import piezas.empaquetar as pe  # noqa: E402
from piezas.empaquetar import Paquete, armar  # noqa: E402

# ctranslate2 (el motor de voz) no trae receta para PyInstaller: se recogen sus DLL a mano.
_argumentos = pe.argumentos
pe.argumentos = lambda p, d, w: _argumentos(p, d, w) + ["--collect-binaries", "ctranslate2"]

DESCARGAS = "David-Francisco-Orquera/descargas"
ETIQUETA = "analizar-videos"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

PARA QUE SIRVE
Saca un fotograma cada vez que cambia la imagen (y al menos uno cada cierto tiempo), quita los
repetidos, saca uno extra cuando el que habla dice "como pueden ver" o "miren", los junta en
mosaicos de 9 con el minuto marcado y transcribe el audio (o usa los subtitulos del video si los
trae). PARA_CLAUDE.txt pone cada mosaico junto a lo que se dijo en ese tramo.

USO
1. Doble clic en {EXE}.exe (no instala nada; no necesita Python).
2. Elija o arrastre los videos a la ventana (o arrástrelos encima del .exe).
3. Elija cada cuántos segundos sacar al menos un fotograma (10 por defecto), el oído para
   transcribir (Alto por defecto, entiende mejor; Normal es más rápido) y pulse Analizar.
4. Se abre la carpeta del resultado en Documentos\\{NOMBRE}. Suba a Claude el archivo
   PARA_CLAUDE.txt y las imágenes de la carpeta mosaicos.

La primera vez que transcribe baja el modelo de voz (Alto unos 1.430 MB, Normal unos 460 MB) y lo
deja en esta computadora;
las siguientes veces funciona sin internet. Si no se puede bajar, igual salen los fotogramas.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Sus resultados
(Documentos\\{NOMBRE}) no se tocan.

Último día de uso: 30/12/2026.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "AnalizarVideos.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False,
                  recoger_datos=["faster_whisper", "imageio_ffmpeg"],
                  incluir_modulos=["ctranslate2", "faster_whisper", "imageio_ffmpeg", "av", "tokenizers"],
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
