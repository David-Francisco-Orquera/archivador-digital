"""Arma la carpeta portable (sin consola, con actualizador).  Uso: python <carpeta>/empaquetar.py"""
import shutil
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app import EXE, NOMBRE, VERSION  # noqa: E402
from piezas.empaquetar import Paquete, armar  # noqa: E402

# Este programa se entrega en el chat, no se publica: sin actualizador. huellas.bin tampoco está en este repo
# (es público). Si falta, se arma con huellas de mentira solo para probar, y las reales se ponen en el zip final
# (en <EXE>/_internal/huellas.bin).
HUELLAS = AQUI / "huellas.bin"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

1. Descomprime la carpeta y abre {EXE}.exe (no instala nada).
2. Pulsa "1. Revisar": busca tu código en el Escritorio y en Descargas. Solo mira, no borra.
3. Mira la lista. Lo verde ya está en GitHub y viene marcado. Lo amarillo tiene algo que NO está en GitHub.
   Lo azul son tus programas: márcalos solo si ya no los usas.
   Lo gris es código que no está en tus repositorios: puede ser tuyo o de otra persona.
4. Pulsa "2. Borrar lo marcado". Va a la Papelera, o para siempre si lo eliges.

Lo que Windows no deja borrar se traslada a Documentos\\{NOMBRE}\\No se pudo borrar.
Los Excel, Word y PDF de trabajo que estén dentro de una carpeta que borras se copian antes a
Documentos\\{NOMBRE}\\Tus documentos. No mira dentro de los PDF ni de los .rar y .7z.
"""

if __name__ == "__main__":
    if not HUELLAS.is_file():
        from app.ventana import huellas_ficticias
        huellas_ficticias().guardar(HUELLAS)
    app = armar(Paquete(nombre=EXE, script=AQUI / "LimpiarCodigos.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False, datos=[(HUELLAS, ".")], recoger_datos=[]))
    # lo que una ventana sencilla no usa (así el .zip se puede pasar por el chat)
    qt = app / "_internal" / "PySide6"
    for sobra in ("opengl32sw.dll", "Qt6Pdf.dll", "Qt6Quick.dll", "Qt6Qml.dll", "Qt6QmlModels.dll", "Qt6QmlMeta.dll",
                  "Qt6QmlWorkerScript.dll", "Qt6VirtualKeyboard.dll", "Qt6OpenGL.dll"):
        (qt / sobra).unlink(missing_ok=True)
    for carpeta in ("translations", "plugins/imageformats", "plugins/tls", "plugins/networkinformation"):
        shutil.rmtree(qt / carpeta, ignore_errors=True)
    for patron in ("libcrypto-3-x64.dll", "libssl-3-x64.dll", "qdirect2d.dll"):
        for f in (app / "_internal").rglob(patron):
            f.unlink()
