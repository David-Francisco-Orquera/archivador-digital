"""Arma la carpeta portable (sin consola, con actualizador).  Uso: python <carpeta>/empaquetar.py"""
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

# Repo PRIVADO solo de descargas; el programa lleva una llave de solo lectura (secreto DESCARGAS_LECTURA,
# la pone GitHub al armar). Cambiar ETIQUETA por programa.
DESCARGAS = "David-Francisco-Orquera/descargas"
ETIQUETA = "buscador-quipux"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

USO
1. Doble clic en {EXE}.exe (no instala nada). Necesita Firefox (o Brave, Chrome o Edge).
2. Escriba el tema (nombre del proyecto, barrio, obra, persona...) y las fechas. Pulse «Buscar en Quipux».
3. Se abre una ventana del navegador: entre a Quipux con SU usuario (el programa no ve ni guarda la clave).
4. Busca en la Búsqueda Avanzada, en todas las áreas, año por año (la primera página de cada año tarda
   ~1 minuto). Va mostrando lo que encuentra.
5. A la derecha: «Quién aparece más» (quién firma, a quién va, quién lo tiene ahora) = posibles responsables.
6. «Ver quién lo tuvo (recorrido)»: quién se lo pasó a quién y qué comentó. Ojo: Quipux lo marca «leído».
7. «Bajar documentos...»: pegue los números; baja el PDF y los anexos de cada uno y los deja en un .zip en
   Documentos\\{NOMBRE}\\para enviar. Si se corta, al repetir sigue con lo que falta. Los marca «leído».
8. «Guardar en Excel»: documentos, personas, recorridos. Las búsquedas quedan en Documentos\{NOMBRE}.

Solo lee: no envía, no archiva, no reasigna ni cambia nada en Quipux.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "BuscadorQuipux.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False,
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
