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
ETIQUETA = "limpiar-versiones"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

PARA QUÉ SIRVE
Busca en su Escritorio, Descargas, Documentos y la flash las copias de sus programas (Archivador,
Generador de convenios, Registro de Personas, Buscador, Quitar Repetidos, etc., también los .zip) y
le dice cuál es la ÚLTIMA versión publicada y cuáles son VIEJAS.

USO
1. Doble clic en {EXE}.exe (no instala nada).
2. Revise las carpetas donde buscar (puede agregar otras) y pulse "Buscar mis programas".
3. Las viejas salen en rojo y ya marcadas. Las amarillas no se sabe: revíselas usted.
4. "Mover las marcadas a la cuarentena": NO se borra nada. Quedan en la carpeta
   _VERSIONES_VIEJAS_cuarentena y se pueden devolver desde la pestaña Cuarentena.
5. Cuando esté seguro, en la pestaña Cuarentena: "Borrar para siempre" (pide confirmar dos veces).

SUS DATOS
Si una copia vieja tiene datos suyos adentro (correcciones.sqlite, tipos_aprendidos.json, Excel,
Word, PDF...), se copian antes a Documentos\\{NOMBRE}\\Datos rescatados.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    # catalogo.json (últimas versiones publicadas) lo arma GitHub antes de empaquetar; si no está, va sin él
    datos = [(AQUI / "catalogo.json", ".")] if (AQUI / "catalogo.json").exists() else []
    armar(Paquete(nombre=EXE, script=AQUI / "LimpiarVersiones.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, datos=datos, con_tesseract=False, usa_office=False,
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
