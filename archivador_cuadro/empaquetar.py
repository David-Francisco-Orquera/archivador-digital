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
ETIQUETA = "archivador-cuadro"

LEEME = rf"""{NOMBRE.upper()} {VERSION} (portable)

USO
1. Doble clic en {EXE}.exe (no instala nada). Necesita Firefox (o Brave, Chrome o Edge).
2. Pestaña 1: nombre de la persona y su unidad en el cuadro (p. ej. Unidad de Gobernabilidad).
   Si también hizo trabajos de la otra unidad de su dirección, marque la casilla: van en la carpeta de esa unidad.
3. Pestaña 2: «Abrir Quipux». En la ventana del navegador la persona entra con SU usuario (el programa no
   ve ni guarda la clave) y abre la bandeja «Enviados». Luego «Leer enviados» (mes por mes hasta hoy).
4. Pestaña 3: dónde quedó cada documento según el cuadro. Amarillo = dudoso. Corrija los que haga falta
   («Poner los seleccionados en» + «Aplicar»): el programa aprende para los próximos.
5. Pestaña 4: «Descargar documentos» (documento + anexos de los que corresponden) y «Armar carpetas y
   Excel»: Unidad \ Serie \ Subserie \ Año \ <fecha - número - asunto>, con el Excel índice.
6. Pestaña 5: revisar las carpetas que la persona ya tenía (qué está bien, qué va en otra subserie, qué no
   es de la unidad, repetidos y qué enviados faltan). Solo lee; «Armar copia ordenada» copia sin mover.
7. Pestaña 6: la responsable junta en un solo archivo lo suyo y lo de sus compañeras (columna «Enviado por»;
   un Quipux que está en las dos queda una vez). De otra computadora: traer en USB la carpeta del archivo.

Solo lee Quipux: no envía, no archiva, no reasigna ni cambia nada. Todo queda en Documentos\{NOMBRE}.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "ArchivadorCuadro.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False,
                  datos=[(AQUI / "app" / "cuadro_ibarra.json", "app"), (AQUI / "app" / "palabras_clave.json", "app")],
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
