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
ETIQUETA = "envio-whatsapp"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

USO (no instala nada, no necesita Python)
1. Doble clic en {EXE}.exe.
2. Paso 1: pegue el token y el Phone Number ID del panel de Meta y presione "Guardar configuracion".
3. Paso 2: "Crear Excel en blanco" (o elija el suyo) y llene nombre, telefono (0991234567) y consentimiento (SI/NO).
4. Paso 3: "Simular" para revisar. Paso 4: "ENVIAR de verdad".
5. Cada vez queda un registro en Excel en Documentos\\{NOMBRE}. Lo amarillo es para revisar.

ACEPTADO = Meta recibio el pedido; la entrega se confirma en los telefonos.
El token se guarda solo en esta PC (Documentos\\{NOMBRE}\\datos). No comparta esa carpeta.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "EnvioWhatsApp.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False,
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
