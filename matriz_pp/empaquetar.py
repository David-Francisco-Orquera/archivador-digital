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
ETIQUETA = "matriz-pp"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

USO (la ventana se lee de arriba hacia abajo)
1. Doble clic en {EXE}.exe (no instala nada).
2. PASO 1: en cada recuadro pulse «Elegir Excel...» (o arrastre el Excel encima). Solo el primero,
   la matriz de parroquias, es obligatorio. En el recuadro 4 «Bajar del portal...» trae los procesos
   del SERCOP (la primera vez tarda; se puede detener y seguir otro día). El programa recuerda todo.
3. PASO 2: «Ver mi tablero». Se abre en su navegador (Edge, Chrome, Firefox; sin internet):
   tablero por parroquia, ficha de cada obra, obras junto al Excel, alertas y reparar.
4. Debajo aparece un resumen en palabras y accesos grandes: Tablero, Obras junto al Excel,
   Reparar Excel y Exportar Excel.
5. «Reparar Excel» crea una COPIA reparada en Documentos\\{NOMBRE}\\Reparados y el programa pasa
   a usarla. Su Excel original nunca se toca.
6. «Exportar Excel» guarda en Documentos\\{NOMBRE}\\Exportados una COPIA de su matriz con el mismo
   formato, notas del SERCOP en las observaciones y hojas nuevas al final. Su Excel no se toca.

PAGOS REALES (SMARTGOB)
En el recuadro 5 «Pagos en SmartGob»: «Mi usuario...» guarda su usuario y clave SOLO en esta PC
(cifrados con su cuenta de Windows). «Traer de SmartGob...» abre su navegador, entra, va a Reportes,
elige el reporte de auxiliares de egresos (F211, programa 312, partidas de Presupuesto Participativo)
y baja el Excel de cada año en partes de 5 partidas (SmartGob deja elegir 5 a la vez): todas las
parroquias salen solas, una parte tras otra. El Excel que viene vacío se borra solo. Solo lee: nunca guarda, envía ni aprueba nada en SmartGob. Si algo no
lo encuentra, se lo pide en un cartel azul y sigue. También puede usar Excel bajados a mano con
«Usar archivos...». «Excel de pagos» arma una pestaña por parroquia (estado real de pago de cada
obra) y al final ARRASTRES: parroquias contra años 2020 a 2026.

NOVEDADES
«Novedades» muestra lo que el SERCOP, SmartGob y los FI dicen de cada obra y todavía no está escrito en
su matriz. Marque lo que quiere agregar y pulse «Guardar mi elección». Al «Exportar Excel» la copia sale
con esas líneas en la observación del año (celda celeste) y la hoja NOVEDADES AGREGADAS. No cambia
valores ni fórmulas. La próxima vez solo le muestra lo nuevo. Su Excel original no se toca.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "MatrizPP.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, datos=[(AQUI / "web", "web")], con_tesseract=False, usa_office=True,
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
