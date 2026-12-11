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

USO
1. Doble clic en {EXE}.exe (no instala nada).
2. Arriba, «Elegir...» en cada fila: la matriz por parroquias (PARROQUIAS_AVANCE), y si los tiene,
   contratos y convenios, los formatos de inversión (FI) y la lista del SERCOP.
3. «Actualizar SERCOP...» baja los procesos del Municipio desde la API pública de datos abiertos del
   SERCOP (la primera vez tarda; lo ya bajado se guarda y no se repite).
4. «Cargar y cruzar»: se abre el TABLERO en su navegador (Edge, Chrome, Firefox, el que tenga; sin internet).
   Tablero por parroquia, ficha de cada obra, «Programa y Excel» (las obras junto a la hoja tal como está
   en su Excel) y «Alertas». El botón «Abrir tablero» lo vuelve a abrir. La ventana también muestra las
   tablas clásicas (verde = con proceso SERCOP, amarillo = revisar, naranja = sugerido).
5. «Reparar Excel» (en el tablero) revisa fórmulas y totales y crea una COPIA reparada en
   Documentos\\{NOMBRE}\\Reparados; el programa pasa a usarla. Su Excel original nunca se toca.
6. «Exportar Excel» guarda en Documentos\\{NOMBRE}\\Exportados una COPIA de su matriz con el mismo
   formato, notas del SERCOP en las observaciones y hojas nuevas al final. Su Excel no se toca.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "MatrizPP.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, datos=[(AQUI / "web", "web")], con_tesseract=False, usa_office=True,
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))
